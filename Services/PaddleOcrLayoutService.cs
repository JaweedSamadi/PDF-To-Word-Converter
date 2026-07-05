using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    /// <summary>
    /// Optional offline AI layout bridge for PaddleOCR / PP-Structure.
    /// It does not call any online API. After the one-time local installation, it works offline.
    /// The Python helper writes layout text/JSON that can be used for reconstruction.
    /// </summary>
    public class PaddleOcrLayoutService
    {
        public bool IsInstalled()
        {
            try
            {
                var psi = CreatePythonStartInfo("-c \"import paddleocr; print('ok')\"");
                using (var p = Process.Start(psi))
                {
                    if (p == null) return false;
                    p.WaitForExit(5000);
                    return p.ExitCode == 0;
                }
            }
            catch { return false; }
        }

        public async Task<string> AnalyzeAsync(string pdfPath, string selectedLanguage, IProgress<int> progress, CancellationToken ct)
        {
            var result = await AnalyzeLayoutAsync(pdfPath, selectedLanguage, progress, ct);
            return result.Text;
        }

        public Task<PaddleOcrLayoutResult> AnalyzeLayoutAsync(string pdfPath, string selectedLanguage, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
                    throw new FileNotFoundException("PDF file was not found.", pdfPath);

                progress?.Report(5);
                string script = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "tools", "paddleocr_layout.py");
                if (!File.Exists(script))
                    script = Path.Combine(Directory.GetCurrentDirectory(), "tools", "paddleocr_layout.py");

                if (!File.Exists(script))
                    throw new InvalidOperationException("PaddleOCR helper script was not found: tools\\paddleocr_layout.py");

                var outputDir = Path.Combine(Path.GetTempPath(), "PdfToWord_PaddleOCR", Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(outputDir);
                string appBase = AppDomain.CurrentDomain.BaseDirectory;
                Directory.CreateDirectory(Path.Combine(outputDir, "static"));

                string outputText = Path.Combine(outputDir, "layout_text.txt");
                string outputJson = Path.Combine(outputDir, "layout.json");

                var args = Quote(script) + " " + Quote(pdfPath) + " " + Quote(outputDir) + " " + Quote(MapPaddleLanguage(selectedLanguage));
                var psi = CreatePythonStartInfo(args);
                psi.WorkingDirectory = outputDir;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.UTF8;
                psi.StandardErrorEncoding = Encoding.UTF8;

                var stdout = new StringBuilder();
                var stderr = new StringBuilder();
                using (var proc = new Process())
                {
                    proc.StartInfo = psi;
                    proc.OutputDataReceived += (s, e) => { if (e.Data != null) stdout.AppendLine(e.Data); };
                    proc.ErrorDataReceived += (s, e) => { if (e.Data != null) stderr.AppendLine(e.Data); };
                    proc.Start();
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();
                    while (!proc.WaitForExit(250))
                    {
                        ct.ThrowIfCancellationRequested();
                        progress?.Report(Math.Min(95, 10 + (int)(DateTime.Now.Second % 80)));
                    }
                    if (proc.ExitCode != 0)
                    {
                        throw new InvalidOperationException(
                            BuildPaddleFailureMessage(stderr.ToString()));
                    }
                }

                progress?.Report(100);
                if (File.Exists(outputJson))
                {
                    var layout = ParseLayoutJson(outputJson);
                    layout.LayoutJsonPath = outputJson;
                    layout.TempDirectory = outputDir;
                    if (File.Exists(outputText))
                        layout.Text = File.ReadAllText(outputText, Encoding.UTF8);
                    if (string.IsNullOrWhiteSpace(layout.Text))
                        layout.Text = BuildTextFromLayout(layout);
                    return layout;
                }

                var result = stdout.ToString().Trim();
                if (string.IsNullOrWhiteSpace(result)) result = "PaddleOCR completed, but no text output was produced.";
                return new PaddleOcrLayoutResult
                {
                    TempDirectory = outputDir,
                    Text = File.Exists(outputText) ? File.ReadAllText(outputText, Encoding.UTF8) : result
                };
            }, ct);
        }

        private static PaddleOcrLayoutResult ParseLayoutJson(string path)
        {
            var root = SimpleJsonParser.Parse(File.ReadAllText(path, Encoding.UTF8)) as Dictionary<string, object>;
            var result = new PaddleOcrLayoutResult();
            if (root == null) return result;

            result.RequestedLanguage = AsString(Get(root, "requested_language"));
            result.ActualLanguage = AsString(Get(root, "actual_language"));

            var pages = Get(root, "pages") as IList<object>;
            if (pages == null) return result;

            foreach (var pageObj in pages)
            {
                var pageMap = pageObj as Dictionary<string, object>;
                if (pageMap == null) continue;

                var page = new PaddleLayoutPage
                {
                    PageNumber = AsInt(Get(pageMap, "page")),
                    Width = AsDouble(Get(pageMap, "width")),
                    Height = AsDouble(Get(pageMap, "height")),
                    ImagePath = AsString(Get(pageMap, "image"))
                };

                var blocks = Get(pageMap, "blocks") as IList<object>;
                if (blocks != null)
                {
                    foreach (var blockObj in blocks)
                    {
                        var blockMap = blockObj as Dictionary<string, object>;
                        if (blockMap == null) continue;
                        string type = AsString(Get(blockMap, "type"));
                        string text = AsString(Get(blockMap, "text")).Trim();
                        bool isVisualBlock = IsVisualBlockType(type) || !string.IsNullOrWhiteSpace(AsString(Get(blockMap, "image_path")));
                        if (string.IsNullOrWhiteSpace(text) && !isVisualBlock) continue;

                        double x, y, w, h;
                        if (!TryGetBox(Get(blockMap, "box"), out x, out y, out w, out h)) continue;

                        page.Blocks.Add(new PaddleLayoutBlock
                        {
                            Type = type,
                            Text = text,
                            Confidence = AsDouble(Get(blockMap, "confidence")),
                            X = x / Math.Max(0.1, AsDoubleOrDefault(Get(blockMap, "coordinate_scale"), 2.0)),
                            Y = y / Math.Max(0.1, AsDoubleOrDefault(Get(blockMap, "coordinate_scale"), 2.0)),
                            Width = w / Math.Max(0.1, AsDoubleOrDefault(Get(blockMap, "coordinate_scale"), 2.0)),
                            Height = h / Math.Max(0.1, AsDoubleOrDefault(Get(blockMap, "coordinate_scale"), 2.0)),
                            FontName = AsString(Get(blockMap, "font")),
                            FontSize = AsDouble(Get(blockMap, "font_size")),
                            ColorHex = AsString(Get(blockMap, "color")),
                            FillHex = AsString(Get(blockMap, "fill")),
                            ImagePath = AsString(Get(blockMap, "image_path")),
                            PageCoverage = AsDouble(Get(blockMap, "page_coverage")),
                            Bold = AsBool(Get(blockMap, "bold")),
                            Italic = AsBool(Get(blockMap, "italic")),
                            Underline = AsBool(Get(blockMap, "underline"))
                        });
                    }
                }

                result.Pages.Add(page);
            }

            return result;
        }

        private static bool TryGetBox(object value, out double x, out double y, out double width, out double height)
        {
            x = y = width = height = 0;
            var points = new List<Tuple<double, double>>();
            CollectBoxPoints(value, points);
            if (points.Count == 0) return false;

            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            foreach (var p in points)
            {
                minX = Math.Min(minX, p.Item1);
                minY = Math.Min(minY, p.Item2);
                maxX = Math.Max(maxX, p.Item1);
                maxY = Math.Max(maxY, p.Item2);
            }

            x = minX;
            y = minY;
            width = Math.Max(1, maxX - minX);
            height = Math.Max(1, maxY - minY);
            return true;
        }

        private static void CollectBoxPoints(object value, IList<Tuple<double, double>> points)
        {
            var arr = value as IList<object>;
            if (arr == null) return;

            if (arr.Count == 4 && IsNumber(arr[0]) && IsNumber(arr[1]) && IsNumber(arr[2]) && IsNumber(arr[3]))
            {
                double x1 = AsDouble(arr[0]), y1 = AsDouble(arr[1]), x2 = AsDouble(arr[2]), y2 = AsDouble(arr[3]);
                points.Add(Tuple.Create(x1, y1));
                points.Add(Tuple.Create(x2, y2));
                return;
            }

            if (arr.Count >= 2 && IsNumber(arr[0]) && IsNumber(arr[1]))
            {
                points.Add(Tuple.Create(AsDouble(arr[0]), AsDouble(arr[1])));
                return;
            }

            foreach (var child in arr)
                CollectBoxPoints(child, points);
        }

        private static string BuildTextFromLayout(PaddleOcrLayoutResult layout)
        {
            var sb = new StringBuilder();
            foreach (var page in layout.Pages)
            {
                sb.AppendLine("--- Page " + page.PageNumber + " ---");
                foreach (var block in page.Blocks)
                    sb.AppendLine(block.Text);
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private static object Get(Dictionary<string, object> map, string key)
        {
            object value;
            return map.TryGetValue(key, out value) ? value : null;
        }

        private static bool IsNumber(object value)
        {
            return value is int || value is long || value is float || value is double || value is decimal;
        }

        private static string AsString(object value)
        {
            return value == null ? "" : Convert.ToString(value);
        }

        private static int AsInt(object value)
        {
            if (value == null) return 0;
            try { return Convert.ToInt32(value); } catch { return 0; }
        }

        private static double AsDouble(object value)
        {
            if (value == null) return 0;
            try { return Convert.ToDouble(value, CultureInfo.InvariantCulture); } catch { return 0; }
        }

        private static double AsDoubleOrDefault(object value, double fallback)
        {
            var parsed = AsDouble(value);
            return parsed <= 0 ? fallback : parsed;
        }

        private static bool AsBool(object value)
        {
            if (value == null) return false;
            if (value is bool) return (bool)value;
            bool parsed;
            return bool.TryParse(Convert.ToString(value), out parsed) && parsed;
        }

        private static bool IsVisualBlockType(string type)
        {
            var t = (type ?? "").Trim().ToLowerInvariant();
            return t == "image" || t == "separator" || t == "shape";
        }

        private sealed class SimpleJsonParser
        {
            private readonly string _json;
            private int _index;

            private SimpleJsonParser(string json)
            {
                _json = json ?? "";
            }

            public static object Parse(string json)
            {
                return new SimpleJsonParser(json).ParseValue();
            }

            private object ParseValue()
            {
                SkipWhiteSpace();
                if (_index >= _json.Length) return null;
                char c = _json[_index];
                if (c == '{') return ParseObject();
                if (c == '[') return ParseArray();
                if (c == '"') return ParseString();
                if (c == '-' || char.IsDigit(c)) return ParseNumber();
                if (Match("true")) return true;
                if (Match("false")) return false;
                if (Match("null")) return null;
                throw new FormatException("Invalid JSON near character " + _index);
            }

            private Dictionary<string, object> ParseObject()
            {
                var map = new Dictionary<string, object>();
                _index++;
                SkipWhiteSpace();
                if (Peek('}')) { _index++; return map; }

                while (_index < _json.Length)
                {
                    string key = ParseString();
                    SkipWhiteSpace();
                    Expect(':');
                    object value = ParseValue();
                    map[key] = value;
                    SkipWhiteSpace();
                    if (Peek('}')) { _index++; break; }
                    Expect(',');
                    SkipWhiteSpace();
                }
                return map;
            }

            private List<object> ParseArray()
            {
                var list = new List<object>();
                _index++;
                SkipWhiteSpace();
                if (Peek(']')) { _index++; return list; }

                while (_index < _json.Length)
                {
                    list.Add(ParseValue());
                    SkipWhiteSpace();
                    if (Peek(']')) { _index++; break; }
                    Expect(',');
                    SkipWhiteSpace();
                }
                return list;
            }

            private string ParseString()
            {
                Expect('"');
                var sb = new StringBuilder();
                while (_index < _json.Length)
                {
                    char c = _json[_index++];
                    if (c == '"') break;
                    if (c != '\\')
                    {
                        sb.Append(c);
                        continue;
                    }
                    if (_index >= _json.Length) break;
                    char esc = _json[_index++];
                    if (esc == '"' || esc == '\\' || esc == '/') sb.Append(esc);
                    else if (esc == 'b') sb.Append('\b');
                    else if (esc == 'f') sb.Append('\f');
                    else if (esc == 'n') sb.Append('\n');
                    else if (esc == 'r') sb.Append('\r');
                    else if (esc == 't') sb.Append('\t');
                    else if (esc == 'u' && _index + 4 <= _json.Length)
                    {
                        string hex = _json.Substring(_index, 4);
                        sb.Append((char)int.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                        _index += 4;
                    }
                }
                return sb.ToString();
            }

            private object ParseNumber()
            {
                int start = _index;
                if (Peek('-')) _index++;
                while (_index < _json.Length && char.IsDigit(_json[_index])) _index++;
                if (Peek('.'))
                {
                    _index++;
                    while (_index < _json.Length && char.IsDigit(_json[_index])) _index++;
                }
                if (_index < _json.Length && (_json[_index] == 'e' || _json[_index] == 'E'))
                {
                    _index++;
                    if (_index < _json.Length && (_json[_index] == '+' || _json[_index] == '-')) _index++;
                    while (_index < _json.Length && char.IsDigit(_json[_index])) _index++;
                }

                string token = _json.Substring(start, _index - start);
                double number;
                if (double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                    return number;
                return 0d;
            }

            private void SkipWhiteSpace()
            {
                while (_index < _json.Length && char.IsWhiteSpace(_json[_index])) _index++;
            }

            private bool Match(string token)
            {
                if (_index + token.Length > _json.Length) return false;
                if (string.CompareOrdinal(_json, _index, token, 0, token.Length) != 0) return false;
                _index += token.Length;
                return true;
            }

            private bool Peek(char c)
            {
                return _index < _json.Length && _json[_index] == c;
            }

            private void Expect(char c)
            {
                SkipWhiteSpace();
                if (_index >= _json.Length || _json[_index] != c)
                    throw new FormatException("Expected '" + c + "' near character " + _index);
                _index++;
            }
        }

        private static string MapPaddleLanguage(string language)
        {
            var normalized = (language ?? "").Trim().ToLowerInvariant();
            if (normalized == "arabic" || normalized == "ar" || normalized == "ara")
                return "arabic";
            return "en";
        }

        private static ProcessStartInfo CreatePythonStartInfo(string args)
        {
            // Use python.exe from PATH. The installer asks users to add Python to PATH.
            return new ProcessStartInfo
            {
                FileName = "python",
                Arguments = args,
                UseShellExecute = false,
                CreateNoWindow = true
            };
        }

        private static string Quote(string value)
        {
            return "\"" + value.Replace("\"", "\\\"") + "\"";
        }

        private static string BuildPaddleFailureMessage(string stderr)
        {
            string details = stderr ?? "";
            if (details.IndexOf("np.sctypes", StringComparison.OrdinalIgnoreCase) >= 0 ||
                details.IndexOf("NumPy 2.0", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "Local PaddleOCR failed because the Python environment has NumPy 2.x installed, " +
                       "but this PaddleOCR stack requires NumPy 1.26.x. Run INSTALL_PADDLEOCR_LOCAL.bat again, " +
                       "or run: python -m pip install --force-reinstall \"numpy>=1.26.0,<2.0\"\n\nDetails:\n" + details;
            }

            return "Local PaddleOCR failed. Install it once using INSTALL_PADDLEOCR_LOCAL.bat. Details:\n" + details;
        }
    }
}
