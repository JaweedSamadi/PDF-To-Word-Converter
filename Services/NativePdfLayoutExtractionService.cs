using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

namespace PdfToWordConverter.Services
{
    public class NativePdfLayoutExtractionService
    {
        private readonly NativeRtlTextRepairService _rtlRepair;
        private readonly NativeTextQualityValidator _quality;
        private readonly NativeGraphicsExtractionService _graphics;
        private readonly NativeTableDetectionService _tables;

        public NativePdfLayoutExtractionService()
            : this(new NativeRtlTextRepairService(), new NativeTextQualityValidator(), new NativeGraphicsExtractionService(), new NativeTableDetectionService())
        {
        }

        public NativePdfLayoutExtractionService(NativeRtlTextRepairService rtlRepair, NativeTextQualityValidator quality)
            : this(rtlRepair, quality, new NativeGraphicsExtractionService(), new NativeTableDetectionService())
        {
        }

        public NativePdfLayoutExtractionService(NativeRtlTextRepairService rtlRepair, NativeTextQualityValidator quality, NativeGraphicsExtractionService graphics)
            : this(rtlRepair, quality, graphics, new NativeTableDetectionService())
        {
        }

        public NativePdfLayoutExtractionService(NativeRtlTextRepairService rtlRepair, NativeTextQualityValidator quality, NativeGraphicsExtractionService graphics, NativeTableDetectionService tables)
        {
            _rtlRepair = rtlRepair ?? new NativeRtlTextRepairService();
            _quality = quality ?? new NativeTextQualityValidator();
            _graphics = graphics ?? new NativeGraphicsExtractionService();
            _tables = tables ?? new NativeTableDetectionService();
        }

        public virtual Task<NativePdfLayoutResult> ExtractAsync(
            string pdfPath,
            ResolvedConversionPlan plan,
            IProgress<int> progress,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(pdfPath) || !System.IO.File.Exists(pdfPath))
                        throw new System.IO.FileNotFoundException("The source PDF was not found.", pdfPath);

                    var result = new NativePdfLayoutResult { SourceFilePath = pdfPath };
                    var rawPlain = new StringBuilder();
                    var plain = new StringBuilder();

                    using (var document = PdfDocument.Open(pdfPath))
                    {
                        var pages = document.GetPages().ToList();
                        for (int i = 0; i < pages.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var pageModel = BuildPage(pages[i], plan, result);
                            result.Pages.Add(pageModel);
                            AppendPlainText(rawPlain, pageModel, true);
                            AppendPlainText(plain, pageModel, false);
                            progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                        }
                    }

                    AddNativeTableDetectionSummary(result);
                    result.RawPlainText = rawPlain.ToString();
                    result.PlainText = plain.ToString();
                    if (!result.HasText)
                        throw new InvalidOperationException("PdfPig did not find readable native text in this PDF.");

                    ApplyQualitySummary(result);
                    return result;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (ex is PdfProcessingException) throw;
                    throw new PdfProcessingException("Failed to extract native PDF layout: " + ex.Message, pdfPath, -1, ex);
                }
            }, ct);
        }

        public virtual Task<NativePdfLayoutResult> ExtractSimpleTextAsync(
            string pdfPath,
            ResolvedConversionPlan plan,
            IProgress<int> progress,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(pdfPath) || !System.IO.File.Exists(pdfPath))
                        throw new System.IO.FileNotFoundException("The source PDF was not found.", pdfPath);

                    var result = new NativePdfLayoutResult
                    {
                        SourceFilePath = pdfPath,
                        UsedSimplifiedFallback = true
                    };
                    result.Warnings.Add("Layout simplified because native RTL layout extraction was unsafe.");

                    var rawPlain = new StringBuilder();
                    var plain = new StringBuilder();
                    using (var document = PdfDocument.Open(pdfPath))
                    {
                        var pages = document.GetPages().ToList();
                        for (int i = 0; i < pages.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var pageModel = BuildSimpleTextPage(pages[i], plan, result);
                            result.Pages.Add(pageModel);
                            AppendPlainText(rawPlain, pageModel, true);
                            AppendPlainText(plain, pageModel, false);
                            progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                        }
                    }

                    AddNativeTableDetectionSummary(result);
                    result.RawPlainText = rawPlain.ToString();
                    result.PlainText = plain.ToString();
                    if (!result.HasText)
                        throw new InvalidOperationException("Direct searchable text extraction did not find readable text in this PDF.");

                    ApplyQualitySummary(result);
                    return result;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (ex is PdfProcessingException) throw;
                    throw new PdfProcessingException("Failed to extract simple searchable PDF text: " + ex.Message, pdfPath, -1, ex);
                }
            }, ct);
        }

        private PageModel BuildPage(Page page, ResolvedConversionPlan plan, NativePdfLayoutResult result)
        {
            var model = new PageModel
            {
                PageNumber = page.Number,
                Width = page.Width,
                Height = page.Height
            };

            var words = NearestNeighbourWordExtractor.Instance
                .GetWords(page.Letters)
                .Where(w => !string.IsNullOrWhiteSpace(w.Text))
                .Select(ToRun)
                .Where(r => !string.IsNullOrWhiteSpace(r.Text))
                .ToList();

            var lines = BuildLines(words);
            foreach (var line in lines)
            {
                var repair = _rtlRepair.RepairLineRuns(line, plan != null && plan.IsRightToLeft);
                result.RtlTokensInspected += repair.TokensInspected;
                result.RtlTokensRepaired += repair.TokensRepaired;
            }

            var blocks = BuildBlocks(lines, plan);
            for (int i = 0; i < blocks.Count; i++)
                blocks[i].BlockNumber = i + 1;
            model.Blocks = blocks;
            PopulateGraphics(page, model, result);
            PopulateNativeTables(model, plan);
            return model;
        }

        private PageModel BuildSimpleTextPage(Page page, ResolvedConversionPlan plan, NativePdfLayoutResult result)
        {
            var model = new PageModel
            {
                PageNumber = page.Number,
                Width = page.Width,
                Height = page.Height
            };

            var lines = new List<TextLineModel>();
            string text = page.Text ?? "";
            string[] rawLines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
            int lineNumber = 1;
            double y = Math.Max(0, page.Height - 72);
            foreach (string raw in rawLines)
            {
                string lineText = raw == null ? "" : raw.Trim();
                if (string.IsNullOrWhiteSpace(lineText))
                    continue;

                bool rtl = RtlTextService.IsDominantRtl(lineText) || (plan != null && plan.IsRightToLeft);
                var line = new TextLineModel
                {
                    LineNumber = lineNumber++,
                    X = 72,
                    Y = y,
                    Width = Math.Max(1, page.Width - 144),
                    Height = 14,
                    IsRightToLeft = rtl,
                    Runs = new List<TextRunModel>
                    {
                        new TextRunModel
                        {
                            RawText = lineText,
                            Text = lineText,
                            X = 72,
                            Y = y,
                            Width = Math.Max(1, page.Width - 144),
                            Height = 14,
                            FontName = "Arial",
                            FontSize = 11,
                            IsRightToLeft = rtl
                        }
                    }
                };

                var repair = _rtlRepair.RepairLineRuns(line, rtl);
                result.RtlTokensInspected += repair.TokensInspected;
                result.RtlTokensRepaired += repair.TokensRepaired;
                lines.Add(line);
                y = Math.Max(0, y - 16);
            }

            model.Blocks = BuildBlocks(lines, plan);
            for (int i = 0; i < model.Blocks.Count; i++)
                model.Blocks[i].BlockNumber = i + 1;
            PopulateGraphics(page, model, result);
            return model;
        }

        private void PopulateGraphics(Page page, PageModel model, NativePdfLayoutResult result)
        {
            model.Images = _graphics.ExtractImages(page);
            model.VectorPaths = _graphics.ExtractVectorPaths(page);
            if (result != null)
            {
                result.Warnings.Add(
                    "Page " + model.PageNumber +
                    " NativeImages=" + model.Images.Count +
                    " NativeVectorPaths=" + model.VectorPaths.Count);
            }
        }

        private void PopulateNativeTables(PageModel model, ResolvedConversionPlan plan)
        {
            var detection = _tables.DetectAndApply(model);
            if (detection.AssignedRuns <= 0)
                return;

            var remainingLines = model.Blocks == null
                ? new List<TextLineModel>()
                : model.Blocks
                    .Where(b => b != null && b.Lines != null)
                    .SelectMany(b => b.Lines)
                    .Where(l => l != null && l.Runs != null && l.Runs.Any(r => r != null && !string.IsNullOrWhiteSpace(r.Text)))
                    .OrderByDescending(l => l.Y + l.Height / 2.0)
                    .ThenBy(l => l.X)
                    .ToList();

            model.Blocks = BuildBlocks(remainingLines, plan);
            for (int i = 0; i < model.Blocks.Count; i++)
                model.Blocks[i].BlockNumber = i + 1;
        }

        private static TextRunModel ToRun(Word word)
        {
            PdfRectangle box = word.BoundingBox;
            Letter first = word.Letters == null ? null : word.Letters.FirstOrDefault();
            string text = word.Text ?? "";
            double pointSize = MedianPositivePointSize(word.Letters);
            return new TextRunModel
            {
                RawText = text,
                Text = text,
                X = box.Left,
                Y = box.Bottom,
                Width = Math.Max(0, box.Width),
                Height = Math.Max(0, box.Height),
                FontName = first == null ? "" : first.FontName,
                FontSize = pointSize,
                IsRightToLeft = RtlTextService.IsDominantRtl(text),
                Glyphs = word.Letters == null ? new List<TextGlyphModel>() : word.Letters.Select(ToGlyph).ToList()
            };
        }

        private static double MedianPositivePointSize(IEnumerable<Letter> letters)
        {
            var sizes = (letters ?? Enumerable.Empty<Letter>())
                .Select(l => l == null ? 0 : l.PointSize)
                .Where(s => s > 0 && !double.IsNaN(s) && !double.IsInfinity(s))
                .OrderBy(s => s)
                .ToList();
            if (sizes.Count == 0)
                return 11;

            int mid = sizes.Count / 2;
            return sizes.Count % 2 == 1
                ? sizes[mid]
                : (sizes[mid - 1] + sizes[mid]) / 2.0;
        }

        private static TextGlyphModel ToGlyph(Letter letter)
        {
            PdfRectangle box = letter.BoundingBox;
            return new TextGlyphModel
            {
                Text = letter.Value,
                X = box.Left,
                Y = box.Bottom,
                Width = Math.Max(0, box.Width),
                Height = Math.Max(0, box.Height)
            };
        }

        private static IList<TextLineModel> BuildLines(IList<TextRunModel> runs)
        {
            var result = new List<TextLineModel>();
            if (runs == null || runs.Count == 0) return result;

            var ordered = runs.OrderByDescending(r => r.Y + r.Height / 2.0).ThenBy(r => r.X).ToList();
            var open = new List<List<TextRunModel>>();

            foreach (var run in ordered)
            {
                double center = run.Y + run.Height / 2.0;
                List<TextRunModel> line = null;
                foreach (var candidate in open)
                {
                    double candidateCenter = candidate.Average(r => r.Y + r.Height / 2.0);
                    double tolerance = Math.Max(3.0, Math.Max(candidate.Average(r => r.Height), run.Height) * 0.65);
                    if (Math.Abs(candidateCenter - center) <= tolerance)
                    {
                        line = candidate;
                        break;
                    }
                }

                if (line == null)
                {
                    line = new List<TextRunModel>();
                    open.Add(line);
                }
                line.Add(run);
            }

            int number = 1;
            foreach (var group in open.OrderByDescending(g => g.Average(r => r.Y + r.Height / 2.0)))
            {
                bool rtl = RtlTextService.IsDominantRtl(string.Join(" ", group.Select(r => r.Text)));
                var lineRuns = rtl ? group.OrderByDescending(r => r.X).ToList() : group.OrderBy(r => r.X).ToList();
                result.Add(new TextLineModel
                {
                    LineNumber = number++,
                    Runs = lineRuns,
                    IsRightToLeft = rtl,
                    X = lineRuns.Min(r => r.X),
                    Y = lineRuns.Min(r => r.Y),
                    Width = lineRuns.Max(r => r.X + r.Width) - lineRuns.Min(r => r.X),
                    Height = lineRuns.Max(r => r.Y + r.Height) - lineRuns.Min(r => r.Y)
                });
            }

            return result;
        }

        private static IList<TextBlockModel> BuildBlocks(IList<TextLineModel> lines, ResolvedConversionPlan plan)
        {
            var blocks = new List<TextBlockModel>();
            if (lines == null || lines.Count == 0) return blocks;

            var current = new List<TextLineModel>();
            double medianHeight = Median(lines.Select(l => l.Height).Where(h => h > 0).ToList(), 12);

            foreach (var line in lines)
            {
                if (current.Count > 0)
                {
                    var previous = current[current.Count - 1];
                    double gap = previous.Y - (line.Y + line.Height);
                    bool directionChanged = previous.IsRightToLeft != line.IsRightToLeft;
                    if (gap > medianHeight * 1.4 || directionChanged)
                    {
                        blocks.Add(BuildBlock(current, plan));
                        current = new List<TextLineModel>();
                    }
                }
                current.Add(line);
            }

            if (current.Count > 0)
                blocks.Add(BuildBlock(current, plan));

            return blocks;
        }

        private static TextBlockModel BuildBlock(IList<TextLineModel> lines, ResolvedConversionPlan plan)
        {
            bool rtl = RtlTextService.IsDominantRtl(string.Join(" ", lines.Select(l => l.Text)));
            if (!rtl && plan != null && plan.IsRightToLeft)
                rtl = lines.Any(l => l.IsRightToLeft);

            double left = lines.Min(l => l.X);
            double bottom = lines.Min(l => l.Y);
            double right = lines.Max(l => l.X + l.Width);
            double top = lines.Max(l => l.Y + l.Height);

            return new TextBlockModel
            {
                Lines = lines.ToList(),
                IsRightToLeft = rtl,
                RtlLanguage = rtl ? (plan == null ? RtlLanguage.MixedRtl : plan.RtlLanguage) : RtlLanguage.English,
                X = left,
                Y = bottom,
                Width = right - left,
                Height = top - bottom
            };
        }

        private static double Median(IList<double> values, double fallback)
        {
            if (values == null || values.Count == 0) return fallback;
            var ordered = values.OrderBy(x => x).ToList();
            int mid = ordered.Count / 2;
            if (ordered.Count % 2 == 1) return ordered[mid];
            return (ordered[mid - 1] + ordered[mid]) / 2.0;
        }

        private void ApplyQualitySummary(NativePdfLayoutResult result)
        {
            var quality = _quality.EvaluateLayout(result);
            result.RtlQualityPassed = quality.IsAcceptable;
            result.RtlTokensStillSuspicious = quality.LikelyReversedTokens;
            if (result.RtlTokensRepaired > 0)
                result.Warnings.Add("Native RTL text repair adjusted " + result.RtlTokensRepaired + " token(s).");
            if (!quality.IsAcceptable)
                result.Warnings.Add("Possible RTL extraction-order issue detected. " + quality.Summary + ".");
        }

        private static void AppendPlainText(StringBuilder sb, PageModel page, bool raw)
        {
            sb.AppendLine("--- Page " + page.PageNumber + " ---");
            foreach (var item in EnumeratePlainTextItems(page))
            {
                if (item.Block != null)
                {
                    foreach (var line in item.Block.Lines)
                    {
                        if (raw)
                            sb.AppendLine(string.Join(" ", line.Runs.Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText)));
                        else
                            sb.AppendLine(line.Text);
                    }
                    sb.AppendLine();
                    continue;
                }

                if (item.Table != null)
                    AppendTablePlainText(sb, item.Table, raw);
                sb.AppendLine();
            }
        }

        private static IEnumerable<PlainTextItem> EnumeratePlainTextItems(PageModel page)
        {
            if (page == null)
                yield break;

            var items = new List<PlainTextItem>();
            if (page.Blocks != null)
            {
                items.AddRange(page.Blocks
                    .Where(b => b != null)
                    .Select(b => new PlainTextItem
                    {
                        Block = b,
                        Top = b.Y + b.Height,
                        X = b.X,
                        SourceOrder = b.BlockNumber
                    }));
            }
            if (page.NativeTables != null)
            {
                items.AddRange(page.NativeTables
                    .Where(t => t != null)
                    .Select(t => new PlainTextItem
                    {
                        Table = t,
                        Top = t.Y + t.Height,
                        X = t.X,
                        SourceOrder = t.SourceOrder
                    }));
            }

            foreach (var item in items.OrderByDescending(i => i.Top).ThenBy(i => i.X).ThenBy(i => i.SourceOrder))
                yield return item;
        }

        private static void AppendTablePlainText(StringBuilder sb, NativeTableModel table, bool raw)
        {
            foreach (var row in table.Rows ?? new List<NativeTableRowModel>())
            {
                var cells = (row.Cells ?? new List<NativeTableCellModel>())
                    .OrderBy(c => c.ColumnNumber)
                    .Select(c => GetCellPlainText(c, raw));
                sb.AppendLine(string.Join("\t", cells));
            }
        }

        private static string GetCellPlainText(NativeTableCellModel cell, bool raw)
        {
            if (cell == null)
                return "";
            if (!raw)
                return cell.Text ?? "";
            return string.Join(" ", (cell.Runs ?? new List<TextRunModel>())
                .Where(r => r != null)
                .Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText)
                .Where(t => !string.IsNullOrWhiteSpace(t)));
        }

        private static void AddNativeTableDetectionSummary(NativePdfLayoutResult result)
        {
            if (result == null || result.Warnings == null)
                return;
            int count = result.Pages == null ? 0 : result.Pages.Sum(p => p.NativeTables == null ? 0 : p.NativeTables.Count);
            result.Warnings.Add("NativeTablesDetected=" + count);
        }

        private sealed class PlainTextItem
        {
            public TextBlockModel Block { get; set; }
            public NativeTableModel Table { get; set; }
            public double Top { get; set; }
            public double X { get; set; }
            public int SourceOrder { get; set; }
        }
    }
}
