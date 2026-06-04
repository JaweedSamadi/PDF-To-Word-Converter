using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Tesseract;
using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public class OcrService
    {
        private readonly string _tessDataPath;

        // Arabic is intentionally not used. Thesis target languages: Dari/Persian + Pashto + English.
        public string Language { get; set; } = "fas+pus+eng";

        public OcrService(string tessDataPath = @"C:\Program Files\Tesseract-OCR\tessdata")
        {
            if (string.IsNullOrWhiteSpace(tessDataPath))
                throw new ArgumentNullException(nameof(tessDataPath));
            _tessDataPath = tessDataPath;
        }

        public void ValidateTessdataLanguages(string lang)
        {
            lang = string.IsNullOrWhiteSpace(lang) ? Language : lang;
            var missing = new List<string>();
            foreach (var code in lang.Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()))
            {
                var trained = Path.Combine(_tessDataPath, code + ".traineddata");
                if (!File.Exists(trained)) missing.Add(code + ".traineddata");
            }

            if (missing.Count > 0)
                throw new OcrException("Missing OCR language data: " + string.Join(", ", missing) +
                    ". Install fas.traineddata and pus.traineddata in: " + _tessDataPath,
                    -1, lang, null);
        }

        public string DetectLanguage(Bitmap sample)
        {
            try
            {
                string text = ExtractFromBitmap(sample, "fas+pus+eng");
                return ClassifyLanguage(text);
            }
            catch { return "fas+pus+eng"; }
        }

        public string ExtractFromBitmap(Bitmap bmp, string lang = null)
        {
            return ExtractPageFromBitmap(bmp, 1, lang).Text;
        }

        public OcrPageResult ExtractPageFromBitmap(Bitmap bmp, int pageNumber, string lang = null)
        {
            if (bmp == null) throw new ArgumentNullException(nameof(bmp));
            lang = string.IsNullOrWhiteSpace(lang) ? Language : lang;
            ValidateTessdataLanguages(lang);

            try
            {
                using (var engine = new TesseractEngine(_tessDataPath, lang, EngineMode.Default))
                using (var pix = BitmapToPix(bmp))
                using (var page = engine.Process(pix, PageSegMode.Auto))
                {
                    string text = NormalizeOcrText(page.GetText() ?? string.Empty);
                    float confidence = 0;
                    try { confidence = page.GetMeanConfidence() * 100f; }
                    catch { confidence = 0; }

                    var result = new OcrPageResult
                    {
                        PageNumber = pageNumber,
                        Text = text,
                        Confidence = confidence,
                        LanguageUsed = lang,
                        IsRtl = ContainsRtl(text)
                    };
                    if (confidence > 0 && confidence < 55)
                        result.Warnings.Add("Low OCR confidence on page " + pageNumber + ": " + confidence.ToString("F0") + "%");
                    return result;
                }
            }
            catch (OcrException) { throw; }
            catch (Exception ex)
            {
                throw new OcrException("OCR failed [" + lang + "]: " + ex.Message, -1, lang, ex);
            }
        }

        public async Task<string> ExtractTextAsync(
            IList<Bitmap> pages,
            string language = null,
            bool autoDetect = true,
            IProgress<int> progress = null,
            CancellationToken ct = default(CancellationToken))
        {
            if (pages == null || pages.Count == 0)
                throw new ArgumentException("No pages provided.");

            return await Task.Run(() =>
            {
                string lang = string.IsNullOrWhiteSpace(language) ? Language : language;
                if (autoDetect && string.IsNullOrWhiteSpace(language) && pages.Count > 0)
                    lang = DetectLanguage(pages[0]);

                ValidateTessdataLanguages(lang);

                var sb = new StringBuilder();
                int total = pages.Count;

                for (int i = 0; i < total; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    sb.AppendLine("--- Page " + (i + 1) + " ---");
                    try
                    {
                        string text = ExtractFromBitmap(pages[i], lang);
                        if (!string.IsNullOrWhiteSpace(text))
                            sb.AppendLine(text.Trim());
                        else
                            sb.AppendLine();
                    }
                    catch (OcrException ex)
                    {
                        LoggingService.Error("OCR page " + (i + 1), ex);
                        sb.AppendLine("[OCR failed on this page]");
                    }
                    sb.AppendLine();
                    progress?.Report((i + 1) * 100 / total);
                }
                return sb.ToString();
            }, ct);
        }

        public async Task<IList<OcrPageResult>> ExtractPageResultsAsync(
            IList<Bitmap> pages,
            string language = null,
            bool autoDetect = true,
            IProgress<int> progress = null,
            IProgress<string> status = null,
            CancellationToken ct = default(CancellationToken))
        {
            if (pages == null || pages.Count == 0)
                throw new ArgumentException("No pages provided.");

            return await Task.Run(() =>
            {
                string lang = string.IsNullOrWhiteSpace(language) ? Language : language;
                if (autoDetect && string.IsNullOrWhiteSpace(language) && pages.Count > 0)
                    lang = DetectLanguage(pages[0]);

                ValidateTessdataLanguages(lang);

                var results = new List<OcrPageResult>();
                int total = pages.Count;
                for (int i = 0; i < total; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    int pageNumber = i + 1;
                    status?.Report("OCR page " + pageNumber + " of " + total + " using " + lang + "...");
                    try
                    {
                        var result = ExtractPageFromBitmap(pages[i], pageNumber, lang);
                        results.Add(result);
                        LoggingService.Info("OCR confidence page " + pageNumber + ": " + result.Confidence.ToString("F0") + "%");
                    }
                    catch (OcrException ex)
                    {
                        LoggingService.Error("OCR page " + pageNumber, ex);
                        results.Add(new OcrPageResult
                        {
                            PageNumber = pageNumber,
                            Text = "[OCR failed on this page]",
                            Confidence = 0,
                            LanguageUsed = lang,
                            IsRtl = false,
                            Warnings = new List<string> { "OCR failed on page " + pageNumber }
                        });
                    }
                    progress?.Report(pageNumber * 100 / total);
                }
                return (IList<OcrPageResult>)results;
            }, ct);
        }

        private static Pix BitmapToPix(Bitmap bmp)
        {
            using (var ms = new MemoryStream())
            {
                bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                return Pix.LoadFromMemory(ms.ToArray());
            }
        }

        private static string ClassifyLanguage(string text)
        {
            if (string.IsNullOrEmpty(text)) return "fas+pus+eng";
            int pashto = 0, rtl = 0, lat = 0;
            foreach (char c in text)
            {
                if ("ټډړږښګڼڅځ".IndexOf(c) >= 0) pashto += 3;
                if ((c >= '\u0600' && c <= '\u06FF') || (c >= '\u0750' && c <= '\u077F') ||
                    (c >= '\uFB50' && c <= '\uFDFF') || (c >= '\uFE70' && c <= '\uFEFF')) rtl++;
                else if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) lat++;
            }
            if (pashto > 4) return "pus+fas+eng";
            return rtl >= lat ? "fas+pus+eng" : "eng";
        }

        private static bool ContainsRtl(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            foreach (char c in text)
            {
                if ((c >= '\u0600' && c <= '\u06FF') ||
                    (c >= '\u0750' && c <= '\u077F') ||
                    (c >= '\u08A0' && c <= '\u08FF') ||
                    (c >= '\uFB50' && c <= '\uFDFF') ||
                    (c >= '\uFE70' && c <= '\uFEFF'))
                    return true;
            }
            return false;
        }

        private static string NormalizeOcrText(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            return text
                .Replace('\u064A', '\u06CC') // Arabic Yeh -> Persian Yeh
                .Replace('\u0643', '\u06A9') // Arabic Kaf -> Persian Keheh
                .Replace('\u00A0', ' ');
        }
    }
}
