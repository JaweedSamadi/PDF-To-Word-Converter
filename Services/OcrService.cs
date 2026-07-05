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
            foreach (var code in OcrLanguageMapper.SplitTesseractCodes(lang))
            {
                var trained = Path.Combine(_tessDataPath, code + ".traineddata");
                if (!File.Exists(trained)) missing.Add(code + ".traineddata");
            }

            if (missing.Count > 0)
                throw new OcrException(OcrLanguageMapper.DescribeMissingTessdata(missing, _tessDataPath),
                    -1, lang, null);
        }

        public string DetectLanguage(Bitmap sample)
        {
            try
            {
                string text = ExtractFromBitmap(sample, "fas+pus+eng");
                return ClassifyLanguage(text);
            }
            catch
            {
                return "fas+pus+eng";
            }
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
                    return ExtractPageFromBitmap(engine, bmp, pageNumber, lang);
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
                    int pageNumber = i + 1;
                    sb.AppendLine("--- Page " + pageNumber + " ---");
                    var result = ExtractPageFromBitmap(pages[i], pageNumber, lang);
                    if (!string.IsNullOrWhiteSpace(result.Text))
                        sb.AppendLine(result.Text.Trim());
                    else
                        sb.AppendLine();
                    sb.AppendLine();
                    progress?.Report(pageNumber * 100 / total);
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
                    var result = ExtractPageFromBitmap(pages[i], pageNumber, lang);
                    results.Add(result);
                    LoggingService.Info("OCR confidence page " + pageNumber + ": " + result.Confidence.ToString("F0") + "%");
                    progress?.Report(pageNumber * 100 / total);
                }
                return (IList<OcrPageResult>)results;
            }, ct);
        }

        public async Task<IList<OcrPageResult>> ExtractPdfPageResultsAsync(
            PdfService pdf,
            string pdfPath,
            int pageCount,
            int dpi,
            string language,
            IProgress<int> progress = null,
            IProgress<string> status = null,
            CancellationToken ct = default(CancellationToken))
        {
            if (pdf == null) throw new ArgumentNullException(nameof(pdf));
            if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentNullException(nameof(pdfPath));

            string lang = string.IsNullOrWhiteSpace(language) ? Language : language;
            ValidateTessdataLanguages(lang);

            var results = new List<OcrPageResult>();
            int total = Math.Max(1, pageCount);

            using (var engine = new TesseractEngine(_tessDataPath, lang, EngineMode.Default))
            {
                for (int pageNumber = 1; pageNumber <= pageCount; pageNumber++)
                {
                    ct.ThrowIfCancellationRequested();
                    status?.Report("OCR page " + pageNumber + " of " + pageCount + " using " + lang + "...");

                    using (var bitmap = await pdf.RenderPageToImageAsync(pdfPath, pageNumber, dpi, ct).ConfigureAwait(false))
                    {
                        var pageResult = await Task.Run(
                            () => ExtractPageFromBitmap(engine, bitmap, pageNumber, lang),
                            ct).ConfigureAwait(false);
                        results.Add(pageResult);
                        LoggingService.Info("OCR confidence page " + pageNumber + ": " + pageResult.Confidence.ToString("F0") + "%");
                    }

                    progress?.Report(pageNumber * 100 / total);
                }
            }

            return results;
        }

        private static OcrPageResult ExtractPageFromBitmap(TesseractEngine engine, Bitmap bmp, int pageNumber, string lang)
        {
            if (engine == null) throw new ArgumentNullException(nameof(engine));
            if (bmp == null) throw new ArgumentNullException(nameof(bmp));

            try
            {
                using (var pix = BitmapToPix(bmp))
                using (var page = engine.Process(pix, PageSegMode.Auto))
                {
                    string text = NormalizeOcrText(page.GetText() ?? string.Empty, ResolveRtlLanguageForOcr(lang));
                    float confidence = 0;
                    try { confidence = page.GetMeanConfidence() * 100f; }
                    catch { confidence = 0; }

                    var result = new OcrPageResult
                    {
                        PageNumber = pageNumber,
                        Text = text,
                        Confidence = confidence,
                        LanguageUsed = lang,
                        IsRtl = RtlTextService.ContainsRtl(text)
                    };
                    if (confidence > 0 && confidence < 55)
                        result.Warnings.Add("Low OCR confidence on page " + pageNumber + ": " + confidence.ToString("F0") + "%");
                    return result;
                }
            }
            catch (Exception ex)
            {
                throw new OcrException("OCR failed on page " + pageNumber + " [" + lang + "]: " + ex.Message, pageNumber, lang, ex);
            }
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
            int pashto = 0;
            int rtl = 0;
            int lat = 0;
            foreach (char c in text)
            {
                if ("ټډړږښګڼڅځ".IndexOf(c) >= 0) pashto += 3;
                if (RtlTextService.IsRtlChar(c)) rtl++;
                else if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) lat++;
            }
            if (pashto > 4) return "pus+fas+eng";
            return rtl >= lat ? "fas+pus+eng" : "eng";
        }

        private static RtlLanguage ResolveRtlLanguageForOcr(string lang)
        {
            string normalized = (lang ?? "").ToLowerInvariant();
            if (normalized.Contains("ara") && !normalized.Contains("fas") && !normalized.Contains("pus"))
                return RtlLanguage.Arabic;
            if (normalized.Contains("pus")) return RtlLanguage.Pashto;
            if (normalized.Contains("fas")) return RtlLanguage.PersianDari;
            return RtlLanguage.Auto;
        }

        private static string NormalizeOcrText(string text, RtlLanguage language)
        {
            if (string.IsNullOrEmpty(text)) return text;
            return RtlTextService.FixCommonOcrMistakes(text, language)
                .Replace('\u00A0', ' ');
        }
    }
}
