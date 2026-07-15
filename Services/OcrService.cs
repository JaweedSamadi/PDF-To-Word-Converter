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
        private const double ArabicDominantRatio = 0.55;
        private const float LowLatinTokenConfidence = 55f;
        private const float StrongLatinTokenConfidence = 70f;
        private const double MinimumLayoutConfidence = 45.0;
        private const double MinimumArabicLayoutConfidence = 55.0;
        private const bool ExperimentalPaddleOcr = false;

        public string Language { get; set; } = "fas+pus+eng";

        public sealed class OcrLanguageProbeResult
        {
            public string Language { get; set; }
            public int ArabicChars { get; set; }
            public int LatinChars { get; set; }
            public int DigitChars { get; set; }
            public double Confidence { get; set; }
            public bool IsAmbiguous { get; set; }
        }

        public sealed class OcrComparisonDiagnosticResult
        {
            public string OutputDirectory { get; set; } = "";
            public string TesseractPath { get; set; } = "";
            public string PaddlePath { get; set; } = "";
            public double TesseractAverageConfidence { get; set; }
            public double PaddleAverageConfidence { get; set; }
            public string PaddleFailureReason { get; set; } = "";
        }

        public sealed class PaddleRepairDiagnosticResult
        {
            public string OutputPath { get; set; } = "";
            public string FailureReason { get; set; } = "";
        }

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
                string primaryLanguage = ResolveInitialPrimaryOcrLanguage(lang);
                ValidateTessdataLanguages(primaryLanguage);
                using (var engine = new TesseractEngine(_tessDataPath, primaryLanguage, EngineMode.Default))
                    return ExtractPageFromBitmap(engine, bmp, pageNumber, lang, primaryLanguage);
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
                string primaryLanguage = ResolveInitialPrimaryOcrLanguage(lang);
                ValidateTessdataLanguages(primaryLanguage);
                using (var engine = new TesseractEngine(_tessDataPath, primaryLanguage, EngineMode.Default))
                {
                    for (int i = 0; i < total; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        int pageNumber = i + 1;
                        status?.Report("OCR page " + pageNumber + " of " + total + " using " + lang + "...");
                        var result = ExtractPageFromBitmap(engine, pages[i], pageNumber, lang, primaryLanguage);
                        results.Add(result);
                        LoggingService.Info("OCR confidence page " + pageNumber + ": " + result.Confidence.ToString("F0") + "%");
                        progress?.Report(pageNumber * 100 / total);
                    }
                }
                ReportOcrQualitySummary(status, results);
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

            var results = new List<OcrPageResult>();
            int total = Math.Max(1, pageCount);
            string primaryLanguage = ResolveInitialPrimaryOcrLanguage(lang);
            string effectiveLanguage = ResolveProductionTesseractLanguage(lang, primaryLanguage);
            primaryLanguage = ResolveInitialPrimaryOcrLanguage(effectiveLanguage);
            ValidateTessdataLanguages(effectiveLanguage);
            ValidateTessdataLanguages(primaryLanguage);

            if (ShouldUsePaddlePrimaryForOcr(lang, primaryLanguage))
            {
                TesseractEngine fallbackEngine = null;
                try
                {
                    for (int pageNumber = 1; pageNumber <= pageCount; pageNumber++)
                    {
                        ct.ThrowIfCancellationRequested();
                        status?.Report("OCR page " + pageNumber + " of " + pageCount + " using PaddleOCR Arabic...");
                        try
                        {
                            var paddleResult = await ExtractPaddlePageResultAsync(pdfPath, pageNumber, lang, ct).ConfigureAwait(false);
                            results.Add(paddleResult);
                            status?.Report("OcrEngineSelected=PaddleOCR");
                            status?.Report("OcrEngineFallbackReason=none");
                            LoggingService.Info("PaddleOCR confidence page " + pageNumber + ": " + paddleResult.Confidence.ToString("F0") + "%");
                        }
                        catch (Exception ex)
                        {
                            if (ex is OperationCanceledException)
                                throw;

                            string reason = GetExactDiagnosticFailureReason(ex);
                            status?.Report("OcrEngineSelected=Tesseract");
                            status?.Report("OcrEngineFallbackReason=" + reason);
                            LoggingService.Warning("PaddleOCR failed on page " + pageNumber + "; falling back to Tesseract fas. " + reason);
                            if (fallbackEngine == null)
                            {
                                ValidateTessdataLanguages("fas");
                                fallbackEngine = new TesseractEngine(_tessDataPath, "fas", EngineMode.Default);
                            }

                            using (var bitmap = await pdf.RenderPageToImageAsync(pdfPath, pageNumber, dpi, ct).ConfigureAwait(false))
                            {
                                var pageResult = await Task.Run(
                                    () => ExtractPageFromBitmap(fallbackEngine, bitmap, pageNumber, "fas", "fas"),
                                    ct).ConfigureAwait(false);
                                results.Add(pageResult);
                                LoggingService.Info("OCR confidence page " + pageNumber + ": " + pageResult.Confidence.ToString("F0") + "%");
                            }
                        }

                        progress?.Report(pageNumber * 100 / total);
                    }
                }
                finally
                {
                    if (fallbackEngine != null)
                        fallbackEngine.Dispose();
                }

                ReportOcrQualitySummary(status, results);
                return results;
            }

            status?.Report("OcrEngineSelected=Tesseract");
            status?.Report("OcrEngineFallbackReason=none");
            using (var engine = new TesseractEngine(_tessDataPath, primaryLanguage, EngineMode.Default))
            {
                for (int pageNumber = 1; pageNumber <= pageCount; pageNumber++)
                {
                    ct.ThrowIfCancellationRequested();
                    status?.Report("OCR page " + pageNumber + " of " + pageCount + " using " + effectiveLanguage + "...");

                    using (var bitmap = await pdf.RenderPageToImageAsync(pdfPath, pageNumber, dpi, ct).ConfigureAwait(false))
                    {
                        var pageResult = await Task.Run(
                            () => ExtractPageFromBitmap(engine, bitmap, pageNumber, effectiveLanguage, primaryLanguage),
                            ct).ConfigureAwait(false);
                        results.Add(pageResult);
                        LoggingService.Info("OCR confidence page " + pageNumber + ": " + pageResult.Confidence.ToString("F0") + "%");
                    }

                    progress?.Report(pageNumber * 100 / total);
                }
            }

            ReportOcrQualitySummary(status, results);
            return results;
        }

        public async Task<OcrComparisonDiagnosticResult> RunOnePageOcrComparisonDiagnosticAsync(
            PdfService pdf,
            string pdfPath,
            string outputDirectory = null,
            int dpi = 300,
            CancellationToken ct = default(CancellationToken))
        {
            if (pdf == null) throw new ArgumentNullException(nameof(pdf));
            if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
                throw new FileNotFoundException("PDF file was not found.", pdfPath);

            string outputDir = Path.GetFullPath(string.IsNullOrWhiteSpace(outputDirectory)
                ? Path.Combine("artifacts", "ocr_compare")
                : outputDirectory);
            Directory.CreateDirectory(outputDir);

            string tesseractPath = Path.Combine(outputDir, "tesseract.txt");
            string paddlePath = Path.Combine(outputDir, "paddle.txt");
            var diagnostic = new OcrComparisonDiagnosticResult
            {
                OutputDirectory = outputDir,
                TesseractPath = tesseractPath,
                PaddlePath = paddlePath
            };

            using (var bitmap = await pdf.RenderPageToImageAsync(pdfPath, 1, Math.Max(200, Math.Min(400, dpi)), ct).ConfigureAwait(false))
            {
                var tesseract = ExtractPageFromBitmap(bitmap, 1, "fas");
                diagnostic.TesseractAverageConfidence = tesseract.Confidence;
                File.WriteAllText(
                    tesseractPath,
                    FormatDiagnosticText("Tesseract", "fas", diagnostic.TesseractAverageConfidence, tesseract.Text),
                    Encoding.UTF8);
            }

            string onePagePdf = Path.Combine(Path.GetTempPath(), "PdfToWord_OcrCompare_" + Guid.NewGuid().ToString("N") + ".pdf");
            PaddleOcrLayoutResult paddleLayout = null;
            try
            {
                await new PdfToolkitService()
                    .SplitByRangeAsync(pdfPath, onePagePdf, new[] { 1 }, ct)
                    .ConfigureAwait(false);

                paddleLayout = await new PaddleOcrLayoutService()
                    .AnalyzeLayoutAsync(onePagePdf, "arabic", null, ct)
                    .ConfigureAwait(false);

                diagnostic.PaddleAverageConfidence = CalculatePaddleAverageConfidence(paddleLayout);
                File.WriteAllText(
                    paddlePath,
                    FormatDiagnosticText("PaddleOCR", "arabic", diagnostic.PaddleAverageConfidence, BuildPaddleDiagnosticText(paddleLayout)),
                    Encoding.UTF8);
            }
            catch (Exception ex)
            {
                if (ex is OperationCanceledException)
                    throw;

                diagnostic.PaddleFailureReason = GetExactDiagnosticFailureReason(ex);
                File.WriteAllText(paddlePath, diagnostic.PaddleFailureReason, Encoding.UTF8);
            }
            finally
            {
                TryDeleteDiagnosticFile(onePagePdf);
                if (paddleLayout != null && !string.IsNullOrWhiteSpace(paddleLayout.TempDirectory))
                    TryDeleteDiagnosticDirectory(paddleLayout.TempDirectory);
            }

            return diagnostic;
        }

        public async Task<PaddleRepairDiagnosticResult> RunOnePagePaddleRepairDiagnosticAsync(
            string pdfPath,
            string outputDirectory = null,
            CancellationToken ct = default(CancellationToken))
        {
            if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
                throw new FileNotFoundException("PDF file was not found.", pdfPath);

            string outputDir = Path.GetFullPath(string.IsNullOrWhiteSpace(outputDirectory)
                ? Path.Combine("artifacts", "ocr_compare")
                : outputDirectory);
            Directory.CreateDirectory(outputDir);

            string outputPath = Path.Combine(outputDir, "paddle_repaired.txt");
            var result = new PaddleRepairDiagnosticResult { OutputPath = outputPath };
            string onePagePdf = Path.Combine(Path.GetTempPath(), "PdfToWord_PaddleRepair_" + Guid.NewGuid().ToString("N") + ".pdf");
            PaddleOcrLayoutResult paddleLayout = null;
            try
            {
                await new PdfToolkitService()
                    .SplitByRangeAsync(pdfPath, onePagePdf, new[] { 1 }, ct)
                    .ConfigureAwait(false);

                paddleLayout = await new PaddleOcrLayoutService()
                    .AnalyzeLayoutAsync(onePagePdf, "arabic", null, ct)
                    .ConfigureAwait(false);

                File.WriteAllText(outputPath, BuildRepairedPaddleDiagnosticText(paddleLayout), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                if (ex is OperationCanceledException)
                    throw;

                result.FailureReason = GetExactDiagnosticFailureReason(ex);
                File.WriteAllText(outputPath, result.FailureReason, Encoding.UTF8);
            }
            finally
            {
                TryDeleteDiagnosticFile(onePagePdf);
                if (paddleLayout != null && !string.IsNullOrWhiteSpace(paddleLayout.TempDirectory))
                    TryDeleteDiagnosticDirectory(paddleLayout.TempDirectory);
            }

            return result;
        }

        private async Task<OcrPageResult> ExtractPaddlePageResultAsync(string pdfPath, int pageNumber, string lang, CancellationToken ct)
        {
            string onePagePdf = Path.Combine(Path.GetTempPath(), "PdfToWord_PaddleOcr_" + Guid.NewGuid().ToString("N") + ".pdf");
            PaddleOcrLayoutResult paddleLayout = null;
            try
            {
                await new PdfToolkitService()
                    .SplitByRangeAsync(pdfPath, onePagePdf, new[] { pageNumber }, ct)
                    .ConfigureAwait(false);

                paddleLayout = await new PaddleOcrLayoutService()
                    .AnalyzeLayoutAsync(onePagePdf, "arabic", null, ct)
                    .ConfigureAwait(false);

                return BuildPaddleOcrPageResult(paddleLayout, pageNumber, lang);
            }
            finally
            {
                TryDeleteDiagnosticFile(onePagePdf);
                if (paddleLayout != null && !string.IsNullOrWhiteSpace(paddleLayout.TempDirectory))
                    TryDeleteDiagnosticDirectory(paddleLayout.TempDirectory);
            }
        }

        public static OcrLanguageProbeResult DetectLanguageFromScriptRatios(IEnumerable<string> texts, string fallbackLanguage)
        {
            int arabic = 0;
            int latin = 0;
            int digits = 0;
            foreach (string text in texts ?? Enumerable.Empty<string>())
            {
                if (string.IsNullOrEmpty(text))
                    continue;
                foreach (char c in text)
                {
                    if (IsArabicScriptLetter(c))
                        arabic++;
                    else if (IsLatinLetter(c))
                        latin++;
                    else if (char.IsDigit(c))
                        digits++;
                }
            }

            int totalLetters = arabic + latin;
            double confidence = totalLetters == 0 ? 0 : Math.Abs(arabic - latin) / (double)totalLetters;
            string fallback = string.IsNullOrWhiteSpace(fallbackLanguage) ? "eng" : fallbackLanguage;
            string language = fallback;
            bool ambiguous = true;

            if (arabic >= 3 && arabic >= latin * 1.25 && arabic / (double)Math.Max(1, totalLetters) >= 0.55)
            {
                language = "fas+eng";
                ambiguous = false;
            }
            else if (latin >= 3 && latin >= arabic * 1.5 && latin / (double)Math.Max(1, totalLetters) >= 0.60)
            {
                language = "eng";
                ambiguous = false;
            }

            return new OcrLanguageProbeResult
            {
                Language = language,
                ArabicChars = arabic,
                LatinChars = latin,
                DigitChars = digits,
                Confidence = confidence,
                IsAmbiguous = ambiguous
            };
        }

        private OcrPageResult ExtractPageFromBitmap(TesseractEngine engine, Bitmap bmp, int pageNumber, string lang, string initialPrimaryLanguage)
        {
            if (engine == null) throw new ArgumentNullException(nameof(engine));
            if (bmp == null) throw new ArgumentNullException(nameof(bmp));

            try
            {
                string primaryLanguage = string.IsNullOrWhiteSpace(initialPrimaryLanguage)
                    ? ResolveInitialPrimaryOcrLanguage(lang)
                    : initialPrimaryLanguage;
                string preprocessingApplied;
                using (var prepared = PreprocessBitmapForOcr(bmp, out preprocessingApplied))
                {
                    var passes = new List<OcrPassResult>
                    {
                        RunOcrPass(engine, prepared, pageNumber, lang, primaryLanguage, PageSegMode.Auto),
                        RunOcrPass(engine, prepared, pageNumber, lang, primaryLanguage, PageSegMode.SingleBlock)
                    };

                    var selected = SelectBestOcrPass(passes, primaryLanguage);
                    if (CanUseEnglishPageFallback(lang, selected))
                    {
                        ValidateTessdataLanguages("eng");
                        using (var englishEngine = new TesseractEngine(_tessDataPath, "eng", EngineMode.Default))
                        {
                            passes.Add(RunOcrPass(englishEngine, prepared, pageNumber, lang, "eng", PageSegMode.Auto));
                            passes.Add(RunOcrPass(englishEngine, prepared, pageNumber, lang, "eng", PageSegMode.SingleBlock));
                        }
                        selected = SelectBestOcrPass(passes, primaryLanguage);
                    }

                    int englishFallbacks = 0;
                    int rejectedLatinTokens = selected.RejectedLatinTokens;
                    if (IsArabicPrimaryLanguage(selected.PrimaryLanguage) && CanUseEnglishLineFallback(lang))
                    {
                        int fallbackRejected;
                        ApplyEnglishLineFallbacks(prepared, selected, out englishFallbacks, out fallbackRejected);
                        rejectedLatinTokens += fallbackRejected;
                    }

                    if (selected.Layout != null && selected.Layout.Lines != null && selected.Layout.Lines.Count > 0)
                        selected.Text = BuildTextFromLayout(selected.Layout);

                    double layoutConfidence = CalculateLayoutConfidence(selected.Layout, selected.Confidence, IsArabicPrimaryLanguage(selected.PrimaryLanguage));
                    bool layoutFallback = selected.Layout == null || selected.Layout.Lines == null || selected.Layout.Lines.Count == 0 ||
                        layoutConfidence < (IsArabicPrimaryLanguage(selected.PrimaryLanguage) ? MinimumArabicLayoutConfidence : MinimumLayoutConfidence);
                    if (layoutFallback && selected.Layout != null && selected.Layout.Lines != null)
                        selected.Layout.Lines.Clear();

                    var result = new OcrPageResult
                    {
                        PageNumber = pageNumber,
                        Text = selected.Text,
                        Confidence = selected.Confidence,
                        LanguageUsed = lang,
                        IsRtl = RtlTextService.ContainsRtl(selected.Text),
                        Layout = selected.Layout,
                        OcrPreprocessingApplied = preprocessingApplied,
                        OcrPrimaryLanguage = selected.PrimaryLanguage,
                        OcrPageSegModeSelected = selected.PageSegMode,
                        OcrEnglishLineFallbacks = englishFallbacks,
                        OcrRejectedLatinTokens = rejectedLatinTokens,
                        OcrLayoutConfidence = layoutConfidence,
                        OcrLayoutFallbackUsed = layoutFallback
                    };
                    if (selected.Confidence > 0 && selected.Confidence < 55)
                        result.Warnings.Add("Low OCR confidence on page " + pageNumber + ": " + selected.Confidence.ToString("F0") + "%");
                    if (layoutFallback && selected.Layout != null)
                        result.Warnings.Add("Low OCR layout confidence on page " + pageNumber + ": " + layoutConfidence.ToString("F0") + "%");
                    return result;
                }
            }
            catch (Exception ex)
            {
                throw new OcrException("OCR failed on page " + pageNumber + " [" + lang + "]: " + ex.Message, pageNumber, lang, ex);
            }
        }

        private static OcrPassResult RunOcrPass(TesseractEngine engine, Bitmap bmp, int pageNumber, string requestedLanguage, string primaryLanguage, PageSegMode pageSegMode)
        {
            using (var pix = BitmapToPix(bmp))
            using (var page = engine.Process(pix, pageSegMode))
            {
                float confidence = 0;
                try { confidence = page.GetMeanConfidence() * 100f; }
                catch { confidence = 0; }

                int rejectedLatinTokens;
                var layout = ExtractLayoutFromPage(page, bmp, pageNumber, primaryLanguage, IsArabicPrimaryLanguage(primaryLanguage), out rejectedLatinTokens);
                string text = layout != null && layout.Lines != null && layout.Lines.Count > 0
                    ? BuildTextFromLayout(layout)
                    : NormalizeOcrText(page.GetText() ?? string.Empty, ResolveRtlLanguageForOcr(primaryLanguage));

                var pass = new OcrPassResult
                {
                    Text = text,
                    Confidence = confidence,
                    Layout = layout,
                    RequestedLanguage = requestedLanguage,
                    PrimaryLanguage = primaryLanguage,
                    PageSegMode = pageSegMode.ToString(),
                    RejectedLatinTokens = rejectedLatinTokens
                };
                pass.Score = ScoreOcrPass(pass);
                return pass;
            }
        }

        private static OcrPassResult SelectBestOcrPass(IList<OcrPassResult> passes, string preferredPrimaryLanguage)
        {
            if (passes == null || passes.Count == 0)
                return new OcrPassResult { Text = "", Confidence = 0, PrimaryLanguage = preferredPrimaryLanguage, PageSegMode = PageSegMode.Auto.ToString() };

            return passes
                .OrderByDescending(p => p == null ? double.MinValue : p.Score)
                .ThenByDescending(p => p == null ? 0 : p.Confidence)
                .First(p => p != null);
        }

        private static double ScoreOcrPass(OcrPassResult pass)
        {
            if (pass == null)
                return double.MinValue;

            int arabic = CountArabicScriptLetters(pass.Text);
            int latin = CountLatinLetters(pass.Text);
            int digits = CountDigits(pass.Text);
            int letters = Math.Max(1, arabic + latin);
            bool arabicPrimary = IsArabicPrimaryLanguage(pass.PrimaryLanguage);
            double scriptConsistency = arabicPrimary
                ? arabic / (double)letters
                : latin / (double)letters;
            double lineBonus = pass.Layout != null && pass.Layout.Lines != null && pass.Layout.Lines.Count > 0 ? 4.0 : 0.0;
            double digitBonus = digits > 0 ? Math.Min(4.0, digits * 0.2) : 0.0;
            double latinPenalty = arabicPrimary && latin > arabic && arabic >= 3 ? Math.Min(20.0, (latin - arabic) * 1.5) : 0.0;
            return pass.Confidence + scriptConsistency * 22.0 + lineBonus + digitBonus - latinPenalty - pass.RejectedLatinTokens * 1.5;
        }

        private static bool CanUseEnglishPageFallback(string requestedLanguage, OcrPassResult primaryPass)
        {
            if (!CanUseEnglishLineFallback(requestedLanguage) || primaryPass == null)
                return false;
            if (!IsArabicPrimaryLanguage(primaryPass.PrimaryLanguage))
                return false;

            int arabic = CountArabicScriptLetters(primaryPass.Text);
            int latin = CountLatinLetters(primaryPass.Text);
            int letters = arabic + latin;
            if (arabic >= 4 && arabic / (double)Math.Max(1, letters) >= ArabicDominantRatio)
                return false;

            return latin >= 3 || primaryPass.Confidence < 35;
        }

        private static bool CanUseEnglishLineFallback(string requestedLanguage)
        {
            return OcrLanguageMapper.SplitTesseractCodes(requestedLanguage)
                .Any(code => string.Equals(code, "eng", StringComparison.OrdinalIgnoreCase));
        }

        private void ApplyEnglishLineFallbacks(Bitmap source, OcrPassResult selected, out int fallbackCount, out int rejectedLatinTokens)
        {
            fallbackCount = 0;
            rejectedLatinTokens = 0;
            if (source == null || selected == null || selected.Layout == null || selected.Layout.Lines == null || selected.Layout.Lines.Count == 0)
                return;

            using (var englishEngine = new TesseractEngine(_tessDataPath, "eng", EngineMode.Default))
            {
                foreach (var line in selected.Layout.Lines)
                {
                    if (!ShouldTryEnglishLineFallback(line))
                        continue;

                    using (var crop = CropLineBitmap(source, line))
                    {
                        if (crop == null)
                            continue;

                        var english = RunEnglishLineOcr(englishEngine, crop);
                        if (!IsStrongEnglishLineFallback(english.Text, english.Confidence, line.Confidence))
                            continue;

                        line.Text = english.Text;
                        line.Confidence = english.Confidence;
                        line.IsRtl = false;
                        fallbackCount++;
                    }
                }
            }
        }

        private static EnglishLineResult RunEnglishLineOcr(TesseractEngine engine, Bitmap crop)
        {
            using (var pix = BitmapToPix(crop))
            using (var page = engine.Process(pix, PageSegMode.SingleLine))
            {
                float confidence = 0;
                try { confidence = page.GetMeanConfidence() * 100f; }
                catch { confidence = 0; }
                string text = NormalizeOcrLineText(page.GetText() ?? "", RtlLanguage.English);
                return new EnglishLineResult { Text = text, Confidence = confidence };
            }
        }

        private static bool ShouldTryEnglishLineFallback(OcrLayoutLine line)
        {
            if (line == null || string.IsNullOrWhiteSpace(line.Text))
                return false;

            int arabic = CountArabicScriptLetters(line.Text);
            int latin = CountLatinLetters(line.Text);
            if (latin < 3)
                return false;

            return arabic == 0 || latin >= arabic * 2;
        }

        private static bool IsStrongEnglishLineFallback(string text, float confidence, float previousConfidence)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            int latin = CountLatinLetters(text);
            int arabic = CountArabicScriptLetters(text);
            if (latin < 2 || arabic > latin)
                return false;

            return confidence >= 65 || confidence >= previousConfidence + 12;
        }

        private static Bitmap CropLineBitmap(Bitmap source, OcrLayoutLine line)
        {
            if (source == null || line == null)
                return null;

            int padX = Math.Max(4, (int)Math.Round(line.Height * 0.35));
            int padY = Math.Max(3, (int)Math.Round(line.Height * 0.25));
            int x = Math.Max(0, (int)Math.Floor(line.X) - padX);
            int y = Math.Max(0, (int)Math.Floor(line.Y) - padY);
            int right = Math.Min(source.Width, (int)Math.Ceiling(line.X + line.Width) + padX);
            int bottom = Math.Min(source.Height, (int)Math.Ceiling(line.Y + line.Height) + padY);
            int width = Math.Max(1, right - x);
            int height = Math.Max(1, bottom - y);
            if (width <= 1 || height <= 1)
                return null;

            return source.Clone(new Rectangle(x, y, width, height), source.PixelFormat);
        }

        private static string BuildTextFromLayout(OcrPageLayout layout)
        {
            if (layout == null || layout.Lines == null || layout.Lines.Count == 0)
                return "";
            return string.Join(Environment.NewLine, layout.Lines
                .Where(line => line != null && !string.IsNullOrWhiteSpace(line.Text))
                .OrderBy(line => line.Y)
                .ThenBy(line => line.X)
                .Select(line => line.Text.Trim()));
        }

        private static double CalculateLayoutConfidence(OcrPageLayout layout, float pageConfidence, bool rtlPrimary)
        {
            if (layout == null || layout.PageWidth <= 0 || layout.PageHeight <= 0 || layout.Lines == null || layout.Lines.Count == 0)
                return 0;

            var usable = layout.Lines
                .Where(line => line != null && !string.IsNullOrWhiteSpace(line.Text) && line.Width > 0 && line.Height > 0)
                .ToList();
            if (usable.Count == 0)
                return 0;

            double avgConfidence = usable.Average(line => Math.Max(0, Math.Min(100, line.Confidence)));
            double invalidRatio = usable.Count(line =>
                line.X < -2 ||
                line.Y < -2 ||
                line.X + line.Width > layout.PageWidth + 2 ||
                line.Y + line.Height > layout.PageHeight + 2 ||
                line.Height > layout.PageHeight * 0.20 ||
                line.Width > layout.PageWidth * 1.05) / (double)usable.Count;
            double overlapPenalty = CalculateVerticalOverlapPenalty(usable);
            double scriptPenalty = 0;
            if (rtlPrimary)
            {
                int suspiciousLatinLines = usable.Count(line =>
                    CountLatinLetters(line.Text) >= 3 &&
                    CountArabicScriptLetters(line.Text) >= 3 &&
                    line.Confidence < StrongLatinTokenConfidence);
                scriptPenalty = suspiciousLatinLines * 4.0;
            }

            double confidence = avgConfidence * 0.70 + Math.Max(0, pageConfidence) * 0.30;
            confidence -= invalidRatio * 40.0;
            confidence -= overlapPenalty;
            confidence -= scriptPenalty;
            return Math.Max(0, Math.Min(100, confidence));
        }

        private static double CalculateVerticalOverlapPenalty(IList<OcrLayoutLine> lines)
        {
            if (lines == null || lines.Count <= 1)
                return 0;

            var ordered = lines.OrderBy(line => line.Y).ToList();
            double penalty = 0;
            for (int i = 1; i < ordered.Count; i++)
            {
                double previousBottom = ordered[i - 1].Y + ordered[i - 1].Height;
                double overlap = previousBottom - ordered[i].Y;
                if (overlap > Math.Max(2, Math.Min(ordered[i - 1].Height, ordered[i].Height) * 0.35))
                    penalty += 4.0;
            }
            return Math.Min(25.0, penalty);
        }

        private static void ReportOcrQualitySummary(IProgress<string> status, IList<OcrPageResult> results)
        {
            if (status == null || results == null || results.Count == 0)
                return;

            status.Report("OcrPreprocessingApplied=" + FormatDistinct(results.Select(r => r == null ? "" : r.OcrPreprocessingApplied)));
            status.Report("OcrPrimaryLanguage=" + FormatDistinct(results.Select(r => r == null ? "" : r.OcrPrimaryLanguage)));
            status.Report("OcrPageSegModeSelected=" + FormatDistinct(results.Select(r => r == null ? "" : r.OcrPageSegModeSelected)));
            status.Report("OcrEnglishLineFallbacks=" + results.Sum(r => r == null ? 0 : r.OcrEnglishLineFallbacks));
            status.Report("OcrRejectedLatinTokens=" + results.Sum(r => r == null ? 0 : r.OcrRejectedLatinTokens));
            double layoutConfidence = results.Average(r => r == null ? 0 : r.OcrLayoutConfidence);
            status.Report("OcrLayoutConfidence=" + layoutConfidence.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
            status.Report("OcrLayoutFallbackPages=" + results.Count(r => r != null && r.OcrLayoutFallbackUsed));
        }

        private static string FormatDistinct(IEnumerable<string> values)
        {
            var items = (values ?? Enumerable.Empty<string>())
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            return items.Count == 0 ? "none" : string.Join(",", items);
        }

        private static string FormatDiagnosticText(string engine, string language, double averageConfidence, string text)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Engine=" + (engine ?? ""));
            sb.AppendLine("Language=" + (language ?? ""));
            sb.AppendLine("AverageConfidence=" + averageConfidence.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
            sb.AppendLine();
            sb.Append((text ?? "").Trim());
            sb.AppendLine();
            return sb.ToString();
        }

        private static string BuildPaddleDiagnosticText(PaddleOcrLayoutResult layout)
        {
            if (layout == null)
                return "";

            var lines = new List<string>();
            foreach (var page in (layout.Pages ?? new List<PaddleLayoutPage>()).OrderBy(p => p == null ? int.MaxValue : p.PageNumber))
            {
                if (page == null || page.Blocks == null)
                    continue;

                foreach (var block in page.Blocks
                    .Where(b => b != null && !string.IsNullOrWhiteSpace(b.Text))
                    .OrderBy(b => b.Y)
                    .ThenBy(b => b.X))
                {
                    lines.Add(block.Text.Trim());
                }
            }

            if (lines.Count > 0)
                return string.Join(Environment.NewLine, lines);
            return (layout.Text ?? "").Trim();
        }

        private static string BuildRepairedPaddleDiagnosticText(PaddleOcrLayoutResult layout)
        {
            if (layout == null || layout.Pages == null)
                return "";

            var sb = new StringBuilder();
            foreach (var page in layout.Pages.OrderBy(p => p == null ? int.MaxValue : p.PageNumber))
            {
                if (page == null || page.Blocks == null)
                    continue;

                foreach (var line in GroupPaddleWordsIntoLines(page.Blocks))
                {
                    var ordered = IsArabicDominantPaddleLine(line)
                        ? line.OrderByDescending(w => w.X).ToList()
                        : line.OrderBy(w => w.X).ToList();
                    string text = string.Join(" ", ordered.Select(w => RepairPaddleWordToken(w.Text)));
                    if (!string.IsNullOrWhiteSpace(text))
                        sb.AppendLine(text.Trim());
                }
            }

            return sb.ToString();
        }

        private static IList<List<PaddleLayoutBlock>> GroupPaddleWordsIntoLines(IList<PaddleLayoutBlock> blocks)
        {
            var lines = new List<List<PaddleLayoutBlock>>();
            foreach (var block in (blocks ?? new List<PaddleLayoutBlock>())
                .Where(b => b != null && !string.IsNullOrWhiteSpace(b.Text) && b.Width > 0 && b.Height > 0)
                .OrderBy(b => b.Y)
                .ThenBy(b => b.X))
            {
                double center = block.Y + block.Height / 2.0;
                List<PaddleLayoutBlock> match = null;
                foreach (var line in lines)
                {
                    double lineCenter = line.Average(b => b.Y + b.Height / 2.0);
                    double lineHeight = Math.Max(1.0, line.Average(b => b.Height));
                    if (Math.Abs(center - lineCenter) <= Math.Max(8.0, Math.Max(lineHeight, block.Height) * 0.70))
                    {
                        match = line;
                        break;
                    }
                }

                if (match == null)
                {
                    match = new List<PaddleLayoutBlock>();
                    lines.Add(match);
                }
                match.Add(block);
            }

            return lines
                .OrderBy(line => line.Average(b => b.Y + b.Height / 2.0))
                .ToList();
        }

        private static bool IsArabicDominantPaddleLine(IList<PaddleLayoutBlock> line)
        {
            string text = string.Join(" ", (line ?? new List<PaddleLayoutBlock>()).Select(b => b == null ? "" : b.Text));
            int arabic = CountArabicScriptLetters(text);
            int latin = CountLatinLetters(text);
            return arabic > 0 && arabic >= latin;
        }

        private static string RepairPaddleWordToken(string token)
        {
            if (string.IsNullOrEmpty(token) || CountArabicScriptLetters(token) == 0)
                return token ?? "";

            if (CountLatinLetters(token) == 0 && CountDigits(token) == 0)
                return new string(token.Reverse().ToArray());

            var chars = token.ToCharArray();
            int i = 0;
            while (i < chars.Length)
            {
                if (!IsArabicScriptLetter(chars[i]))
                {
                    i++;
                    continue;
                }

                int start = i;
                while (i < chars.Length && IsArabicScriptLetter(chars[i]))
                    i++;
                Array.Reverse(chars, start, i - start);
            }

            return new string(chars);
        }

        private static double CalculatePaddleAverageConfidence(PaddleOcrLayoutResult layout)
        {
            if (layout == null || layout.Pages == null)
                return 0;

            var confidences = layout.Pages
                .Where(page => page != null && page.Blocks != null)
                .SelectMany(page => page.Blocks)
                .Where(block => block != null && block.Confidence > 0)
                .Select(block => NormalizeDiagnosticConfidence(block.Confidence))
                .ToList();
            return confidences.Count == 0 ? 0 : confidences.Average();
        }

        private static double NormalizeDiagnosticConfidence(double confidence)
        {
            if (confidence <= 0)
                return 0;
            return confidence <= 1.0 ? confidence * 100.0 : confidence;
        }

        private static string GetExactDiagnosticFailureReason(Exception ex)
        {
            if (ex == null)
                return "";

            string message = ex.Message ?? "";
            if (!string.IsNullOrWhiteSpace(message))
                return message.Trim();

            var root = ex.GetBaseException();
            return root == null || string.IsNullOrWhiteSpace(root.Message) ? "" : root.Message.Trim();
        }

        private static void TryDeleteDiagnosticFile(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                    File.Delete(path);
            }
            catch
            {
            }
        }

        private static void TryDeleteDiagnosticDirectory(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
                    Directory.Delete(path, true);
            }
            catch
            {
            }
        }

        private static OcrPageLayout ExtractLayoutFromPage(Page page, Bitmap bmp, int pageNumber, string lang, bool penalizeLatinTokens, out int rejectedLatinTokens)
        {
            rejectedLatinTokens = 0;
            var layout = new OcrPageLayout
            {
                PageNumber = pageNumber,
                PageWidth = bmp == null ? 0 : bmp.Width,
                PageHeight = bmp == null ? 0 : bmp.Height
            };
            if (page == null || bmp == null || bmp.Width <= 0 || bmp.Height <= 0)
                return layout;

            try
            {
                var rtlLanguage = ResolveRtlLanguageForOcr(lang);
                if (penalizeLatinTokens)
                {
                    layout.Lines = ExtractWordLayoutLines(page, rtlLanguage, true, out rejectedLatinTokens);
                }
                else
                {
                    using (var iterator = page.GetIterator())
                    {
                        if (iterator != null)
                        {
                            iterator.Begin();
                            do
                            {
                                string lineText = NormalizeOcrLineText(iterator.GetText(PageIteratorLevel.TextLine), rtlLanguage);
                                if (string.IsNullOrWhiteSpace(lineText))
                                    continue;

                                Tesseract.Rect box;
                                if (!iterator.TryGetBoundingBox(PageIteratorLevel.TextLine, out box) || box.Width <= 0 || box.Height <= 0)
                                    continue;

                                layout.Lines.Add(new OcrLayoutLine
                                {
                                    Text = lineText,
                                    X = box.X1,
                                    Y = box.Y1,
                                    Width = box.Width,
                                    Height = box.Height,
                                    Confidence = NormalizeIteratorConfidence(iterator.GetConfidence(PageIteratorLevel.TextLine)),
                                    IsRtl = RtlTextService.ContainsRtl(lineText)
                                });
                            }
                            while (iterator.Next(PageIteratorLevel.TextLine));
                        }
                    }

                    if (layout.Lines.Count == 0)
                    {
                        int fallbackRejected;
                        layout.Lines = ExtractWordLayoutLines(page, rtlLanguage, false, out fallbackRejected);
                    }
                }

                layout.Lines = layout.Lines
                    .Where(l => l != null && !string.IsNullOrWhiteSpace(l.Text) && l.Width > 0 && l.Height > 0)
                    .OrderBy(l => l.Y)
                    .ThenBy(l => l.X)
                    .ToList();
            }
            catch
            {
                layout.Lines.Clear();
            }

            return layout;
        }

        private static IList<OcrLayoutLine> ExtractWordLayoutLines(Page page, RtlLanguage rtlLanguage, bool penalizeLatinTokens, out int rejectedLatinTokens)
        {
            rejectedLatinTokens = 0;
            var words = new List<OcrWordBox>();
            using (var iterator = page.GetIterator())
            {
                if (iterator == null)
                    return new List<OcrLayoutLine>();

                iterator.Begin();
                int index = 0;
                do
                {
                    string wordText = NormalizeOcrLineText(iterator.GetText(PageIteratorLevel.Word), rtlLanguage);
                    if (string.IsNullOrWhiteSpace(wordText))
                        continue;

                    Tesseract.Rect box;
                    if (!iterator.TryGetBoundingBox(PageIteratorLevel.Word, out box) || box.Width <= 0 || box.Height <= 0)
                        continue;

                    words.Add(new OcrWordBox
                    {
                        Text = wordText,
                        X = box.X1,
                        Y = box.Y1,
                        Width = box.Width,
                        Height = box.Height,
                        Confidence = NormalizeIteratorConfidence(iterator.GetConfidence(PageIteratorLevel.Word)),
                        Index = index++
                    });
                }
                while (iterator.Next(PageIteratorLevel.Word));
            }

            return MergeWordBoxesIntoLines(words, penalizeLatinTokens, ref rejectedLatinTokens);
        }

        private static IList<OcrLayoutLine> MergeWordBoxesIntoLines(IList<OcrWordBox> words, bool penalizeLatinTokens, ref int rejectedLatinTokens)
        {
            var groups = new List<List<OcrWordBox>>();
            foreach (var word in words.OrderBy(w => w.Y).ThenBy(w => w.X))
            {
                double center = word.Y + word.Height / 2.0;
                List<OcrWordBox> match = null;
                foreach (var group in groups)
                {
                    double groupCenter = group.Average(w => w.Y + w.Height / 2.0);
                    double groupHeight = Math.Max(1, group.Average(w => w.Height));
                    if (Math.Abs(center - groupCenter) <= Math.Max(8, Math.Max(groupHeight, word.Height) * 0.65))
                    {
                        match = group;
                        break;
                    }
                }

                if (match == null)
                {
                    match = new List<OcrWordBox>();
                    groups.Add(match);
                }
                match.Add(word);
            }

            var lines = new List<OcrLayoutLine>();
            foreach (var group in groups)
            {
                var orderedText = group.OrderBy(w => w.Index).ToList();
                if (penalizeLatinTokens)
                    orderedText = FilterLowConfidenceLatinTokens(orderedText, ref rejectedLatinTokens).ToList();
                double left = group.Min(w => w.X);
                double top = group.Min(w => w.Y);
                double right = group.Max(w => w.X + w.Width);
                double bottom = group.Max(w => w.Y + w.Height);
                string text = string.Join(" ", orderedText.Select(w => w.Text));
                if (string.IsNullOrWhiteSpace(text))
                    continue;

                lines.Add(new OcrLayoutLine
                {
                    Text = text,
                    X = left,
                    Y = top,
                    Width = Math.Max(1, right - left),
                    Height = Math.Max(1, bottom - top),
                    Confidence = group.Count == 0 ? 0 : (float)group.Average(w => w.Confidence),
                    IsRtl = RtlTextService.ContainsRtl(text)
                });
            }

            return lines.OrderBy(l => l.Y).ThenBy(l => l.X).ToList();
        }

        private static IList<OcrWordBox> FilterLowConfidenceLatinTokens(IList<OcrWordBox> words, ref int rejectedLatinTokens)
        {
            if (words == null || words.Count == 0)
                return new List<OcrWordBox>();

            int arabic = words.Sum(word => CountArabicScriptLetters(word == null ? "" : word.Text));
            int latin = words.Sum(word => CountLatinLetters(word == null ? "" : word.Text));
            if (arabic < 3 || arabic < latin)
                return words.Where(word => word != null).ToList();

            var kept = new List<OcrWordBox>();
            foreach (var word in words.Where(word => word != null))
            {
                if (IsRejectableLatinToken(word.Text, word.Confidence))
                {
                    rejectedLatinTokens++;
                    continue;
                }

                kept.Add(word);
            }

            return kept.Count == 0 ? words.Where(word => word != null).ToList() : kept;
        }

        private static bool IsRejectableLatinToken(string text, float confidence)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            int latin = CountLatinLetters(text);
            if (latin == 0 || CountArabicScriptLetters(text) > 0 || CountDigits(text) > 0)
                return false;

            if (confidence >= StrongLatinTokenConfidence)
                return false;

            return confidence < LowLatinTokenConfidence;
        }

        private static string NormalizeOcrLineText(string text, RtlLanguage language)
        {
            string normalized = NormalizeOcrText(text ?? "", language)
                .Replace('\r', ' ')
                .Replace('\n', ' ')
                .Replace('\u00A0', ' ')
                .Trim();
            while (normalized.Contains("  "))
                normalized = normalized.Replace("  ", " ");
            return normalized;
        }

        private static float NormalizeIteratorConfidence(float confidence)
        {
            if (confidence <= 0)
                return 0;
            return confidence <= 1.0f ? confidence * 100f : confidence;
        }

        private sealed class OcrWordBox
        {
            public string Text { get; set; }
            public double X { get; set; }
            public double Y { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
            public float Confidence { get; set; }
            public int Index { get; set; }
        }

        private sealed class OcrPassResult
        {
            public string Text { get; set; } = "";
            public float Confidence { get; set; }
            public OcrPageLayout Layout { get; set; }
            public string RequestedLanguage { get; set; } = "";
            public string PrimaryLanguage { get; set; } = "";
            public string PageSegMode { get; set; } = "";
            public int RejectedLatinTokens { get; set; }
            public double Score { get; set; }
        }

        private sealed class EnglishLineResult
        {
            public string Text { get; set; } = "";
            public float Confidence { get; set; }
        }

        private static Bitmap PreprocessBitmapForOcr(Bitmap source, out string applied)
        {
            applied = "grayscale,contrast,denoise,threshold";
            if (source == null)
                throw new ArgumentNullException(nameof(source));

            Bitmap working = null;
            try
            {
                working = new Bitmap(source.Width, source.Height, System.Drawing.Imaging.PixelFormat.Format24bppRgb);
                using (var g = Graphics.FromImage(working))
                {
                    g.Clear(Color.White);
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g.DrawImage(source, 0, 0, source.Width, source.Height);
                }

                var rect = new Rectangle(0, 0, working.Width, working.Height);
                var data = working.LockBits(rect, System.Drawing.Imaging.ImageLockMode.ReadWrite, System.Drawing.Imaging.PixelFormat.Format24bppRgb);
                try
                {
                    int stride = Math.Abs(data.Stride);
                    int length = stride * working.Height;
                    var buffer = new byte[length];
                    System.Runtime.InteropServices.Marshal.Copy(data.Scan0, buffer, 0, length);

                    var gray = new byte[working.Width * working.Height];
                    var histogram = new int[256];
                    long sum = 0;
                    for (int y = 0; y < working.Height; y++)
                    {
                        int row = y * stride;
                        for (int x = 0; x < working.Width; x++)
                        {
                            int offset = row + x * 3;
                            int value = (int)Math.Round(buffer[offset + 2] * 0.299 + buffer[offset + 1] * 0.587 + buffer[offset] * 0.114);
                            value = Math.Max(0, Math.Min(255, value));
                            gray[y * working.Width + x] = (byte)value;
                            histogram[value]++;
                            sum += value;
                        }
                    }

                    double mean = sum / (double)Math.Max(1, gray.Length);
                    int threshold = CalculateOtsuThreshold(histogram, gray.Length);
                    const double contrast = 1.35;
                    for (int y = 0; y < working.Height; y++)
                    {
                        int row = y * stride;
                        for (int x = 0; x < working.Width; x++)
                        {
                            int sourceGray = gray[y * working.Width + x];
                            int enhanced = (int)Math.Round(mean + (sourceGray - mean) * contrast);
                            enhanced = Math.Max(0, Math.Min(255, enhanced));
                            byte binary = enhanced < threshold ? (byte)0 : (byte)255;
                            int offset = row + x * 3;
                            buffer[offset] = binary;
                            buffer[offset + 1] = binary;
                            buffer[offset + 2] = binary;
                        }
                    }

                    DenoiseBinaryImage(buffer, stride, working.Width, working.Height);
                    double skewAngle = EstimateSkewAngle(buffer, stride, working.Width, working.Height);
                    System.Runtime.InteropServices.Marshal.Copy(buffer, 0, data.Scan0, length);
                    if (Math.Abs(skewAngle) >= 0.35)
                    {
                        applied += ",deskew";
                        Bitmap rotated = RotateBitmap(working, skewAngle);
                        working.UnlockBits(data);
                        data = null;
                        working.Dispose();
                        working = rotated;
                    }
                }
                finally
                {
                    if (data != null)
                        working.UnlockBits(data);
                }

                return working;
            }
            catch
            {
                if (working != null)
                    working.Dispose();
                applied = "none";
                return (Bitmap)source.Clone();
            }
        }

        private static int CalculateOtsuThreshold(int[] histogram, int total)
        {
            if (histogram == null || histogram.Length == 0 || total <= 0)
                return 160;

            double sum = 0;
            for (int i = 0; i < histogram.Length; i++)
                sum += i * histogram[i];

            double sumBackground = 0;
            int weightBackground = 0;
            double maxVariance = 0;
            int threshold = 160;
            for (int i = 0; i < histogram.Length; i++)
            {
                weightBackground += histogram[i];
                if (weightBackground == 0)
                    continue;

                int weightForeground = total - weightBackground;
                if (weightForeground == 0)
                    break;

                sumBackground += i * histogram[i];
                double meanBackground = sumBackground / weightBackground;
                double meanForeground = (sum - sumBackground) / weightForeground;
                double variance = weightBackground * (double)weightForeground * Math.Pow(meanBackground - meanForeground, 2);
                if (variance > maxVariance)
                {
                    maxVariance = variance;
                    threshold = i;
                }
            }

            return Math.Max(90, Math.Min(210, threshold));
        }

        private static void DenoiseBinaryImage(byte[] buffer, int stride, int width, int height)
        {
            if (buffer == null || width < 3 || height < 3)
                return;

            var original = (byte[])buffer.Clone();
            for (int y = 1; y < height - 1; y++)
            {
                int row = y * stride;
                for (int x = 1; x < width - 1; x++)
                {
                    int black = 0;
                    for (int yy = -1; yy <= 1; yy++)
                    {
                        int neighborRow = (y + yy) * stride;
                        for (int xx = -1; xx <= 1; xx++)
                        {
                            int offset = neighborRow + (x + xx) * 3;
                            if (original[offset] < 128)
                                black++;
                        }
                    }

                    int target = row + x * 3;
                    if (black <= 1)
                    {
                        buffer[target] = 255;
                        buffer[target + 1] = 255;
                        buffer[target + 2] = 255;
                    }
                    else if (black >= 8)
                    {
                        buffer[target] = 0;
                        buffer[target + 1] = 0;
                        buffer[target + 2] = 0;
                    }
                }
            }
        }

        private static double EstimateSkewAngle(byte[] buffer, int stride, int width, int height)
        {
            if (buffer == null || width < 200 || height < 200)
                return 0;

            int step = Math.Max(3, Math.Max(width, height) / 900);
            int sampledBlack = 0;
            double bestAngle = 0;
            double bestScore = 0;
            double centerX = width / 2.0;
            double centerY = height / 2.0;
            var angles = new[] { -2.5, -2.0, -1.5, -1.0, -0.5, 0.0, 0.5, 1.0, 1.5, 2.0, 2.5 };

            foreach (double angle in angles)
            {
                double radians = angle * Math.PI / 180.0;
                double sin = Math.Sin(radians);
                double cos = Math.Cos(radians);
                var projection = new int[height];
                int black = 0;

                for (int y = 0; y < height; y += step)
                {
                    int row = y * stride;
                    for (int x = 0; x < width; x += step)
                    {
                        if (buffer[row + x * 3] >= 128)
                            continue;

                        double dx = x - centerX;
                        double dy = y - centerY;
                        int projectedY = (int)Math.Round(dx * sin + dy * cos + centerY);
                        if (projectedY < 0 || projectedY >= height)
                            continue;

                        projection[projectedY]++;
                        black++;
                    }
                }

                if (angle == 0)
                    sampledBlack = black;
                if (black == 0)
                    continue;

                double score = 0;
                foreach (int value in projection)
                    score += value * value;
                score /= black;
                if (score > bestScore)
                {
                    bestScore = score;
                    bestAngle = angle;
                }
            }

            if (sampledBlack < 20 || Math.Abs(bestAngle) < 0.35)
                return 0;
            return bestAngle;
        }

        private static Bitmap RotateBitmap(Bitmap source, double angle)
        {
            var rotated = new Bitmap(source.Width, source.Height, System.Drawing.Imaging.PixelFormat.Format24bppRgb);
            using (var g = Graphics.FromImage(rotated))
            {
                g.Clear(Color.White);
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.TranslateTransform(source.Width / 2f, source.Height / 2f);
                g.RotateTransform((float)angle);
                g.TranslateTransform(-source.Width / 2f, -source.Height / 2f);
                g.DrawImage(source, 0, 0);
            }
            return rotated;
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

        public static string ResolvePrimaryOcrLanguageForTest(string lang)
        {
            return ResolveInitialPrimaryOcrLanguage(lang);
        }

        public static bool ShouldUseEnglishPageFallbackForTest(string requestedLanguage, string primaryText, float confidence)
        {
            return CanUseEnglishPageFallback(requestedLanguage, new OcrPassResult
            {
                Text = primaryText ?? "",
                Confidence = confidence,
                PrimaryLanguage = ResolveInitialPrimaryOcrLanguage(requestedLanguage)
            });
        }

        public static IList<string> FilterArabicDominantTokensForTest(IList<Tuple<string, float>> tokens, out int rejectedLatinTokens)
        {
            rejectedLatinTokens = 0;
            var words = (tokens ?? new List<Tuple<string, float>>())
                .Select((token, index) => new OcrWordBox
                {
                    Text = token == null ? "" : token.Item1,
                    Confidence = token == null ? 0 : token.Item2,
                    X = index * 10,
                    Y = 0,
                    Width = 8,
                    Height = 8,
                    Index = index
                })
                .ToList();
            int rejected = 0;
            var filtered = FilterLowConfidenceLatinTokens(words, ref rejected);
            rejectedLatinTokens = rejected;
            return filtered.Select(word => word.Text).ToList();
        }

        public static bool ShouldUseOcrLayoutForTest(IList<OcrLayoutLine> lines, double pageWidth, double pageHeight, float pageConfidence, bool rtlPrimary, out double layoutConfidence)
        {
            var layout = new OcrPageLayout
            {
                PageNumber = 1,
                PageWidth = pageWidth,
                PageHeight = pageHeight,
                Lines = lines ?? new List<OcrLayoutLine>()
            };
            layoutConfidence = CalculateLayoutConfidence(layout, pageConfidence, rtlPrimary);
            return layoutConfidence >= (rtlPrimary ? MinimumArabicLayoutConfidence : MinimumLayoutConfidence);
        }

        public static string SelectOcrEngineForLanguageForTest(string lang)
        {
            string primaryLanguage = ResolveInitialPrimaryOcrLanguage(lang);
            return ShouldUsePaddlePrimaryForOcr(lang, primaryLanguage) ? "PaddleOCR" : "Tesseract";
        }

        public static string ResolveProductionTesseractLanguageForTest(string lang)
        {
            return ResolveProductionTesseractLanguage(lang, ResolveInitialPrimaryOcrLanguage(lang));
        }

        public static OcrPageResult BuildPaddleOcrPageResultForTest(PaddleOcrLayoutResult layout, int pageNumber, string lang)
        {
            return BuildPaddleOcrPageResult(layout, pageNumber, lang);
        }

        private static bool ShouldUsePaddlePrimaryForOcr(string lang, string primaryLanguage)
        {
            return ExperimentalPaddleOcr &&
                   string.Equals(primaryLanguage, "fas", StringComparison.OrdinalIgnoreCase) &&
                   OcrLanguageMapper.SplitTesseractCodes(lang)
                       .Any(code => string.Equals(code, "fas", StringComparison.OrdinalIgnoreCase));
        }

        private static string ResolveProductionTesseractLanguage(string lang, string primaryLanguage)
        {
            return string.Equals(primaryLanguage, "fas", StringComparison.OrdinalIgnoreCase)
                ? "fas"
                : (string.IsNullOrWhiteSpace(lang) ? primaryLanguage : lang);
        }

        private static OcrPageResult BuildPaddleOcrPageResult(PaddleOcrLayoutResult layout, int pageNumber, string lang)
        {
            var sourcePage = layout == null || layout.Pages == null
                ? null
                : layout.Pages.OrderBy(p => p == null ? int.MaxValue : p.PageNumber).FirstOrDefault(p => p != null);
            if (sourcePage == null || sourcePage.Blocks == null || sourcePage.Blocks.Count == 0)
                throw new InvalidOperationException("PaddleOCR produced no usable word bounding boxes.");

            var pageLayout = new OcrPageLayout
            {
                PageNumber = pageNumber,
                PageWidth = sourcePage.Width,
                PageHeight = sourcePage.Height
            };

            foreach (var line in GroupPaddleWordsIntoLines(sourcePage.Blocks))
            {
                var ordered = IsArabicDominantPaddleLine(line)
                    ? line.OrderByDescending(w => w.X).ToList()
                    : line.OrderBy(w => w.X).ToList();
                string text = string.Join(" ", ordered.Select(w => RepairPaddleWordToken(w.Text))).Trim();
                if (string.IsNullOrWhiteSpace(text))
                    continue;

                double left = line.Min(w => w.X);
                double top = line.Min(w => w.Y);
                double right = line.Max(w => w.X + w.Width);
                double bottom = line.Max(w => w.Y + w.Height);
                pageLayout.Lines.Add(new OcrLayoutLine
                {
                    Text = text,
                    X = left,
                    Y = top,
                    Width = Math.Max(1, right - left),
                    Height = Math.Max(1, bottom - top),
                    Confidence = (float)line.Where(w => w.Confidence > 0).Select(w => NormalizeDiagnosticConfidence(w.Confidence)).DefaultIfEmpty(0).Average(),
                    IsRtl = RtlTextService.ContainsRtl(text)
                });
            }

            if (pageLayout.Lines.Count == 0)
                throw new InvalidOperationException("PaddleOCR produced no usable repaired text lines.");

            string pageText = string.Join(Environment.NewLine, pageLayout.Lines.Select(l => l.Text));
            double confidence = CalculatePaddleAverageConfidence(layout);
            return new OcrPageResult
            {
                PageNumber = pageNumber,
                Text = pageText,
                Confidence = (float)confidence,
                LanguageUsed = lang,
                IsRtl = RtlTextService.ContainsRtl(pageText),
                Layout = pageLayout,
                OcrPreprocessingApplied = "PaddleOCR",
                OcrPrimaryLanguage = "PaddleOCR:arabic",
                OcrPageSegModeSelected = "PaddleOCR",
                OcrLayoutConfidence = confidence,
                OcrLayoutFallbackUsed = false
            };
        }

        private static string ResolveInitialPrimaryOcrLanguage(string lang)
        {
            var codes = OcrLanguageMapper.SplitTesseractCodes(lang);
            if (codes.Count == 0)
                return "eng";

            if (codes.Any(code => string.Equals(code, "eng", StringComparison.OrdinalIgnoreCase)) &&
                !codes.Any(code => IsArabicOcrCode(code)))
                return "eng";

            if (codes.Any(code => string.Equals(code, "fas", StringComparison.OrdinalIgnoreCase)))
                return "fas";

            if (codes.Any(code => string.Equals(code, "ara", StringComparison.OrdinalIgnoreCase)))
                return "ara";

            if (codes.Any(code => string.Equals(code, "pus", StringComparison.OrdinalIgnoreCase)))
                return "pus";

            return codes[0];
        }

        private static bool IsArabicPrimaryLanguage(string lang)
        {
            string normalized = (lang ?? "").ToLowerInvariant();
            return normalized == "fas" || normalized == "pus" || normalized == "ara";
        }

        private static bool IsArabicOcrCode(string code)
        {
            return string.Equals(code, "fas", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(code, "pus", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(code, "ara", StringComparison.OrdinalIgnoreCase);
        }

        private static int CountArabicScriptLetters(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0;
            int count = 0;
            foreach (char c in text)
            {
                if (IsArabicScriptLetter(c))
                    count++;
            }
            return count;
        }

        private static int CountLatinLetters(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0;
            int count = 0;
            foreach (char c in text)
            {
                if (IsLatinLetter(c))
                    count++;
            }
            return count;
        }

        private static int CountDigits(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0;
            int count = 0;
            foreach (char c in text)
            {
                if (char.IsDigit(c))
                    count++;
            }
            return count;
        }

        private static bool IsArabicScriptLetter(char c)
        {
            if (!char.IsLetter(c)) return false;
            return (c >= '\u0600' && c <= '\u06FF') ||
                   (c >= '\u0750' && c <= '\u077F') ||
                   (c >= '\u08A0' && c <= '\u08FF') ||
                   (c >= '\uFB50' && c <= '\uFDFF') ||
                   (c >= '\uFE70' && c <= '\uFEFF');
        }

        private static bool IsLatinLetter(char c)
        {
            return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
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
