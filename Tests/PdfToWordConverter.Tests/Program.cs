using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Models;
using PdfToWordConverter.Services;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using PdfToWordConverter.Helpers;
using PdfToWordConverter.ViewModels;

namespace PdfToWordConverter.Tests
{
    internal static class Program
    {
        private static int Main()
        {
            var tests = new Action[]
            {
                TestOcrLanguageMapping,
                TestSettingsNormalization,
                TestMainViewModelDefaultsToAutoDetect,
                TestDariRtlParagraph,
                TestPashtoRtlParagraph,
                TestMixedDariEnglishTerms,
                TestMixedPashtoEnglishTerms,
                TestReversedRtlDetection,
                TestDocxBidiProperties,
                TestNoManualTextReversalOperations,
                TestPageSelectionParsing,
                TestNoOutputFileWhenMergeFails,
                TestSearchablePdfResolvesToNativeTextOnly,
                TestScannedPdfResolvesToOcr,
                TestNoOcrModeBlocksScannedPdf,
                TestOcrScannedPdfValidateLanguage,
                TestEnglishDocumentLanguagePlan,
                TestDariPersianDocumentLanguagePlan,
                TestPashtoMapsToPusFasEng,
                TestDariPashtoEnglishMapsToFasPusEng,
                TestSearchablePdfAutoKeepsOcrOff,
                TestEmptyDocumentLanguageDefaultsToAutoDetect,
                TestSelectableTextHintKeepsAutoOcrOff,
                TestScannedPdfPashtoUsesOcrAndPusFasEng,
                TestMissingPashtoTessdataBlocksOcrClearly,
                TestSearchablePdfUsesNativeLayoutPipeline,
                TestSearchablePdfDariPashtoEnglishUsesNativePath,
                TestNativeLayoutFailureDoesNotCallOcr,
                TestNativeWriterFailureDoesNotCallLegacyExportByDefault,
                TestOcrFriendlyMessageOnlyForOcrException,
                TestMixedPdfWithTextAndImagesUsesNativePath,
                TestSaveWordUsesDocxLayoutWriterForNativePath,
                TestNativeRtlRepairGenericTokens,
                TestNativeRtlRepairPreservesEnglishNumbersAndTechnicalTerms,
                TestNativeRtlRepairDoesNotReverseWholeLine,
                TestNativeRtlRepairHasNoProductionSampleHardcoding,
                TestNativeQualityBlocksUnsafeDocxWithoutSaving,
                TestNativeGoodRtlTextDoesNotTripReversedWarning,
                TestDirectFallbackAllowsSingleSuspiciousRtlLine,
                TestNativeUnsafeRtlUsesDirectSelectableTextFallbackWhenSafer,
                TestUsedDirectSelectableTextFallbackRoutesSaveWordAwayFromDocxLayoutWriter,
                TestDirectSelectableTextFallbackFormatsSimpleRtlParagraphs,
                TestDirectSelectableTextFallbackKeepsEnglishParagraphsLtr,
                TestDirectSelectableTextFallbackCleansRepeatedBoundaryLines,
                TestUnsafeNativeRtlStopsWhenDirectSelectableTextIsUnsafe,
                TestNativeWriterFailureDoesNotUseOldHiddenFallbackEvenWhenAllowed,
                TestStrictRtlValidationDoesNotFailRepairableNativeText,
                TestConvertUiHidesDigitsAndDpiWhenNative,
                TestNativePdfLayoutCreatesPageModel,
                TestNativeLayoutDocxPreservesRtlAndEnglishTerms,
                TestUiQuickButtonsUpdateSelectedDocumentLanguage,
                TestExtractSelectedPagesUsesCheckedPageThumbs,
                TestExtractSelectedPagesNoSelectionValidation,
                TestExtractSelectedPagesWritesExactSelection,
                TestPageRangeSplitStillWorksSeparately,
                TestReaderUsesLocalPdfWebViewUri,
                TestReaderThumbnailPageThreeSyncsStateAndUri,
                TestReaderPrevNextKeepsStateThumbnailAndUriInSync,
                TestReaderNavigationUsesOneBasedPageNumbers
            };

            var failures = new List<string>();
            foreach (var test in tests)
            {
                try
                {
                    test();
                    Console.WriteLine("[PASS] " + test.Method.Name);
                }
                catch (Exception ex)
                {
                    failures.Add(test.Method.Name + ": " + ex.Message);
                    Console.WriteLine("[FAIL] " + test.Method.Name + ": " + ex);
                }
            }

            if (failures.Count == 0)
            {
                Console.WriteLine("All focused checks passed.");
                return 0;
            }

            Console.WriteLine();
            Console.WriteLine("Failures:");
            foreach (var failure in failures)
                Console.WriteLine(" - " + failure);
            return 1;
        }

        private static void TestOcrLanguageMapping()
        {
            AssertEqual("eng", OcrLanguageMapper.GetTesseractLanguage(ConversionProfileMode.English, OcrLanguageMapper.AutoDetect, false), "English maps to eng");
            AssertEqual("fas+eng", OcrLanguageMapper.GetTesseractLanguage(ConversionProfileMode.Persian, OcrLanguageMapper.AutoDetect, false), "Persian maps to fas+eng");
            AssertEqual("pus+fas+eng", OcrLanguageMapper.GetTesseractLanguage(ConversionProfileMode.Pashto, OcrLanguageMapper.AutoDetect, false), "Pashto maps to pus+fas+eng");
            AssertEqual("ara+eng", OcrLanguageMapper.GetTesseractLanguage(ConversionProfileMode.Arabic, OcrLanguageMapper.AutoDetect, false), "Arabic maps to ara+eng");
            AssertEqual("fas+pus+eng", OcrLanguageMapper.GetTesseractLanguage(ConversionProfileMode.English, OcrLanguageMapper.English, true), "Forced Dari/Pashto wins");
            AssertEqual("arabic", OcrLanguageMapper.GetPaddleLanguage(ConversionProfileMode.Dari, OcrLanguageMapper.PersianDari), "Dari uses Paddle Arabic-script model");
            AssertEqual("en", OcrLanguageMapper.GetPaddleLanguage(ConversionProfileMode.English, OcrLanguageMapper.English), "English uses Paddle English model");
        }

        private static void TestSettingsNormalization()
        {
            AssertEqual(OcrLanguageMapper.AutoDetect, new AppSettings().DefaultDocumentLanguage, "AppSettings default document language is Auto Detect");
            var settings = new AppSettings();
            AppSettingsManager.ApplyLines(settings, new[]
            {
                "TessdataPath=C:\\OCR\\tessdata",
                "OcrLanguage=ara+eng",
                "Dpi=999",
                "DefaultConversionMode=OcrScannedPdf",
                "DigitMode=Arabic",
                "Theme=System",
                "LogFilePath=log.txt",
                "OutputFolder=C:\\Output"
            });

            string[] lines = AppSettingsManager.ToLines(settings);
            Assert(lines.Any(x => x == "TesseractDataPath=C:\\OCR\\tessdata"), "settings writer emits canonical tessdata key");
            Assert(lines.Any(x => x == "DefaultDocumentLanguage=" + OcrLanguageMapper.PersianDariPashtoEnglish), "old OCR language setting migrates to visible document language");
            Assert(!lines.Any(x => x.StartsWith("DefaultOcrLanguage=", StringComparison.Ordinal)), "settings writer stops emitting legacy OCR language key");
            Assert(lines.Any(x => x == "RenderDpi=300"), "invalid DPI normalizes to 300");
            Assert(lines.Any(x => x == "DefaultConversionMode=OcrScannedPdf"), "conversion mode is persisted");
            Assert(lines.Any(x => x == "DigitMode=Convert to Arabic-Indic digits"), "Arabic digit mode normalizes");
            Assert(lines.Any(x => x == "ThemeMode=System"), "theme alias normalizes");
            Assert(lines.Any(x => x.StartsWith("LogFilePath=", StringComparison.Ordinal) && Path.IsPathRooted(x.Substring("LogFilePath=".Length))), "log path becomes rooted");
        }

        private static void TestMainViewModelDefaultsToAutoDetect()
        {
            var movedSettings = TemporarilyMoveSettingsFiles();
            try
            {
                var vm = new MainViewModel();
                AssertEqual(OcrLanguageMapper.AutoDetect, vm.SelectedDocumentLanguage, "new MainViewModel defaults to Auto Detect when no setting exists");
                AssertSequence(
                    new[]
                    {
                        OcrLanguageMapper.AutoDetect,
                        OcrLanguageMapper.English,
                        OcrLanguageMapper.PersianDari,
                        OcrLanguageMapper.Pashto,
                        OcrLanguageMapper.PersianDariPashtoEnglish
                    },
                    vm.DocumentLanguages.Select(x => x.Name),
                    "document language buttons keep all visible options");
                Assert(vm.DocumentLanguages.Any(x => x.Name == OcrLanguageMapper.AutoDetect && x.IsSelected), "Auto Detect quick button is selected by default");
            }
            finally
            {
                RestoreSettingsFiles(movedSettings);
            }
        }

        private static void TestDariRtlParagraph()
        {
            string text = "اهمیت هوش مصنوعی در آموزش";
            Assert(RtlTextService.IsDominantRtl(text), "Dari paragraph is dominant RTL");
            Assert(!RtlTextService.ContainsLikelyReversedRtlText(text), "Dari logical paragraph is not flagged as reversed");
        }

        private static void TestPashtoRtlParagraph()
        {
            string text = "پښتو ژبه د افغانستان یوه مهمه ژبه ده";
            Assert(RtlTextService.IsDominantRtl(text), "Pashto paragraph is dominant RTL");
            Assert(RtlTextService.IsPashtoText(text), "Pashto-specific letters are detected");
            Assert(!RtlTextService.ContainsLikelyReversedRtlText(text), "Pashto logical paragraph is not flagged as reversed");
        }

        private static void TestMixedDariEnglishTerms()
        {
            string text = "در این سند AI و OCR برای تبدیل PDF به Word استفاده می‌شود.";
            string extracted = SaveAndReadDocxText(text, true);
            Assert(extracted.Contains("AI"), "AI remains readable");
            Assert(extracted.Contains("OCR"), "OCR remains readable");
            Assert(extracted.Contains("PDF"), "PDF remains readable");
            Assert(extracted.Contains("Word"), "Word remains readable");
        }

        private static void TestMixedPashtoEnglishTerms()
        {
            string text = "په دې PDF کې OCR او Machine Learning د Word لپاره کارول کېږي.";
            string extracted = SaveAndReadDocxText(text, true);
            Assert(extracted.Contains("PDF"), "PDF remains readable");
            Assert(extracted.Contains("OCR"), "OCR remains readable");
            Assert(extracted.Contains("Machine Learning"), "Machine Learning remains readable");
            Assert(extracted.Contains("Word"), "Word remains readable");
        }

        private static void TestReversedRtlDetection()
        {
            Assert(RtlTextService.ContainsLikelyReversedRtlText("شزومآ رد یعونصم شوه تیمها"), "known failing reversed line is detected");
            Assert(!RtlTextService.ContainsLikelyReversedRtlText("اهمیت هوش مصنوعی در آموزش"), "logical line is not detected as reversed");
        }

        private static void TestDocxBidiProperties()
        {
            string path = CreateTempDocxPath();
            try
            {
                var export = new ExportService();
                export.SaveAsWordAsync("اهمیت هوش مصنوعی در آموزش\r\n\r\nAI OCR PDF Word", path, true, true, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                using (var doc = WordprocessingDocument.Open(path, false))
                {
                    var validator = new OpenXmlValidator();
                    var errors = validator.Validate(doc).ToList();
                    Assert(errors.Count == 0, "generated DOCX is OpenXML-valid: " + string.Join(" | ", errors.Take(5).Select(e => e.Description + " at " + e.Path.XPath)));
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(body.Descendants<BiDi>().Any(), "DOCX contains paragraph bidi property");
                    Assert(body.Descendants<RightToLeftText>().Any(), "DOCX contains RTL run property");
                    Assert(body.Descendants<RunFonts>().Any(f => f.ComplexScript != null && !string.IsNullOrWhiteSpace(f.ComplexScript.Value)), "DOCX sets complex-script fonts");
                }
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static void TestNoManualTextReversalOperations()
        {
            string root = FindRepoRoot();
            var files = new[]
            {
                Path.Combine(root, "Services", "RtlTextService.cs"),
                Path.Combine(root, "Services", "PdfService.cs"),
                Path.Combine(root, "Services", "ExportService.cs"),
                Path.Combine(root, "tools", "paddleocr_layout.py")
            };

            string combined = string.Join("\n", files.Select(File.ReadAllText));
            Assert(!combined.Contains("Array.Reverse"), "C# source does not reverse character arrays");
            Assert(!combined.Contains("ConvertVisualToLogical"), "C# source does not call visual-to-logical reversal");
            Assert(!combined.Contains("ReverseVisual"), "C# source does not contain visual reversal helpers");
            Assert(!combined.Contains("_reverse_rtl_runs"), "Python helper does not contain RTL reversal helper");
            Assert(!combined.Contains("[::-1]"), "Python helper does not use slice reversal");
        }

        private static void TestPageSelectionParsing()
        {
            AssertSequence(new[] { 1, 2, 3, 5 }, PdfToolkitService.ParsePageSelection("3,1-2,5,2", 5), "page selection is unique and ordered");
            AssertSequence(new[] { 1, 2, 3 }, PdfToolkitService.ParsePageSelection("all", 3), "all selects every page");
            AssertThrows<ArgumentException>(() => PdfToolkitService.ParsePageSelection("x-y", 3), "invalid range throws");
            AssertThrows<ArgumentOutOfRangeException>(() => PdfToolkitService.ParsePageSelection("4", 3), "out-of-range page throws");
        }

        private static void TestNoOutputFileWhenMergeFails()
        {
            string missing = Path.Combine(Path.GetTempPath(), "missing-" + Guid.NewGuid().ToString("N") + ".pdf");
            string output = Path.Combine(Path.GetTempPath(), "merged-" + Guid.NewGuid().ToString("N") + ".pdf");
            try
            {
                var toolkit = new PdfToolkitService();
                AssertThrows<PdfProcessingException>(() =>
                    toolkit.MergeAsync(new[] { missing }, output, null, CancellationToken.None).GetAwaiter().GetResult(),
                    "missing merge input throws");
                Assert(!File.Exists(output), "failed merge does not create an output file");
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestSearchablePdfResolvesToNativeTextOnly()
        {
            string path = CreatePdfWithText("این متن قابل جستجو است و باید از OCR استفاده نکند.");
            try
            {
                var inspection = new PdfInspectionService().Inspect(path);
                var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
                {
                    InputPdfPath = path,
                    ConversionMode = ConversionMode.AutoSmart,
                    DocumentLanguage = OcrLanguageMapper.PersianDari,
                    Dpi = 300,
                    PreservePageBreaks = true
                }, inspection);
                Assert(plan.UseNativeText, "searchable PDF uses native text");
                Assert(!plan.UseOcr, "searchable PDF does not use OCR");
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static void TestScannedPdfResolvesToOcr()
        {
            string path = CreateEmptyPdf();
            try
            {
                var inspection = new PdfInspectionService().Inspect(path);
                var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
                {
                    InputPdfPath = path,
                    ConversionMode = ConversionMode.AutoSmart,
                    DocumentLanguage = OcrLanguageMapper.PersianDari,
                    Dpi = 300,
                    PreservePageBreaks = true
                }, inspection);
                Assert(!plan.UseNativeText, "scanned PDF does not use native text");
                Assert(plan.UseOcr, "scanned PDF uses OCR");
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static void TestNoOcrModeBlocksScannedPdf()
        {
            string path = CreateEmptyPdf();
            try
            {
                var inspection = new PdfInspectionService().Inspect(path);
                var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
                {
                    InputPdfPath = path,
                    ConversionMode = ConversionMode.PreserveLayout,
                    DocumentLanguage = OcrLanguageMapper.PersianDari,
                    Dpi = 300,
                    PreservePageBreaks = true
                }, inspection);
                Assert(!plan.UseOcr, "Editable Word - No OCR stays off even for scanned PDFs");
                Assert(!plan.UseNativeText, "No OCR mode does not switch to native text for scanned PDFs");
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static void TestOcrScannedPdfValidateLanguage()
        {
            string path = CreateEmptyPdf();
            try
            {
                var inspection = new PdfInspectionService().Inspect(path);
                var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
                {
                    InputPdfPath = path,
                    ConversionMode = ConversionMode.OcrScannedPdf,
                    DocumentLanguage = OcrLanguageMapper.English,
                    Dpi = 300,
                    PreservePageBreaks = true
                }, inspection);
                AssertEqual("eng", plan.TesseractLanguage, "OCR Scanned PDF resolves English tessdata language");
                var tessdata = Path.Combine(Path.GetTempPath(), "pdf-to-word-tests-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tessdata);
                try
                {
                    var ocr = new OcrService(tessdata);
                    AssertThrows<OcrException>(() => ocr.ValidateTessdataLanguages(plan.TesseractLanguage), "OCR mode validates tessdata language");
                }
                finally
                {
                    Directory.Delete(tessdata, true);
                }
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static void TestPashtoMapsToPusFasEng()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.OcrScannedPdf,
                DocumentLanguage = OcrLanguageMapper.Pashto,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, IsLikelyScanned = true, HasNativeText = false });

            AssertEqual("pus+fas+eng", plan.TesseractLanguage, "Pashto maps to pus+fas+eng");
            Assert(plan.IsRightToLeft, "Pashto resolves RTL true");
        }

        private static void TestDariPashtoEnglishMapsToFasPusEng()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.OcrScannedPdf,
                DocumentLanguage = OcrLanguageMapper.PersianDariPashtoEnglish,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, IsLikelyScanned = true, HasNativeText = false });

            AssertEqual("fas+pus+eng", plan.TesseractLanguage, "Dari/Pashto/English maps to fas+pus+eng");
            Assert(plan.IsRightToLeft, "Dari/Pashto/English resolves RTL true");
        }

        private static void TestEnglishDocumentLanguagePlan()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.OcrScannedPdf,
                DocumentLanguage = OcrLanguageMapper.English,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, IsLikelyScanned = true, HasNativeText = false, IsRightToLeftLikely = true });

            AssertEqual("eng", plan.TesseractLanguage, "English maps to eng");
            Assert(!plan.IsRightToLeft, "English resolves RTL false");
            AssertEqual(RtlLanguage.English, plan.RtlLanguage, "English resolves RtlLanguage.English");
        }

        private static void TestDariPersianDocumentLanguagePlan()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.OcrScannedPdf,
                DocumentLanguage = OcrLanguageMapper.PersianDari,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, IsLikelyScanned = true, HasNativeText = false });

            AssertEqual("fas+eng", plan.TesseractLanguage, "Dari/Persian maps to fas+eng");
            Assert(plan.IsRightToLeft, "Dari/Persian resolves RTL true");
            AssertEqual(RtlLanguage.PersianDari, plan.RtlLanguage, "Dari/Persian resolves RtlLanguage.PersianDari");
        }

        private static void TestSearchablePdfAutoKeepsOcrOff()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.AutoSmart,
                DocumentLanguage = OcrLanguageMapper.AutoDetect,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, HasNativeText = true, IsLikelyScanned = false, IsRightToLeftLikely = true });

            Assert(plan.UseNativeText, "searchable PDF + Auto uses native text");
            Assert(!plan.UseOcr, "searchable PDF + Auto keeps OCR off");
            AssertEqual("", plan.TesseractLanguage, "searchable PDF + Auto does not choose tessdata");
            Assert(plan.IsRightToLeft, "Auto searchable PDF uses inspection RTL hint");
        }

        private static void TestEmptyDocumentLanguageDefaultsToAutoDetect()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.OcrScannedPdf,
                DocumentLanguage = "",
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, IsLikelyScanned = true, HasNativeText = false, IsRightToLeftLikely = false });

            AssertEqual("eng", plan.TesseractLanguage, "empty document language falls back to Auto Detect OCR language");
            Assert(!plan.IsRightToLeft, "empty document language falls back to Auto Detect direction");
            AssertEqual(RtlLanguage.English, plan.RtlLanguage, "empty document language falls back to Auto Detect RtlLanguage");
        }

        private static void TestSelectableTextHintKeepsAutoOcrOff()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.AutoSmart,
                DocumentLanguage = OcrLanguageMapper.AutoDetect,
                SourceHasSelectableTextHint = true,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 8, HasNativeText = false, IsLikelyScanned = true, IsRightToLeftLikely = true });

            Assert(plan.UseNativeText, "selectable-text UI hint makes Auto use native text");
            Assert(!plan.UseOcr, "selectable-text UI hint keeps OCR off");
            AssertEqual("NativePdfLayout", plan.ExportPath, "selectable-text UI hint resolves native export path");
        }

        private static void TestScannedPdfPashtoUsesOcrAndPusFasEng()
        {
            var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
            {
                InputPdfPath = "sample.pdf",
                ConversionMode = ConversionMode.AutoSmart,
                DocumentLanguage = OcrLanguageMapper.Pashto,
                Dpi = 300,
                PreservePageBreaks = true
            }, new PdfInspectionResult { PageCount = 1, HasNativeText = false, IsLikelyScanned = true });

            Assert(!plan.UseNativeText, "scanned PDF + Pashto does not use native text");
            Assert(plan.UseOcr, "scanned PDF + Pashto uses OCR");
            AssertEqual("pus+fas+eng", plan.TesseractLanguage, "scanned PDF + Pashto uses pus+fas+eng");
            Assert(plan.IsRightToLeft, "scanned PDF + Pashto resolves RTL true");
        }

        private static void TestMissingPashtoTessdataBlocksOcrClearly()
        {
            var tessdata = Path.Combine(Path.GetTempPath(), "pdf-to-word-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tessdata);
            try
            {
                File.WriteAllText(Path.Combine(tessdata, "eng.traineddata"), "");
                File.WriteAllText(Path.Combine(tessdata, "fas.traineddata"), "");
                var ocr = new OcrService(tessdata);
                var ex = AssertThrows<OcrException>(() => ocr.ValidateTessdataLanguages("pus+fas+eng"), "missing Pashto tessdata blocks OCR");
                Assert(ex.Message.Contains("Pashto OCR requires pus.traineddata"), "missing Pashto message is clear");
            }
            finally
            {
                Directory.Delete(tessdata, true);
            }
        }

        private static void TestSearchablePdfUsesNativeLayoutPipeline()
        {
            string input = CreatePdfWithText("Native layout PDF keeps English terms AI OCR Word readable.");
            string output = CreateTempDocxPath();
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetDirectoryName(output),
                    SavePathProvider = (filter, defaultName) => output,
                    SuppressCompletionPrompt = true
                };

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(vm.LastConversionUsedNativeLayoutPath, "searchable PDF uses native layout path");
                Assert(!vm.LastConversionUsedOcr, "searchable PDF does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "normal native path does not use legacy ExportService fallback");
                AssertDocxValidNotEmpty(output, "native layout output DOCX is valid and not empty");
                string docxText = ReadDocxText(output);
                Assert(docxText.Contains("AI"), "English term AI stays readable");
                Assert(docxText.Contains("OCR"), "English term OCR stays readable");
                Assert(docxText.Contains("Word"), "English term Word stays readable");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestSearchablePdfDariPashtoEnglishUsesNativePath()
        {
            string input = CreatePdfWithText("Native searchable PDF should not run OCR when Dari Pashto English is selected.");
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetTempPath(),
                    SourceHasSelectableTextHint = true,
                    SuppressErrorDialogs = true
                };
                vm.SelectedDocumentLanguage = OcrLanguageMapper.PersianDariPashtoEnglish;

                bool converted = vm.ConvertAsync().GetAwaiter().GetResult();

                Assert(converted, "Convert button path succeeds for searchable PDF");
                Assert(vm.LastResolvedPlan != null, "Convert button stores resolved plan");
                Assert(vm.LastResolvedPlan.UseNativeText, "Convert button follows native plan");
                Assert(!vm.LastResolvedPlan.UseOcr, "Convert button keeps OCR off");
                Assert(vm.LastConversionUsedNativeLayoutPath, "Convert button calls native layout extraction");
                Assert(!vm.LastConversionUsedOcr, "Convert button does not call OCR");
                AssertEqual("OCR confidence: not run", vm.OcrConfidenceText, "native path leaves OCR summary untouched");
                AssertEqual("NativePdfLayout", vm.LastConversionExportPath, "Convert button records native export path");
                Assert(vm.LastConversionRoutingLog.Contains("Mode=AutoSmart"), "routing log records mode");
                Assert(vm.LastConversionRoutingLog.Contains("HasNativeText=True"), "routing log records native text inspection");
                Assert(vm.LastConversionRoutingLog.Contains("IsLikelyScanned=False"), "routing log records scanned inspection");
                Assert(vm.ConversionLog.Contains("UseNativeText=True"), "conversion log records UseNativeText");
                Assert(vm.ConversionLog.Contains("UseOcr=False"), "conversion log records UseOcr");
                Assert(vm.ConversionLog.Contains("ExportPath=NativePdfLayout"), "conversion log records export path");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestNativeLayoutFailureDoesNotCallOcr()
        {
            string input = CreatePdfWithText("Native extraction failure must not fallback to OCR.");
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetTempPath(),
                    SourceHasSelectableTextHint = true,
                    SuppressErrorDialogs = true,
                    NativeLayoutService = new FailingNativePdfLayoutExtractionService()
                };

                bool converted = vm.ConvertAsync().GetAwaiter().GetResult();

                Assert(!converted, "native layout failure stops conversion");
                Assert(vm.LastResolvedPlan != null && vm.LastResolvedPlan.UseNativeText, "failure occurred after native plan resolution");
                Assert(vm.LastResolvedPlan != null && !vm.LastResolvedPlan.UseOcr, "native failure plan keeps OCR off");
                Assert(!vm.LastConversionUsedOcr, "native layout failure does not call OCR");
                Assert(!vm.StatusMessage.Contains("OCR failed"), "native layout failure is not reported as OCR failure");
                Assert(vm.StatusMessage.Contains("Native layout"), "native layout failure message is shown");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestNativeWriterFailureDoesNotCallLegacyExportByDefault()
        {
            string input = CreatePdfWithText("Native writer failure must not use legacy export by default.");
            string output = CreateTempDocxPath();
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetDirectoryName(output),
                    SourceHasSelectableTextHint = true,
                    SavePathProvider = (filter, defaultName) => output,
                    SuppressCompletionPrompt = true,
                    SuppressErrorDialogs = true,
                    DocxLayoutWriterService = new FailingDocxLayoutWriter()
                };

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.LastWordExportUsedLegacyFallback, "native writer failure does not call legacy ExportService by default");
                Assert(!File.Exists(output), "native writer failure does not create fallback DOCX");
                Assert(vm.StatusMessage.Contains("Native PDF layout conversion failed"), "native writer failure shows native PDF error");
                Assert(!vm.StatusMessage.Contains("OCR failed"), "native writer failure is not reported as OCR failure");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestNativeWriterFailureDoesNotUseOldHiddenFallbackEvenWhenAllowed()
        {
            string input = CreatePdfWithText("Native writer failure must still stop without hidden fallback.");
            string output = CreateTempDocxPath();
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetDirectoryName(output),
                    SourceHasSelectableTextHint = true,
                    SavePathProvider = (filter, defaultName) => output,
                    SuppressCompletionPrompt = true,
                    SuppressErrorDialogs = true,
                    AllowLegacyFallback = true,
                    DocxLayoutWriterService = new FailingDocxLayoutWriter()
                };

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.LastWordExportUsedLegacyFallback, "native writer failure does not call old legacy fallback even when flag is enabled");
                Assert(!File.Exists(output), "native writer failure does not create hidden fallback DOCX");
                Assert(vm.StatusMessage.Contains("Native PDF layout conversion failed"), "native writer failure still reports native PDF error");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestOcrFriendlyMessageOnlyForOcrException()
        {
            var vm = new MainViewModel();

            string ocrMessage = vm.GetFriendlyErrorMessageForTest(new OcrException("OCR engine failed."));
            Assert(ocrMessage.Contains("OCR"), "OcrException keeps OCR-specific message");

            string nativeMessage = vm.GetFriendlyErrorMessageForTest(new PdfProcessingException("Native PDF layout conversion failed: writer could not save."));
            Assert(nativeMessage.StartsWith("Native PDF layout conversion failed", StringComparison.Ordinal), "native PDF errors keep native message");
            Assert(!nativeMessage.Contains("300 or 400 DPI"), "native PDF errors do not show DPI advice");

            string genericMessage = vm.GetFriendlyErrorMessageForTest(new InvalidOperationException("This diagnostic mentions OCR but is not an OCR exception."));
            Assert(!genericMessage.StartsWith("OCR failed", StringComparison.Ordinal), "non-OcrException text containing OCR is not remapped");
            Assert(!genericMessage.Contains("300 or 400 DPI"), "non-OcrException text containing OCR does not show DPI advice");
        }

        private static void TestMixedPdfWithTextAndImagesUsesNativePath()
        {
            string input = CreatePdfWithTextAndImage("Mixed searchable PDF has strong native text plus an embedded image.");
            try
            {
                var inspection = new PdfInspectionService().Inspect(input);
                Assert(inspection.HasNativeText, "mixed PDF inspection finds native text");
                Assert(inspection.HasImages, "mixed PDF inspection finds image content");
                Assert(inspection.HasMixedTextAndImages, "mixed PDF inspection flags mixed text and images");
                Assert(!inspection.IsLikelyScanned, "mixed text and images is not marked scanned");

                var plan = new ConversionPlanResolver().Resolve(new ConversionRequest
                {
                    InputPdfPath = input,
                    ConversionMode = ConversionMode.AutoSmart,
                    DocumentLanguage = OcrLanguageMapper.English,
                    Dpi = 300,
                    PreservePageBreaks = true
                }, inspection);

                Assert(plan.UseNativeText, "mixed PDF + Auto uses native path");
                Assert(!plan.UseOcr, "mixed PDF + Auto keeps OCR off");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestSaveWordUsesDocxLayoutWriterForNativePath()
        {
            string input = CreatePdfWithText("Save Word must use DocxLayoutWriter for native path.");
            string output = CreateTempDocxPath();
            try
            {
                var writer = new CountingDocxLayoutWriter();
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetDirectoryName(output),
                    SourceHasSelectableTextHint = true,
                    SavePathProvider = (filter, defaultName) => output,
                    SuppressCompletionPrompt = true,
                    SuppressErrorDialogs = true,
                    DocxLayoutWriterService = writer
                };

                vm.SaveWordAsync().GetAwaiter().GetResult();

                AssertEqual(1, writer.SaveCount, "SaveWord calls DocxLayoutWriter once for native path");
                Assert(vm.LastConversionUsedNativeLayoutPath, "SaveWord native path extracts native layout");
                Assert(!vm.LastConversionUsedOcr, "SaveWord native path does not OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "SaveWord native path does not use legacy fallback");
                AssertDocxValidNotEmpty(output, "SaveWord native writer output is valid");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestNativeRtlRepairGenericTokens()
        {
            string reversed = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            string logical = "\u0622\u0645\u0648\u0632\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u0627\u0647\u0645\u06CC\u062A";
            var quality = new NativeTextQualityValidator();
            var repair = new NativeRtlTextRepairService();

            Assert(quality.Evaluate(reversed).NeedsRepair, "high reversed RTL token count triggers repair gate");
            var repaired = repair.RepairText(reversed, true);

            AssertEqual(logical, repaired.Text, "generic RTL token repair reverses only unsafe tokens");
            Assert(!quality.Evaluate(repaired.Text).NeedsRepair, "repaired RTL tokens pass quality validation");
        }

        private static void TestNativeRtlRepairPreservesEnglishNumbersAndTechnicalTerms()
        {
            string reversed = "\u06CC\u0639\u0648\u0646\u0635\u0645 AI OCR PDF Word HTML CSS PHP MySQL URL 123";
            var repaired = new NativeRtlTextRepairService().RepairText(reversed, true);

            Assert(repaired.Text.Contains("\u0645\u0635\u0646\u0648\u0639\u06CC"), "RTL token is repaired");
            Assert(repaired.Text.Contains("AI"), "AI remains readable");
            Assert(repaired.Text.Contains("OCR"), "OCR remains readable");
            Assert(repaired.Text.Contains("PDF"), "PDF remains readable");
            Assert(repaired.Text.Contains("Word"), "Word remains readable");
            Assert(repaired.Text.Contains("HTML"), "HTML remains readable");
            Assert(repaired.Text.Contains("CSS"), "CSS remains readable");
            Assert(repaired.Text.Contains("PHP"), "PHP remains readable");
            Assert(repaired.Text.Contains("MySQL"), "MySQL remains readable");
            Assert(repaired.Text.Contains("URL"), "URL remains readable");
            Assert(repaired.Text.Contains("123"), "numbers remain unchanged");
        }

        private static void TestNativeRtlRepairDoesNotReverseWholeLine()
        {
            string raw = "\u0634\u0632\u0648\u0645\u0622 AI 123 \u06CC\u0639\u0648\u0646\u0635\u0645";
            string fullLineReverse = NativeRtlTextRepairService.ReverseGraphemes(raw);
            string repaired = new NativeRtlTextRepairService().RepairText(raw, true).Text;

            Assert(!string.Equals(fullLineReverse, repaired, StringComparison.Ordinal), "repair does not reverse the full line");
            Assert(repaired.Contains("\u0622\u0645\u0648\u0632\u0634 AI 123 \u0645\u0635\u0646\u0648\u0639\u06CC"), "token order and English/numbers remain in place");
        }

        private static void TestNativeRtlRepairHasNoProductionSampleHardcoding()
        {
            string root = FindRepoRoot();
            var files = new[]
            {
                Path.Combine(root, "Services", "NativeRtlTextRepairService.cs"),
                Path.Combine(root, "Services", "NativeTextQualityValidator.cs"),
                Path.Combine(root, "Services", "RtlTextService.cs"),
                Path.Combine(root, "Services", "NativePdfLayoutExtractionService.cs")
            };
            string production = string.Join("\n", files.Select(File.ReadAllText));

            Assert(!production.Contains("\u0634\u0632\u0648\u0645\u0622"), "production repair code does not hardcode reversed sample text");
            Assert(!production.Contains("\u06CC\u0639\u0648\u0646\u0635\u0645"), "production repair code does not hardcode reversed sample words");
            Assert(!production.Contains("\\u0634\\u0632\\u0648\\u0645\\u0622"), "production repair code does not hardcode escaped reversed sample text");
            Assert(!production.Contains("\\u06CC\\u0639\\u0648\\u0646\\u0635\\u0645"), "production repair code does not hardcode escaped reversed sample words");
        }

        private static void TestNativeQualityBlocksUnsafeDocxWithoutSaving()
        {
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var layout = BuildManualNativeLayout(badRtl, true);
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = true,
                    RtlLanguage = RtlLanguage.PersianDari
                };

                var ex = AssertThrows<InvalidOperationException>(() =>
                    new DocxLayoutWriter().SaveAsync(layout, output, plan, true, null, CancellationToken.None)
                        .GetAwaiter()
                        .GetResult(),
                    "unsafe native RTL layout is blocked before DOCX save");

                Assert(ex.Message.Contains("Native RTL text extraction failed quality validation"), "unsafe native RTL shows quality validation error");
                Assert(!File.Exists(output), "corrupted reversed RTL DOCX is not saved");
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeGoodRtlTextDoesNotTripReversedWarning()
        {
            string input = CreatePdfWithText("Searchable host PDF for native RTL good text.");
            string output = CreateTempDocxPath();
            string goodRtl = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u062F\u0631 \u0622\u0645\u0648\u0632\u0634";
            try
            {
                Assert(!RtlTextService.ContainsLikelyReversedRtlText(goodRtl), "known good RTL text is not flagged");
                var vm = CreateNativeRtlSaveViewModel(input, output, goodRtl);

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.ConversionLog.Contains("Possible RTL extraction-order issue detected."), "known good RTL text logs no reversal warning");
                Assert(!vm.LastConversionUsedOcr, "known good native RTL does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "known good native RTL does not call legacy ExportService");
                AssertDocxValidNotEmpty(output, "known good native RTL creates DOCX");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestDirectFallbackAllowsSingleSuspiciousRtlLine()
        {
            var method = typeof(MainViewModel).GetMethod(
                "GetDirectFallbackRejectedReason",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
            Assert(method != null, "direct fallback rejection helper is available");

            string reason = (string)method.Invoke(
                null,
                new object[]
                {
                    "Readable direct selectable text",
                    new NativeTextQualityResult { TotalRtlTokens = 3, LikelyReversedTokens = 1, SuspiciousRtlLines = 0, ReversedTokenRatio = 0.33, NeedsRepair = false },
                    5.0,
                    40.0,
                    1,
                    1.0,
                    1.0,
                    true
                });

            AssertEqual("", reason, "direct fallback is not rejected only because one RTL line is suspicious");
        }

        private static void TestNativeUnsafeRtlUsesDirectSelectableTextFallbackWhenSafer()
        {
            string directText = "Direct selectable text fallback keeps readable output.";
            string input = CreatePdfWithText(directText);
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            string repairedRtl = "\u0622\u0645\u0648\u0632\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u0627\u0647\u0645\u06CC\u062A";
            try
            {
                Assert(RtlTextService.ContainsLikelyReversedRtlText(badRtl), "known bad reversed RTL string is detected");
                var vm = CreateNativeRtlSaveViewModel(input, output, repairedRtl, badRtl, 60, 60);

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(vm.LastConversionUsedDirectSelectableTextFallback, "unsafe native RTL uses controlled direct selectable text fallback");
                Assert(!vm.LastConversionUsedOcr, "unsafe native RTL fallback does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "unsafe native RTL fallback does not call old legacy fallback");
                AssertEqual("DirectSelectableTextFallback", vm.LastConversionExportPath, "direct fallback is recorded as final export path");
                Assert(vm.ConversionLog.Contains("RawQuality="), "raw native quality is logged");
                Assert(vm.ConversionLog.Contains("PlainQuality="), "plain native quality is logged");
                Assert(vm.ConversionLog.Contains("RtlTokensRepaired=60"), "repaired token count is logged");
                Assert(vm.ConversionLog.Contains("RepairedRatio=1.00"), "repaired ratio is logged");
                Assert(vm.ConversionLog.Contains("DirectTextLength="), "direct selectable text length is logged");
                Assert(vm.ConversionLog.Contains("DirectQuality="), "direct selectable text quality is logged");
                Assert(vm.ConversionLog.Contains("DirectReversedLines="), "direct selectable text reversed line count is logged");
                Assert(vm.ConversionLog.Contains("NativeRisk="), "native risk is logged");
                Assert(vm.ConversionLog.Contains("DirectRisk="), "direct risk is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=DirectSelectableTextFallback"), "final direct fallback source is logged");
                Assert(vm.ConversionLog.Contains("FallbackFormatting=SimpleRtlParagraphs"), "direct fallback formatting mode is logged");
                Assert(vm.ConversionLog.Contains("FallbackHeaderFooterCleanup=true"), "direct fallback header/footer cleanup is logged");
                Assert(vm.ConversionLog.Contains("RemovedRepeatedLines="), "direct fallback repeated-line cleanup count is logged");
                Assert(vm.ConversionLog.Contains("RemovedPageNumbers="), "direct fallback page-number cleanup count is logged");
                Assert(vm.ConversionLog.Contains("FallbackDirectionMode=PerParagraphStrict"), "direct fallback strict direction mode is logged");
                Assert(vm.ConversionLog.Contains("RtlParagraphs="), "direct fallback RTL paragraph count is logged");
                Assert(vm.ConversionLog.Contains("LtrParagraphs="), "direct fallback LTR paragraph count is logged");
                Assert(vm.ConversionLog.Contains("UseOcr=false"), "direct fallback logs OCR disabled");
                Assert(vm.ConversionLog.Contains("Layout simplified because native RTL layout extraction was unsafe."), "unsafe native layout warning is logged");
                AssertDocxValidNotEmpty(output, "controlled direct fallback creates DOCX");
                string text = ReadDocxText(output);
                Assert(text.Contains("Direct selectable text fallback"), "DOCX contains direct selectable text fallback");
                Assert(!text.Contains("\u0634\u0632\u0648\u0645\u0622"), "DOCX does not contain corrupted native RTL token");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestUsedDirectSelectableTextFallbackRoutesSaveWordAwayFromDocxLayoutWriter()
        {
            string directText = "Direct selectable fallback bypasses native writer.";
            string input = CreatePdfWithText(directText);
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            string repairedRtl = "\u0622\u0645\u0648\u0632\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u0627\u0647\u0645\u06CC\u062A";
            try
            {
                var writer = new CountingDocxLayoutWriter();
                var vm = CreateNativeRtlSaveViewModel(input, output, repairedRtl, badRtl, 60, 60);
                vm.DocxLayoutWriterService = writer;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(vm.LastConversionUsedDirectSelectableTextFallback, "direct selectable fallback is marked on ViewModel");
                AssertEqual(0, writer.SaveCount, "direct selectable fallback routes SaveWord away from DocxLayoutWriter");
                Assert(!vm.LastConversionUsedOcr, "direct selectable fallback does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "direct selectable fallback is not old legacy fallback");
                AssertDocxValidNotEmpty(output, "direct selectable fallback saves editable DOCX");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestDirectSelectableTextFallbackFormatsSimpleRtlParagraphs()
        {
            string output = CreateTempDocxPath();
            string dariText = "\u062F\u0631\u06CC \u0645\u062A\u0646";
            string persianText = "\u0641\u0627\u0631\u0633\u06CC \u0645\u062A\u0646";
            string pashtoText = "\u067E\u069A\u062A\u0648 \u0645\u062A\u0646";
            string fallbackText = "\n\n" + dariText + " AI\n" + persianText + " OCR\n" + pashtoText + " PDF Word\n\n\n--- Page 2 ---\n\nEnglish AI OCR PDF Word";
            try
            {
                var direction = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true);

                AssertEqual(3, direction.Item3, "direct fallback counts Arabic-script paragraphs as RTL");
                AssertEqual(1, direction.Item4, "direct fallback counts English paragraphs as LTR");
                AssertDocxValidNotEmpty(output, "direct selectable fallback creates editable DOCX");
                string text = ReadDocxText(output);
                Assert(text.Contains(dariText), "Dari paragraph remains readable");
                Assert(text.Contains(persianText), "Persian paragraph remains readable");
                Assert(text.Contains(pashtoText), "Pashto paragraph remains readable");
                Assert(text.Contains("AI"), "AI remains readable in direct fallback");
                Assert(text.Contains("OCR"), "OCR remains readable in direct fallback");
                Assert(text.Contains("PDF"), "PDF remains readable in direct fallback");
                Assert(text.Contains("Word"), "Word remains readable in direct fallback");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var paragraphs = body.Elements<Paragraph>().ToList();
                    foreach (string rtlText in new[] { dariText, persianText, pashtoText })
                    {
                        var rtlParagraph = paragraphs.FirstOrDefault(p => p.InnerText.Contains(rtlText));
                        Assert(rtlParagraph != null, "direct fallback has an Arabic-script paragraph");
                        var pPr = rtlParagraph.ParagraphProperties;
                        Assert(pPr != null && pPr.GetFirstChild<BiDi>() != null, "direct fallback Arabic-script paragraph has bidi settings");
                        var justification = pPr == null ? null : pPr.GetFirstChild<Justification>();
                        Assert(justification != null && justification.Val != null && justification.Val.Value == JustificationValues.Right, "direct fallback Arabic-script paragraph is right aligned");
                        Assert(rtlParagraph.Descendants<RightToLeftText>().Any(), "direct fallback Arabic-script paragraph has RTL run settings");
                        Assert(rtlParagraph.Descendants<RunFonts>().Any(f => f.ComplexScript != null && !string.IsNullOrWhiteSpace(f.ComplexScript.Value)), "direct fallback Arabic-script paragraph sets complex-script font");
                    }
                    Assert(body.Descendants<Break>().Any(b => b.Type != null && b.Type.Value == BreakValues.Page), "direct fallback preserves page break markers");

                    int nonPageBlankParagraphs = paragraphs.Count(p => string.IsNullOrWhiteSpace(p.InnerText) && !p.Descendants<Break>().Any());
                    Assert(nonPageBlankParagraphs <= 1, "direct fallback collapses excessive empty lines");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestDirectSelectableTextFallbackKeepsEnglishParagraphsLtr()
        {
            string output = CreateTempDocxPath();
            string first = "English punctuation: AI/OCR, PDF-to-Word (ready).";
            string second = "Numbers 1, 2, 3 stay in order.";
            string fallbackText = first + "\n\n" + second;
            try
            {
                var direction = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true);

                AssertEqual(0, direction.Item3, "English-only direct fallback writes no RTL paragraphs");
                AssertEqual(2, direction.Item4, "English-only direct fallback writes LTR paragraphs");
                AssertDocxValidNotEmpty(output, "English direct fallback creates editable DOCX");
                string text = ReadDocxText(output);
                Assert(text.Contains(first), "English punctuation remains readable");
                Assert(text.Contains(second), "English numbered punctuation remains readable");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(!body.Descendants<BiDi>().Any(), "English direct fallback body has no bidi paragraph settings");
                    Assert(!body.Descendants<RightToLeftText>().Any(), "English direct fallback body has no RTL run settings");
                    foreach (var paragraph in body.Elements<Paragraph>().Where(p => p.InnerText.Contains("English") || p.InnerText.Contains("Numbers")))
                    {
                        var justification = paragraph.ParagraphProperties == null ? null : paragraph.ParagraphProperties.GetFirstChild<Justification>();
                        Assert(justification != null && justification.Val != null && justification.Val.Value == JustificationValues.Left, "English direct fallback paragraph is left aligned");
                    }
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestDirectSelectableTextFallbackCleansRepeatedBoundaryLines()
        {
            string output = CreateTempDocxPath();
            string repeatedTop = "Repeated boundary label";
            string repeatedBottom = "Repeated boundary note";
            string sharedMiddle = "Shared middle content remains";
            string fallbackText = string.Join("\n", new[]
            {
                "--- Page 1 ---",
                repeatedTop,
                "1",
                "Unique content page one",
                sharedMiddle,
                "Detail line page one",
                repeatedBottom,
                "--- Page 2 ---",
                repeatedTop,
                "2",
                "Unique content page two",
                sharedMiddle,
                "Detail line page two",
                repeatedBottom,
                "--- Page 3 ---",
                repeatedTop,
                "3",
                "Unique content page three",
                sharedMiddle,
                "Detail line page three",
                repeatedBottom
            });

            try
            {
                var cleanup = SaveDirectSelectableTextFallbackDocx(fallbackText, output, false, true);

                AssertEqual(6, cleanup.Item1, "direct fallback removes repeated boundary lines");
                AssertEqual(3, cleanup.Item2, "direct fallback removes standalone page numbers");
                AssertDocxValidNotEmpty(output, "direct fallback cleanup creates editable DOCX");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var paragraphs = doc.MainDocumentPart.Document.Body.Elements<Paragraph>()
                        .Select(p => p.InnerText)
                        .Where(x => !string.IsNullOrWhiteSpace(x))
                        .ToList();

                    Assert(!paragraphs.Any(x => x == repeatedTop), "repeated top boundary line is removed from body");
                    Assert(!paragraphs.Any(x => x == repeatedBottom), "repeated bottom boundary line is removed from body");
                    Assert(!paragraphs.Any(x => x == "1" || x == "2" || x == "3"), "standalone page numbers are removed from body");
                    AssertEqual(3, paragraphs.Count(x => x == sharedMiddle), "normal repeated middle content remains");
                    Assert(paragraphs.Contains("Unique content page one"), "normal first page content remains");
                    Assert(paragraphs.Contains("Unique content page two"), "normal second page content remains");
                    Assert(paragraphs.Contains("Unique content page three"), "normal third page content remains");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestUnsafeNativeRtlStopsWhenDirectSelectableTextIsUnsafe()
        {
            string input = CreateEmptyPdf();
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var vm = CreateNativeRtlSaveViewModel(input, output, badRtl, badRtl, 3, 3);

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!File.Exists(output), "unsafe native RTL and unsafe direct text do not save DOCX");
                Assert(!vm.LastConversionUsedOcr, "unsafe native RTL failure does not call OCR");
                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "unsafe direct text is not marked as fallback");
                Assert(!vm.LastWordExportUsedLegacyFallback, "unsafe native RTL failure does not call old legacy fallback");
                Assert(vm.ConversionLog.Contains("DirectTextLength=0"), "empty direct selectable text length is logged before failing");
                Assert(vm.ConversionLog.Contains("DirectFallbackRejectedReason=DirectTextEmpty"), "empty direct selectable text rejection reason is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=None"), "failed direct fallback logs no final text source");
                Assert(vm.StatusMessage.Contains("Native RTL text extraction failed quality validation"), "unsafe native RTL failure shows quality validation error");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestStrictRtlValidationDoesNotFailRepairableNativeText()
        {
            string input = CreatePdfWithText("Searchable host PDF for strict RTL validation.");
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetTempPath(),
                    SourceHasSelectableTextHint = true,
                    SuppressErrorDialogs = true,
                    StrictRtlValidation = true,
                    NativeLayoutService = new FixedNativePdfLayoutExtractionService(BuildManualNativeLayout(badRtl, true))
                };
                vm.SelectedDocumentLanguage = OcrLanguageMapper.PersianDari;

                bool converted = vm.ConvertAsync().GetAwaiter().GetResult();

                Assert(converted, "strict RTL validation can use controlled direct text fallback");
                Assert(vm.LastConversionUsedDirectSelectableTextFallback, "strict path marks controlled direct selectable text fallback");
                Assert(vm.ConversionLog.Contains("FinalTextSource=DirectSelectableTextFallback"), "strict path logs direct fallback final source");
                Assert(!vm.StatusMessage.Contains("Visual Reference"), "strict path does not suggest Visual Reference");
                Assert(!vm.LastConversionUsedOcr, "strict RTL fallback does not call OCR");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestConvertUiHidesDigitsAndDpiWhenNative()
        {
            string root = FindRepoRoot();
            string xaml = File.ReadAllText(Path.Combine(root, "Views", "MainWindow.xaml"));
            int convertStart = xaml.IndexOf("<!-- CONVERT TAB -->", StringComparison.Ordinal);
            int previewStart = xaml.IndexOf("<!-- Preview area -->", convertStart, StringComparison.Ordinal);
            Assert(convertStart >= 0 && previewStart > convertStart, "Convert tab XAML section is found");
            string convertSection = xaml.Substring(convertStart, previewStart - convertStart);
            Assert(!convertSection.Contains("Text=\"Digits\""), "Digits label is hidden from Convert UI");
            Assert(!convertSection.Contains("DigitModes"), "Digits combo is removed from Convert UI");
            Assert(convertSection.Contains("DpiVisibility"), "DPI control visibility is bound");

            string input = CreatePdfWithText("DPI visibility sample.");
            try
            {
                var vm = new MainViewModel { SelectedFilePath = input, SourceHasSelectableTextHint = true };
                vm.SelectedMode = vm.ConversionModes.First(x => x.Mode == ConversionMode.AutoSmart);
                Assert(!vm.IsDpiVisible, "Auto searchable PDF hides DPI");
                vm.SelectedMode = vm.ConversionModes.First(x => x.Mode == ConversionMode.OcrScannedPdf);
                Assert(vm.IsDpiVisible, "OCR mode shows DPI");
                vm.SelectedMode = vm.ConversionModes.First(x => x.Mode == ConversionMode.PreserveLayout);
                Assert(!vm.IsDpiVisible, "No OCR mode hides DPI");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestNativePdfLayoutCreatesPageModel()
        {
            string input = CreatePdfWithText("Native PageModel extraction creates text blocks and lines.");
            try
            {
                var service = new NativePdfLayoutExtractionService();
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = false,
                    RtlLanguage = RtlLanguage.English
                };
                var layout = service.ExtractAsync(input, plan, null, CancellationToken.None).GetAwaiter().GetResult();

                Assert(layout.Pages.Count == 1, "PageModel created for searchable PDF");
                Assert(layout.Pages[0].Width > 0 && layout.Pages[0].Height > 0, "PageModel has page size");
                Assert(layout.Pages[0].Blocks.Count > 0, "PageModel has text blocks");
                Assert(layout.Pages[0].Blocks.Any(b => b.Lines.Count > 0), "PageModel has text lines");
                Assert(layout.PlainText.Contains("PageModel"), "native layout plain text contains extracted words");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestNativeLayoutDocxPreservesRtlAndEnglishTerms()
        {
            string output = CreateTempDocxPath();
            string rtlText = "\u0627\u0647\u0645\u06CC\u062A \u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC";
            string reversed = new string(rtlText.Reverse().ToArray());
            try
            {
                var layout = BuildManualNativeLayout(rtlText + " AI OCR PDF Word", true);
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = true,
                    RtlLanguage = RtlLanguage.PersianDari
                };

                new DocxLayoutWriter().SaveAsync(layout, output, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(output, "native layout RTL DOCX is valid and not empty");
                string text = ReadDocxText(output);
                Assert(text.Contains(rtlText), "RTL text is not reversed by native DOCX writer");
                Assert(!text.Contains(reversed), "reversed RTL text is not emitted");
                Assert(text.Contains("AI"), "AI stays readable in RTL paragraph");
                Assert(text.Contains("OCR"), "OCR stays readable in RTL paragraph");
                Assert(text.Contains("PDF"), "PDF stays readable in RTL paragraph");
                Assert(text.Contains("Word"), "Word stays readable in RTL paragraph");
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestUiQuickButtonsUpdateSelectedDocumentLanguage()
        {
            var vm = new MainViewModel();
            vm.SelectDocumentLanguageCommand.Execute(OcrLanguageMapper.English);
            AssertEqual(OcrLanguageMapper.English, vm.SelectedDocumentLanguage, "quick button command updates selected document language");
            Assert(vm.DocumentLanguages.Any(x => x.Name == OcrLanguageMapper.English && x.IsSelected), "English quick button becomes selected");
            Assert(!vm.DocumentLanguages.Any(x => x.Name == OcrLanguageMapper.Arabic), "Arabic is not visible in document language buttons");
            vm.SelectDocumentLanguageCommand.Execute(OcrLanguageMapper.Arabic);
            AssertEqual(OcrLanguageMapper.PersianDariPashtoEnglish, vm.SelectedDocumentLanguage, "old Arabic selection normalizes to visible combined language");
        }

        private static void TestExtractSelectedPagesUsesCheckedPageThumbs()
        {
            var vm = new MainViewModel();
            AddSelectionThumbs(vm, 5, new[] { 5, 1, 3, 3 });

            AssertSequence(new[] { 1, 3, 5 }, vm.GetCheckedPageNumbersForSplit(), "checked thumbnails provide sorted distinct pages");
        }

        private static void TestExtractSelectedPagesNoSelectionValidation()
        {
            string input = CreatePdfWithMarkedPages(2);
            try
            {
                var vm = CreateSplitViewModel(input, Path.Combine(Path.GetTempPath(), "unused-" + Guid.NewGuid().ToString("N") + ".pdf"));
                AddSelectionThumbs(vm, 2, new int[0]);

                vm.ExtractSelectedPagesAsync().GetAwaiter().GetResult();

                Assert(vm.StatusMessage.Contains("Select one or more pages first."), "no selected pages shows clear validation message");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestExtractSelectedPagesWritesExactSelection()
        {
            string input = CreatePdfWithMarkedPages(5);
            string output = Path.Combine(Path.GetTempPath(), "selected-pages-" + Guid.NewGuid().ToString("N") + ".pdf");
            try
            {
                var vm = CreateSplitViewModel(input, output);
                AddSelectionThumbs(vm, 5, new[] { 1, 3, 5 });

                vm.ExtractSelectedPagesAsync().GetAwaiter().GetResult();

                AssertPdfPageMarkers(output, new[] { 1, 3, 5 }, "selected thumbnail extraction outputs exactly checked pages");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestPageRangeSplitStillWorksSeparately()
        {
            string input = CreatePdfWithMarkedPages(5);
            string output = Path.Combine(Path.GetTempPath(), "range-pages-" + Guid.NewGuid().ToString("N") + ".pdf");
            try
            {
                var vm = CreateSplitViewModel(input, output);
                AddSelectionThumbs(vm, 5, new[] { 1, 5 });
                vm.PageRange = "2-4";

                vm.SplitRangeAsync().GetAwaiter().GetResult();

                AssertPdfPageMarkers(output, new[] { 2, 3, 4 }, "manual page range split remains independent of checked thumbnails");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestReaderUsesLocalPdfWebViewUri()
        {
            string input = CreatePdfWithMarkedPages(3);
            try
            {
                string uri = LocalPdfReaderNavigation.BuildLocalPdfUri(input, 2);
                Assert(uri.StartsWith("file:///", StringComparison.OrdinalIgnoreCase), "reader WebView URI uses local file scheme");
                Assert(uri.EndsWith("#page=2", StringComparison.Ordinal), "reader WebView URI includes requested page");
                Assert(!uri.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !uri.StartsWith("https://", StringComparison.OrdinalIgnoreCase), "reader WebView URI does not use an online viewer");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestReaderThumbnailPageThreeSyncsStateAndUri()
        {
            string input = CreatePdfWithMarkedPages(5);
            try
            {
                var vm = CreateReaderViewModel(input, 5);
                string eventUri = null;
                int eventPage = 0;
                vm.ReaderPageNavigationRequested += (page, uri) =>
                {
                    eventPage = page;
                    eventUri = uri;
                };

                vm.SelectPageCommand.Execute(3);

                AssertEqual(3, vm.SelectedReaderPageNumber, "thumbnail page 3 updates selected reader page");
                AssertEqual(3, vm.CurrentPage, "CurrentPage alias stays in sync with selected reader page");
                Assert(vm.PageInfo.StartsWith("Page 3 /", StringComparison.Ordinal), "page label shows page 3");
                Assert(vm.LastReaderNavigationUri.EndsWith("#page=3", StringComparison.Ordinal), "reader URI targets page 3");
                AssertEqual(3, eventPage, "reader navigation event requests page 3");
                Assert(eventUri != null && eventUri.EndsWith("#page=3", StringComparison.Ordinal), "reader navigation event URI targets page 3");
                Assert(vm.PageThumbs.First(x => x.PageNumber == 3).IsCurrentPage, "thumbnail page 3 is highlighted");
                Assert(!vm.PageThumbs.First(x => x.PageNumber == 2).IsCurrentPage, "thumbnail page 2 is not highlighted");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestReaderPrevNextKeepsStateThumbnailAndUriInSync()
        {
            string input = CreatePdfWithMarkedPages(5);
            try
            {
                var vm = CreateReaderViewModel(input, 5);
                vm.NavigateReaderToPage(2);

                vm.NextPageCommand.Execute(null);

                AssertReaderPageSync(vm, 3, "Next");

                vm.PrevPageCommand.Execute(null);

                AssertReaderPageSync(vm, 2, "Prev");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestReaderNavigationUsesOneBasedPageNumbers()
        {
            string input = CreatePdfWithMarkedPages(2);
            try
            {
                var vm = CreateReaderViewModel(input, 2);

                vm.NavigateReaderToPage(1);
                AssertReaderPageSync(vm, 1, "first page");

                vm.NextPageCommand.Execute(null);
                AssertReaderPageSync(vm, 2, "second page");

                vm.NavigateReaderToPage(0);
                AssertReaderPageSync(vm, 2, "invalid zero page is ignored");

                vm.NavigateReaderToPage(3);
                AssertReaderPageSync(vm, 2, "out-of-range page is ignored");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static string SaveAndReadDocxText(string text, bool rtl)
        {
            string path = CreateTempDocxPath();
            try
            {
                var export = new ExportService();
                export.SaveAsWordAsync(text, path, rtl, true, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();
                using (var doc = WordprocessingDocument.Open(path, false))
                    return doc.MainDocumentPart.Document.Body.InnerText;
            }
            finally
            {
                TryDelete(path);
            }
        }

        private static string CreateTempDocxPath()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "rtl-docx-test-" + Guid.NewGuid().ToString("N") + ".docx");
        }

        private static string ReadDocxText(string path)
        {
            using (var doc = WordprocessingDocument.Open(path, false))
                return doc.MainDocumentPart.Document.Body.InnerText;
        }

        private static Tuple<int, int, int, int> SaveDirectSelectableTextFallbackDocx(string text, string path, bool documentRtl, bool preservePageBreaks)
        {
            var method = typeof(MainViewModel).GetMethod(
                "SaveDirectSelectableTextWordAsync",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
            Assert(method != null, "direct selectable text fallback writer exists");
            object taskObject = method.Invoke(null, new object[] { text, path, documentRtl, preservePageBreaks, CancellationToken.None });
            var task = taskObject as System.Threading.Tasks.Task;
            Assert(task != null, "direct selectable text fallback writer returns a task");
            task.GetAwaiter().GetResult();
            var resultProperty = taskObject.GetType().GetProperty("Result");
            var result = resultProperty == null ? null : resultProperty.GetValue(taskObject) as Tuple<int, int, int, int>;
            Assert(result != null, "direct selectable text fallback writer returns cleanup and direction counts");
            return result;
        }

        private static void AssertDocxValidNotEmpty(string path, string message)
        {
            new DocxValidationService().Validate(path);
            string text = ReadDocxText(path);
            Assert(!string.IsNullOrWhiteSpace(text), message);
        }

        private static NativePdfLayoutResult BuildManualNativeLayout(string text, bool rtl)
        {
            return BuildManualNativeLayout(text, text, rtl, 0, 0);
        }

        private static NativePdfLayoutResult BuildManualNativeLayout(
            string text,
            string rawText,
            bool rtl,
            int inspectedTokens,
            int repairedTokens)
        {
            return new NativePdfLayoutResult
            {
                SourceFilePath = "manual-test.pdf",
                RawPlainText = rawText,
                PlainText = text,
                RtlTokensInspected = inspectedTokens,
                RtlTokensRepaired = repairedTokens,
                Pages = new List<PageModel>
                {
                    new PageModel
                    {
                        PageNumber = 1,
                        Width = 612,
                        Height = 792,
                        Blocks = new List<TextBlockModel>
                        {
                            new TextBlockModel
                            {
                                BlockNumber = 1,
                                X = 72,
                                Y = 680,
                                Width = 468,
                                Height = 24,
                                IsRightToLeft = rtl,
                                RtlLanguage = rtl ? RtlLanguage.PersianDari : RtlLanguage.English,
                                Lines = new List<TextLineModel>
                                {
                                    new TextLineModel
                                    {
                                        LineNumber = 1,
                                        X = 72,
                                        Y = 680,
                                        Width = 468,
                                        Height = 24,
                                        IsRightToLeft = rtl,
                                        Runs = new List<TextRunModel>
                                        {
                                            new TextRunModel
                                            {
                                                RawText = rawText,
                                                Text = text,
                                                X = 72,
                                                Y = 680,
                                                Width = 468,
                                                Height = 24,
                                                FontName = "Arial",
                                                FontSize = 12,
                                                IsRightToLeft = rtl
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            };
        }

        private static string CreatePdfWithText(string text)
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "searchable-test-" + Guid.NewGuid().ToString("N") + ".pdf");
            var document = new PdfDocument();
            var page = document.AddPage();
            using (var gfx = XGraphics.FromPdfPage(page))
            {
                var font = new XFont("Arial", 12);
                gfx.DrawString(text, font, XBrushes.Black, new XRect(20, 20, page.Width - 40, page.Height - 40), XStringFormats.TopLeft);
            }
            document.Save(path);
            document.Close();
            return path;
        }

        private static string CreatePdfWithTextAndImage(string text)
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "mixed-test-" + Guid.NewGuid().ToString("N") + ".pdf");
            string imagePath = Path.Combine(dir, "mixed-image-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                using (var bitmap = new System.Drawing.Bitmap(32, 32))
                {
                    using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                    {
                        graphics.Clear(System.Drawing.Color.LightGray);
                        graphics.FillRectangle(System.Drawing.Brushes.SteelBlue, 8, 8, 16, 16);
                    }
                    bitmap.Save(imagePath, System.Drawing.Imaging.ImageFormat.Png);
                }

                var document = new PdfDocument();
                var page = document.AddPage();
                using (var gfx = XGraphics.FromPdfPage(page))
                {
                    var font = new XFont("Arial", 12);
                    gfx.DrawString(text, font, XBrushes.Black, new XRect(20, 20, page.Width - 40, 60), XStringFormats.TopLeft);
                    using (var image = XImage.FromFile(imagePath))
                        gfx.DrawImage(image, 20, 100, 80, 80);
                }
                document.Save(path);
                document.Close();
                return path;
            }
            finally
            {
                TryDelete(imagePath);
            }
        }

        private static string CreatePdfWithMarkedPages(int pageCount)
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "marked-pages-" + Guid.NewGuid().ToString("N") + ".pdf");
            var document = new PdfDocument();
            for (int i = 1; i <= pageCount; i++)
            {
                var page = document.AddPage();
                page.Width = 500 + i;
                page.Height = 700 + i;
                using (var gfx = XGraphics.FromPdfPage(page))
                {
                    var font = new XFont("Arial", 12);
                    gfx.DrawString("PAGE-" + i, font, XBrushes.Black, new XRect(20, 20, page.Width - 40, page.Height - 40), XStringFormats.TopLeft);
                }
            }
            document.Save(path);
            document.Close();
            return path;
        }

        private static MainViewModel CreateSplitViewModel(string inputPath, string outputPath)
        {
            var vm = new MainViewModel
            {
                SelectedFilePath = inputPath,
                OutputFolder = Path.GetDirectoryName(outputPath),
                TotalPages = 5,
                SuppressCompletionPrompt = true,
                SavePathProvider = (filter, defaultName) => outputPath
            };
            return vm;
        }

        private static MainViewModel CreateReaderViewModel(string inputPath, int totalPages)
        {
            var vm = new MainViewModel
            {
                SelectedFilePath = inputPath,
                TotalPages = totalPages
            };
            AddReaderThumbs(vm, totalPages);
            return vm;
        }

        private static MainViewModel CreateNativeRtlSaveViewModel(string inputPath, string outputPath, string nativeText)
        {
            return CreateNativeRtlSaveViewModel(inputPath, outputPath, nativeText, nativeText, 0, 0);
        }

        private static MainViewModel CreateNativeRtlSaveViewModel(
            string inputPath,
            string outputPath,
            string nativeText,
            string rawNativeText,
            int inspectedTokens,
            int repairedTokens)
        {
            var vm = new MainViewModel
            {
                SelectedFilePath = inputPath,
                OutputFolder = Path.GetDirectoryName(outputPath),
                SourceHasSelectableTextHint = true,
                SavePathProvider = (filter, defaultName) => outputPath,
                SuppressCompletionPrompt = true,
                SuppressErrorDialogs = true,
                NativeLayoutService = new FixedNativePdfLayoutExtractionService(
                    BuildManualNativeLayout(nativeText, rawNativeText, true, inspectedTokens, repairedTokens))
            };
            vm.SelectedDocumentLanguage = OcrLanguageMapper.PersianDari;
            return vm;
        }

        private static void AddReaderThumbs(MainViewModel vm, int totalPages)
        {
            vm.PageThumbs.Clear();
            for (int i = 1; i <= totalPages; i++)
                vm.PageThumbs.Add(new PdfPageThumbnail { PageNumber = i });
        }

        private static void AddSelectionThumbs(MainViewModel vm, int totalPages, IEnumerable<int> selectedPages)
        {
            var selected = new HashSet<int>(selectedPages ?? Enumerable.Empty<int>());
            vm.PageThumbs.Clear();
            for (int i = 1; i <= totalPages; i++)
                vm.PageThumbs.Add(new PdfPageThumbnail { PageNumber = i, IsSelected = selected.Contains(i) });
        }

        private static void AssertReaderPageSync(MainViewModel vm, int expectedPage, string message)
        {
            AssertEqual(expectedPage, vm.SelectedReaderPageNumber, message + " selected reader page");
            AssertEqual(expectedPage, vm.CurrentPage, message + " CurrentPage alias");
            Assert(vm.PageInfo.StartsWith("Page " + expectedPage + " /", StringComparison.Ordinal), message + " page label");
            Assert(vm.LastReaderNavigationUri.EndsWith("#page=" + expectedPage, StringComparison.Ordinal), message + " WebView URI");
            Assert(vm.PageThumbs.First(x => x.PageNumber == expectedPage).IsCurrentPage, message + " active thumbnail");
            Assert(!vm.PageThumbs.Where(x => x.PageNumber != expectedPage).Any(x => x.IsCurrentPage), message + " only one active thumbnail");
        }

        private static void AssertPdfPageMarkers(string path, IEnumerable<int> expectedPages, string message)
        {
            var expected = expectedPages.ToList();
            using (var document = PdfReader.Open(path, PdfDocumentOpenMode.Import))
            {
                AssertEqual(expected.Count, document.PageCount, message + " page count");
                for (int i = 0; i < expected.Count; i++)
                {
                    int expectedPage = expected[i];
                    int width = (int)Math.Round(document.Pages[i].Width.Point);
                    int height = (int)Math.Round(document.Pages[i].Height.Point);
                    AssertEqual(500 + expectedPage, width, message + " width marker at output page " + (i + 1));
                    AssertEqual(700 + expectedPage, height, message + " height marker at output page " + (i + 1));
                }
            }
        }

        private sealed class FailingNativePdfLayoutExtractionService : NativePdfLayoutExtractionService
        {
            public override System.Threading.Tasks.Task<NativePdfLayoutResult> ExtractAsync(
                string pdfPath,
                ResolvedConversionPlan plan,
                IProgress<int> progress,
                CancellationToken ct)
            {
                throw new InvalidOperationException("Native layout test failure.");
            }
        }

        private sealed class FixedNativePdfLayoutExtractionService : NativePdfLayoutExtractionService
        {
            private readonly NativePdfLayoutResult _layout;

            public FixedNativePdfLayoutExtractionService(NativePdfLayoutResult layout)
            {
                _layout = layout;
            }

            public override System.Threading.Tasks.Task<NativePdfLayoutResult> ExtractAsync(
                string pdfPath,
                ResolvedConversionPlan plan,
                IProgress<int> progress,
                CancellationToken ct)
            {
                progress?.Report(100);
                return System.Threading.Tasks.Task.FromResult(_layout);
            }
        }

        private sealed class CountingDocxLayoutWriter : DocxLayoutWriter
        {
            public int SaveCount { get; private set; }

            public override System.Threading.Tasks.Task SaveAsync(
                NativePdfLayoutResult layout,
                string savePath,
                ResolvedConversionPlan plan,
                bool preservePageBreaks,
                IProgress<int> progress,
                CancellationToken ct)
            {
                SaveCount++;
                return base.SaveAsync(layout, savePath, plan, preservePageBreaks, progress, ct);
            }
        }

        private sealed class FailingDocxLayoutWriter : DocxLayoutWriter
        {
            public override System.Threading.Tasks.Task SaveAsync(
                NativePdfLayoutResult layout,
                string savePath,
                ResolvedConversionPlan plan,
                bool preservePageBreaks,
                IProgress<int> progress,
                CancellationToken ct)
            {
                throw new InvalidOperationException("Native writer test failure.");
            }
        }

        private static string CreateEmptyPdf()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "empty-test-" + Guid.NewGuid().ToString("N") + ".pdf");
            var document = new PdfDocument();
            document.AddPage();
            document.Save(path);
            document.Close();
            return path;
        }

        private static string FindRepoRoot()
        {
            string dir = AppDomain.CurrentDomain.BaseDirectory;
            while (!string.IsNullOrEmpty(dir))
            {
                if (File.Exists(Path.Combine(dir, "PdfToWordConverter.sln")))
                    return dir;
                dir = Directory.GetParent(dir) == null ? null : Directory.GetParent(dir).FullName;
            }
            throw new DirectoryNotFoundException("Could not locate repository root.");
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        private static Tuple<string, string, List<Tuple<string, string>>> TemporarilyMoveSettingsFiles()
        {
            string previousOverride = Environment.GetEnvironmentVariable("PDF_TO_WORD_SETTINGS_DIR");
            string temporaryDirectory = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests.Settings." + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temporaryDirectory);
            Environment.SetEnvironmentVariable("PDF_TO_WORD_SETTINGS_DIR", temporaryDirectory);

            var moved = new List<Tuple<string, string>>();
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.txt");
            if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            {
                string backup = path + ".testbak." + Guid.NewGuid().ToString("N");
                File.Move(path, backup);
                moved.Add(Tuple.Create(path, backup));
            }
            return Tuple.Create(previousOverride, temporaryDirectory, moved);
        }

        private static void RestoreSettingsFiles(Tuple<string, string, List<Tuple<string, string>>> state)
        {
            if (state == null) return;
            foreach (var item in state.Item3.AsEnumerable().Reverse())
            {
                if (File.Exists(item.Item1))
                    File.Delete(item.Item1);
                if (File.Exists(item.Item2))
                    File.Move(item.Item2, item.Item1);
            }
            Environment.SetEnvironmentVariable("PDF_TO_WORD_SETTINGS_DIR", state.Item1);
            if (!string.IsNullOrWhiteSpace(state.Item2) && Directory.Exists(state.Item2))
                Directory.Delete(state.Item2, true);
        }

        private static void AssertEqual<T>(T expected, T actual, string message)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
                throw new InvalidOperationException(message + ". Expected '" + expected + "', got '" + actual + "'.");
        }

        private static void AssertSequence<T>(IEnumerable<T> expected, IEnumerable<T> actual, string message)
        {
            var expectedList = expected.ToList();
            var actualList = actual.ToList();
            if (!expectedList.SequenceEqual(actualList))
                throw new InvalidOperationException(message + ". Expected '" + string.Join(",", expectedList) + "', got '" + string.Join(",", actualList) + "'.");
        }

        private static TException AssertThrows<TException>(Action action, string message)
            where TException : Exception
        {
            try
            {
                action();
            }
            catch (TException ex)
            {
                return ex;
            }
            throw new InvalidOperationException(message + ".");
        }

        private static void TryDelete(string path)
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
    }
}
