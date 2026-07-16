using DocumentFormat.OpenXml;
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
        private static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && string.Equals(args[0], "ocr-compare", StringComparison.OrdinalIgnoreCase))
                return RunOcrCompareDiagnostic(args);
            if (args != null && args.Length > 0 && string.Equals(args[0], "paddle-repair", StringComparison.OrdinalIgnoreCase))
                return RunPaddleRepairDiagnostic(args);

            var tests = new Action[]
            {
                TestOcrLanguageMapping,
                TestEnglishOcrKeepsAsciiDigits,
                TestOcrBoundingBoxWordLayoutUsesLineCoordinates,
                TestOcrLinePreservingWordKeepsEnglishLinesAndAsciiDigits,
                TestOcrLinePreservingWordKeepsDariRtlLines,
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
                TestOcrAutoDetectProbePersianUsesFasEng,
                TestOcrAutoDetectProbeEnglishUsesEng,
                TestPersianOcrUsesFasPrimaryWithoutFullPageEnglish,
                TestPersianOcrSelectsTesseractPrimary,
                TestRepairedPaddleOcrBuildsLayoutFromWordBoxes,
                TestPersianOcrRejectsLowConfidenceLatinGarbage,
                TestPersianOcrKeepsHighConfidenceEnglishAndNumbers,
                TestOcrLowConfidenceLayoutFallsBackToLineParagraphs,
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
                TestNativeRtlRepairBuildsGlyphTextByDescendingX,
                TestNativeRtlRepairPreservesEnglishNumbersAndTechnicalTerms,
                TestNativeRtlRepairRestoresPersianProductiveSuffixZwnj,
                TestNativeRtlRepairDoesNotReverseWholeLine,
                TestNativeRtlRepairHasNoProductionSampleHardcoding,
                TestNativeWriterSavesReadableUnsafeRtlLayout,
                TestNativeWriterRejectsEmptyNoTextLayout,
                TestNativeWriterSectionBreaksDoNotCreateTrailingBlankPage,
                TestNativeGoodRtlTextDoesNotTripReversedWarning,
                TestDirectFallbackAllowsSingleSuspiciousRtlLine,
                TestNativeUnsafeRtlPreservesCoordinatesWhenCleanRepairExists,
                TestNativeUnsafeRtlKeepsNativeLayoutWhenPlainTextUnsafe,
                TestUnsafeNativeRtlRoutesSaveWordToDocxLayoutWriter,
                TestDirectSelectableTextFallbackFormatsSimpleRtlParagraphs,
                TestDirectSelectableTextFallbackDefaultDoesNotWriteTextTables,
                TestDirectSelectableTextFallbackWritesStackedWordTable,
                TestExperimentalRawReversedRtlCellIsRepairedBeforeWriting,
                TestExperimentalUnsafeRtlCellSkipsTableWithoutTextLoss,
                TestExperimentalSafeRtlTableStillWrites,
                TestExperimentalTableDetectionAcceptsManySparseCandidates,
                TestExperimentalAcceptedTableWritesWithoutFallbackAnchor,
                TestExperimentalTableDetectionRejectsIndentedProse,
                TestDirectSelectableTextFallbackKeepsEnglishParagraphsLtr,
                TestDirectSelectableTextFallbackCleansRepeatedBoundaryLines,
                TestUnsafeNativeRtlDoesNotExtractDirectTextWhenWriterRejects,
                TestNativeWriterFailureDoesNotUseOldHiddenFallbackEvenWhenAllowed,
                TestStrictRtlValidationDoesNotFailRepairableNativeText,
                TestConvertUiHidesDigitsAndDpiWhenNative,
                TestNativePdfLayoutCreatesPageModel,
                TestNativeGraphicsExtractionCapturesImagesAndVectorPaths,
                TestNativeRuledTableDetectionAssignsCellsAndKeepsFallback,
                TestNativeRuledTableDocxWritesFixedTablesInPageOrder,
                TestNativePdfLayoutUsesLetterPointSizeForRuns,
                TestNativeLayoutDocxPreservesRtlAndEnglishTerms,
                TestNativeAdaptiveFlowWritesParagraphsWithMarginsAndLists,
                TestNativeFlowListsPreserveTextRunSpaces,
                TestNativeAbsoluteWriterUsesOneBoxPerLine,
                TestNativeAbsoluteWriterAddsWordSpacesAndScalesLongLines,
                TestNativeAbsoluteWriterStripsSubsetFontAndAvoids16PtClipping,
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

        private static int RunOcrCompareDiagnostic(string[] args)
        {
            if (args == null || args.Length < 2)
            {
                Console.Error.WriteLine("Usage: PdfToWordConverter.Tests.exe ocr-compare <pdfPath> [tessdataPath] [outputDirectory]");
                return 2;
            }

            try
            {
                string tessdataPath = args.Length >= 3
                    ? args[2]
                    : @"C:\Program Files\Tesseract-OCR\tessdata";
                string outputDirectory = args.Length >= 4
                    ? args[3]
                    : Path.Combine("artifacts", "ocr_compare");

                var result = new OcrService(tessdataPath)
                    .RunOnePageOcrComparisonDiagnosticAsync(new PdfService(), args[1], outputDirectory, 300, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                if (!string.IsNullOrWhiteSpace(result.PaddleFailureReason))
                    Console.WriteLine(result.PaddleFailureReason);
                else
                    Console.WriteLine("OCR comparison written to: " + result.OutputDirectory);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                return 1;
            }
        }

        private static int RunPaddleRepairDiagnostic(string[] args)
        {
            if (args == null || args.Length < 2)
            {
                Console.Error.WriteLine("Usage: PdfToWordConverter.Tests.exe paddle-repair <pdfPath> [outputDirectory]");
                return 2;
            }

            try
            {
                string outputDirectory = args.Length >= 3
                    ? args[2]
                    : Path.Combine("artifacts", "ocr_compare");

                var result = new OcrService()
                    .RunOnePagePaddleRepairDiagnosticAsync(args[1], outputDirectory, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                if (!string.IsNullOrWhiteSpace(result.FailureReason))
                    Console.WriteLine(result.FailureReason);
                Console.WriteLine(result.OutputPath);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                return 1;
            }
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

        private static void TestEnglishOcrKeepsAsciiDigits()
        {
            var movedSettings = TemporarilyMoveSettingsFiles();
            try
            {
                var vm = new MainViewModel();
                vm.SelectedDocumentLanguage = OcrLanguageMapper.AutoDetect;
                vm.SelectedDigitMode = "Convert to Persian digits";

                string english = BuildOcrTextForTest(vm, new[]
                {
                    new OcrPageResult
                    {
                        PageNumber = 1,
                        Text = "BH25 8ER 18th 123456",
                        LanguageUsed = "eng"
                    }
                });
                Assert(english.Contains("BH25 8ER 18th 123456"), "English OCR keeps ASCII digits when digit mode is Persian");
                Assert(!english.Contains("\u06F2\u06F5"), "English OCR does not convert 25 to Persian digits");
                Assert(!english.Contains("\u06F1\u06F8th"), "English OCR does not convert 18th to Persian digits");

                string dari = BuildOcrTextForTest(vm, new[]
                {
                    new OcrPageResult
                    {
                        PageNumber = 1,
                        Text = "123456",
                        LanguageUsed = "fas+eng"
                    }
                });
                Assert(dari.Contains("\u06F1\u06F2\u06F3\u06F4\u06F5\u06F6"), "Dari/Persian OCR still follows selected Persian digit mode");
            }
            finally
            {
                RestoreSettingsFiles(movedSettings);
            }
        }

        private static void TestOcrBoundingBoxWordLayoutUsesLineCoordinates()
        {
            string output = CreateTempDocxPath();
            try
            {
                var export = new ExportService();
                var pages = new List<OcrPageResult>
                {
                    new OcrPageResult
                    {
                        PageNumber = 1,
                        Text = "Header \u06F1\u06F2\u06F3\nAddress BH\u06F2\u06F5 \u06F8ER\nSignature",
                        LanguageUsed = "eng",
                        Layout = new OcrPageLayout
                        {
                            PageNumber = 1,
                            PageWidth = 1000,
                            PageHeight = 1400,
                            Lines = new List<OcrLayoutLine>
                            {
                                new OcrLayoutLine { Text = "Header \u06F1\u06F2\u06F3", X = 80, Y = 100, Width = 240, Height = 32, Confidence = 93 },
                                new OcrLayoutLine { Text = "Address BH\u06F2\u06F5 \u06F8ER", X = 160, Y = 260, Width = 360, Height = 32, Confidence = 91 },
                                new OcrLayoutLine { Text = "Signature", X = 620, Y = 1340, Width = 180, Height = 42, Confidence = 88 }
                            }
                        }
                    }
                };
                string processedText = string.Join(Environment.NewLine, new[]
                {
                    "--- Page 1 ---",
                    "Header 123",
                    "Address BH25 8ER",
                    "Signature",
                    ""
                });

                var result = export.SaveOcrLinePreservingWordAsync("", pages, processedText, output, false, true, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertEqual(1, result.PagesWritten, "bounding-box OCR writes one page");
                AssertEqual(3, result.LinesWritten, "bounding-box OCR writes one paragraph per layout line");
                AssertEqual(3, result.LayoutLines, "bounding-box OCR reports layout line count");
                AssertEqual(1, result.OriginalPages, "bounding-box OCR records original page count");
                AssertEqual(1, result.WordPagesExpected, "one source OCR page expects one Word page");
                AssertEqual(0, result.OverflowLines, "bottom OCR line is fitted inside the Word page");
                AssertEqual(0, result.ExtraPagesCreated, "one source OCR page does not estimate an extra Word page");
                Assert(result.BoundingBoxesAvailable, "bounding-box OCR reports boxes available");
                Assert(result.BoundingBoxesUsed, "bounding-box OCR uses available boxes");
                AssertEqual("BoundingBoxLines", result.LayoutMode, "bounding-box OCR reports layout mode");
                AssertDocxValidNotEmpty(output, "bounding-box OCR DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var paragraphs = body.Elements<Paragraph>().Where(p => !string.IsNullOrEmpty(p.InnerText)).ToList();
                    AssertEqual(3, paragraphs.Count, "bounding-box OCR does not collapse lines into one paragraph");
                    AssertEqual("Header 123", paragraphs[0].InnerText, "bounding-box OCR uses processed ASCII digit text for first line");
                    AssertEqual("Address BH25 8ER", paragraphs[1].InnerText, "bounding-box OCR uses processed ASCII digit text for address line");
                    Assert(!body.InnerText.Contains("\u06F2\u06F5"), "bounding-box OCR output keeps English digits ASCII");

                    var firstIndent = paragraphs[0].ParagraphProperties.GetFirstChild<Indentation>();
                    var secondIndent = paragraphs[1].ParagraphProperties.GetFirstChild<Indentation>();
                    Assert(secondIndent != null && secondIndent.Left != null, "bounding-box OCR uses X coordinate for indentation");
                    int firstLeft = firstIndent == null || firstIndent.Left == null ? 0 : int.Parse(firstIndent.Left.Value, System.Globalization.CultureInfo.InvariantCulture);
                    int secondLeft = int.Parse(secondIndent.Left.Value, System.Globalization.CultureInfo.InvariantCulture);
                    Assert(secondLeft > firstLeft, "bounding-box OCR preserves relative horizontal placement");

                    var secondSpacing = paragraphs[1].ParagraphProperties.GetFirstChild<SpacingBetweenLines>();
                    var thirdSpacing = paragraphs[2].ParagraphProperties.GetFirstChild<SpacingBetweenLines>();
                    int secondBefore = int.Parse(secondSpacing.Before.Value, System.Globalization.CultureInfo.InvariantCulture);
                    int thirdBefore = int.Parse(thirdSpacing.Before.Value, System.Globalization.CultureInfo.InvariantCulture);
                    Assert(thirdBefore > secondBefore, "bounding-box OCR uses Y coordinate for larger vertical gaps");

                    Assert(!body.Descendants<Break>().Any(b => b.Type != null && b.Type.Value == BreakValues.Page), "one-page OCR layout adds no manual page break");
                    var section = body.Elements<SectionProperties>().Single();
                    var margin = section.GetFirstChild<PageMargin>();
                    Assert(margin != null, "one-page OCR layout has section margins");
                    AssertEqual(360, margin.Top.Value, "OCR layout uses small top margin");
                    AssertEqual(360, margin.Bottom.Value, "OCR layout uses small bottom margin");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestOcrLinePreservingWordKeepsEnglishLinesAndAsciiDigits()
        {
            string output = CreateTempDocxPath();
            try
            {
                var export = new ExportService();
                var pages = new List<OcrPageResult>
                {
                    new OcrPageResult
                    {
                        PageNumber = 1,
                        Text = "BH\u06F2\u06F5 \u06F8ER",
                        LanguageUsed = "eng"
                    },
                    new OcrPageResult
                    {
                        PageNumber = 2,
                        Text = "\u06F1\u06F2\u06F3\u06F4\u06F5\u06F6",
                        LanguageUsed = "eng"
                    }
                };
                string processedText = string.Join(Environment.NewLine, new[]
                {
                    "--- Page 1 ---",
                    "Header 123",
                    "",
                    "Address BH25 8ER",
                    "18th July 2026",
                    "Signature",
                    "",
                    "--- Page 2 ---",
                    "Account 123456",
                    "Second page line",
                    ""
                });

                var result = export.SaveOcrLinePreservingWordAsync("", pages, processedText, output, false, true, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertEqual(2, result.PagesWritten, "line-preserving OCR writes both pages");
                Assert(result.LinesWritten >= 7, "line-preserving OCR counts page lines including blanks");
                Assert(!result.BoundingBoxesAvailable, "line-preserving test pages expose no bounding boxes");
                Assert(!result.BoundingBoxesUsed, "line-preserving OCR falls back when no boxes exist");
                AssertEqual("LinePreservingFallback", result.LayoutMode, "line-preserving OCR reports fallback layout mode");
                AssertDocxValidNotEmpty(output, "line-preserving English OCR DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var paragraphTexts = body.Elements<Paragraph>().Select(p => p.InnerText).ToList();
                    var contentLines = paragraphTexts.Where(t => !string.IsNullOrEmpty(t)).ToList();

                    Assert(contentLines.Contains("Header 123"), "English OCR header remains a separate line");
                    Assert(contentLines.Contains("Address BH25 8ER"), "English OCR address remains a separate line");
                    Assert(contentLines.Contains("18th July 2026"), "English OCR date remains a separate line");
                    Assert(contentLines.Contains("Signature"), "English OCR signature remains a separate line");
                    Assert(contentLines.Contains("Account 123456"), "English OCR second page remains a separate line");
                    Assert(paragraphTexts.Any(string.IsNullOrEmpty), "English OCR blank line is preserved as its own paragraph");
                    Assert(!body.InnerText.Contains("\u06F2\u06F5"), "English OCR Word output keeps ASCII digits from processed OCR text");
                    Assert(body.Descendants<SectionProperties>().Count() >= 2, "line-preserving OCR creates a section per OCR page");
                    Assert(body.Elements<Paragraph>().Count(p => !string.IsNullOrEmpty(p.InnerText)) >= 6, "OCR output does not collapse into one paragraph");

                    var englishParagraph = body.Elements<Paragraph>().First(p => p.InnerText.Contains("Address BH25 8ER"));
                    Assert(!englishParagraph.Descendants<BiDi>().Any(), "English OCR line remains LTR");
                    Assert(!englishParagraph.Descendants<RightToLeftText>().Any(), "English OCR line has no RTL run setting");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestOcrLinePreservingWordKeepsDariRtlLines()
        {
            string output = CreateTempDocxPath();
            string lineOne = "\u0633\u0644\u0627\u0645 \u06F1\u06F2\u06F3";
            string lineTwo = "\u0627\u0645\u0636\u0627";
            try
            {
                var export = new ExportService();
                var pages = new List<OcrPageResult>
                {
                    new OcrPageResult
                    {
                        PageNumber = 1,
                        Text = lineOne + "\n\n" + lineTwo,
                        LanguageUsed = "fas+eng",
                        IsRtl = true
                    }
                };

                var result = export.SaveOcrLinePreservingWordAsync("", pages, "", output, true, true, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertEqual(1, result.PagesWritten, "line-preserving Dari OCR writes one page");
                AssertEqual(3, result.LinesWritten, "line-preserving Dari OCR keeps the blank line");
                AssertDocxValidNotEmpty(output, "line-preserving Dari OCR DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var paragraphTexts = body.Elements<Paragraph>().Select(p => p.InnerText).ToList();
                    Assert(paragraphTexts.Contains(lineOne), "Dari OCR first line remains separate");
                    Assert(paragraphTexts.Contains(lineTwo), "Dari OCR second line remains separate");
                    Assert(paragraphTexts.Any(string.IsNullOrEmpty), "Dari OCR blank line is preserved");

                    var rtlParagraph = body.Elements<Paragraph>().First(p => p.InnerText.Contains(lineOne));
                    Assert(rtlParagraph.ParagraphProperties != null && rtlParagraph.ParagraphProperties.GetFirstChild<BiDi>() != null, "Dari OCR line has RTL paragraph direction");
                    Assert(rtlParagraph.Descendants<RightToLeftText>().Any(), "Dari OCR line has RTL run settings");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestSettingsNormalization()
        {
            AssertEqual(OcrLanguageMapper.AutoDetect, new AppSettings().DefaultDocumentLanguage, "AppSettings default document language is Auto Detect");
            AssertEqual(false, new AppSettings().EnableExperimentalTableReconstruction, "experimental table reconstruction defaults to false");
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
            Assert(lines.Any(x => x == "EnableExperimentalTableReconstruction=False"), "experimental table reconstruction setting persists false by default");
        }

        private static void TestMainViewModelDefaultsToAutoDetect()
        {
            var movedSettings = TemporarilyMoveSettingsFiles();
            try
            {
                var vm = new MainViewModel();
                AssertEqual(OcrLanguageMapper.AutoDetect, vm.SelectedDocumentLanguage, "new MainViewModel defaults to Auto Detect when no setting exists");
                AssertEqual(false, vm.EnableExperimentalTableReconstruction, "new MainViewModel defaults experimental table reconstruction to false");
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
            AssertSequence(new[] { 1, 2, 3, 4, 5 }, PdfToolkitService.ParsePageSelection("1-5", 5), "ASCII page range parses");
            AssertSequence(new[] { 1, 2, 3, 4, 5 }, PdfToolkitService.ParsePageSelection("\u06F1-\u06F5", 5), "Persian digit page range parses");
            AssertSequence(new[] { 1, 2, 3, 4, 5 }, PdfToolkitService.ParsePageSelection("1-\u06F5", 5), "mixed ASCII/Persian digit page range parses");
            AssertSequence(new[] { 1, 2, 3, 4, 5 }, PdfToolkitService.ParsePageSelection("\u0661-\u0665", 5), "Arabic-Indic digit page range parses");
            AssertSequence(new[] { 1, 2, 3, 5, 6, 7, 8 }, PdfToolkitService.ParsePageSelection("1,3,5-8", 8), "comma-separated ranges parse");
            AssertSequence(new[] { 2, 3, 4 }, PdfToolkitService.ParsePageSelection("2\u20134", 5), "en dash page range parses");
            AssertEqual("1-5,7-8", PdfToolkitService.NormalizePageSelectionInput("\u06F1\u2013\u06F5,\u0667\u2014\u0668"), "page selection normalization converts digits and dash variants");
            AssertSequence(new[] { 1, 2, 3, 5 }, PdfToolkitService.ParsePageSelection("3,1-2,5,2", 5), "page selection is unique and ordered");
            AssertSequence(new[] { 1, 2, 3 }, PdfToolkitService.ParsePageSelection("all", 3), "all selects every page");
            AssertThrows<ArgumentException>(() => PdfToolkitService.ParsePageSelection("x-y", 3), "invalid range throws");
            var ex = AssertThrows<ArgumentOutOfRangeException>(() => PdfToolkitService.ParsePageSelection("4", 3), "out-of-range page throws");
            Assert(ex.Message.Contains("Page 4 is invalid") && ex.Message.Contains("Max page is 3"), "out-of-range page error explains valid bounds");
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

        private static void TestOcrAutoDetectProbePersianUsesFasEng()
        {
            var probe = OcrService.DetectLanguageFromScriptRatios(new[]
            {
                "\u0633\u0644\u0627\u0645 \u0645\u062D\u062A\u0631\u0645 \u0627\u06CC\u0646 \u0633\u0646\u062F \u062F\u0631\u06CC \u0627\u0633\u062A \u06F1\u06F2\u06F3"
            }, "eng");

            AssertEqual("fas+eng", probe.Language, "Auto Detect OCR probe chooses fas+eng for Persian/Dari scanned text");
            Assert(probe.ArabicChars > probe.LatinChars, "Persian/Dari probe counts Arabic-script letters above Latin");
            Assert(!probe.IsAmbiguous, "Persian/Dari probe is not ambiguous");
        }

        private static void TestOcrAutoDetectProbeEnglishUsesEng()
        {
            var probe = OcrService.DetectLanguageFromScriptRatios(new[]
            {
                "Dear Sir this English scanned letter has account 123456 and postcode BH25 8ER"
            }, "fas+eng");

            AssertEqual("eng", probe.Language, "Auto Detect OCR probe chooses eng for English scanned text");
            Assert(probe.LatinChars > probe.ArabicChars, "English probe counts Latin letters above Arabic-script letters");
            Assert(!probe.IsAmbiguous, "English probe is not ambiguous");
        }

        private static void TestPersianOcrUsesFasPrimaryWithoutFullPageEnglish()
        {
            AssertEqual("fas", OcrService.ResolvePrimaryOcrLanguageForTest("fas+eng"), "Persian/Dari OCR uses fas as the full-page primary language");
            AssertEqual("fas", OcrService.ResolvePrimaryOcrLanguageForTest("fas+pus+eng"), "Persian/Dari/Pashto/English OCR still starts with fas primary");
            AssertEqual("eng", OcrService.ResolvePrimaryOcrLanguageForTest("eng"), "English OCR keeps eng as primary");
            Assert(!OcrService.ShouldUseEnglishPageFallbackForTest("fas+eng", "\u0633\u0644\u0627\u0645 \u0645\u062A\u0646 \u062F\u0631\u06CC \u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634", 82),
                "Arabic-script dominant OCR does not run full-page English fallback");
            Assert(OcrService.ShouldUseEnglishPageFallbackForTest("fas+eng", "Invoice account BH25 8ER", 42),
                "Non-Arabic OCR text may use full-page English fallback");
        }

        private static void TestPersianOcrSelectsTesseractPrimary()
        {
            AssertEqual("Tesseract", OcrService.SelectOcrEngineForLanguageForTest("fas+eng"), "Persian/Dari scanned OCR selects Tesseract primary");
            AssertEqual("fas", OcrService.ResolveProductionTesseractLanguageForTest("fas+eng"), "Persian/Dari production OCR uses fas only");
            AssertEqual("fas", OcrService.ResolveProductionTesseractLanguageForTest("fas+pus+eng"), "Arabic-script production OCR uses fas only");
            AssertEqual("Tesseract", OcrService.SelectOcrEngineForLanguageForTest("eng"), "English scanned OCR remains on Tesseract");
            AssertEqual("eng", OcrService.ResolveProductionTesseractLanguageForTest("eng"), "English production OCR uses eng");
        }

        private static void TestRepairedPaddleOcrBuildsLayoutFromWordBoxes()
        {
            var layout = new PaddleOcrLayoutResult
            {
                Pages = new List<PaddleLayoutPage>
                {
                    new PaddleLayoutPage
                    {
                        PageNumber = 1,
                        Width = 1000,
                        Height = 1400,
                        Blocks = new List<PaddleLayoutBlock>
                        {
                            new PaddleLayoutBlock { Text = "\u0646\u062A\u0645", X = 400, Y = 100, Width = 60, Height = 20, Confidence = 0.92 },
                            new PaddleLayoutBlock { Text = "\u0645\u0627\u0644\u0633", X = 300, Y = 100, Width = 60, Height = 20, Confidence = 0.90 },
                            new PaddleLayoutBlock { Text = "UNICEF", X = 200, Y = 102, Width = 70, Height = 20, Confidence = 0.95 },
                            new PaddleLayoutBlock { Text = "123", X = 120, Y = 101, Width = 40, Height = 20, Confidence = 0.80 }
                        }
                    }
                }
            };

            var result = OcrService.BuildPaddleOcrPageResultForTest(layout, 1, "fas+eng");

            AssertEqual("\u0645\u062A\u0646 \u0633\u0644\u0627\u0645 UNICEF 123", result.Text.Trim(), "Paddle OCR path repairs reversed Arabic tokens and preserves Latin/numbers");
            AssertEqual(1, result.Layout.Lines.Count, "Paddle OCR path groups word boxes into one layout line");
            AssertEqual(120d, result.Layout.Lines[0].X, "Paddle OCR path preserves left edge from word boxes");
            AssertEqual(340d, result.Layout.Lines[0].Width, "Paddle OCR path preserves union width from word boxes");
            Assert(result.Layout.Lines[0].IsRtl, "Paddle OCR repaired line remains RTL");
        }

        private static void TestPersianOcrRejectsLowConfidenceLatinGarbage()
        {
            int rejected;
            var kept = OcrService.FilterArabicDominantTokensForTest(new List<Tuple<string, float>>
            {
                Tuple.Create("\u0633\u0644\u0627\u0645", 92f),
                Tuple.Create("xqz", 18f),
                Tuple.Create("\u0645\u062A\u0646", 89f)
            }, out rejected);

            AssertEqual(1, rejected, "Arabic-dominant OCR rejects one low-confidence Latin token");
            Assert(!kept.Contains("xqz"), "low-confidence Latin garbage is removed from Arabic-dominant line");
            Assert(kept.Contains("\u0633\u0644\u0627\u0645"), "Arabic text remains after Latin garbage rejection");
        }

        private static void TestPersianOcrKeepsHighConfidenceEnglishAndNumbers()
        {
            int rejected;
            var kept = OcrService.FilterArabicDominantTokensForTest(new List<Tuple<string, float>>
            {
                Tuple.Create("\u0634\u0645\u0627\u0631\u0647", 90f),
                Tuple.Create("UNICEF", 86f),
                Tuple.Create("123456", 20f),
                Tuple.Create("BH25", 50f)
            }, out rejected);

            AssertEqual(0, rejected, "Arabic-dominant OCR keeps high-confidence English words and numeric tokens");
            Assert(kept.Contains("UNICEF"), "high-confidence English word is preserved");
            Assert(kept.Contains("123456"), "numbers are preserved even when confidence is low");
            Assert(kept.Contains("BH25"), "mixed English-number token is preserved");
        }

        private static void TestOcrLowConfidenceLayoutFallsBackToLineParagraphs()
        {
            double lowConfidence;
            bool useLowLayout = OcrService.ShouldUseOcrLayoutForTest(new List<OcrLayoutLine>
            {
                new OcrLayoutLine { Text = "\u0633\u0644\u0627\u0645", X = 10, Y = 10, Width = 80, Height = 12, Confidence = 22, IsRtl = true },
                new OcrLayoutLine { Text = "\u0645\u062A\u0646", X = 12, Y = 12, Width = 85, Height = 12, Confidence = 20, IsRtl = true }
            }, 600, 800, 25, true, out lowConfidence);

            Assert(!useLowLayout, "low-confidence overlapping Arabic OCR boxes fall back to line-preserving paragraphs");
            Assert(lowConfidence < 55, "low-confidence Arabic layout scores below RTL layout threshold");

            double highConfidence;
            bool useHighLayout = OcrService.ShouldUseOcrLayoutForTest(new List<OcrLayoutLine>
            {
                new OcrLayoutLine { Text = "\u0633\u0644\u0627\u0645", X = 80, Y = 100, Width = 220, Height = 24, Confidence = 91, IsRtl = true },
                new OcrLayoutLine { Text = "\u0645\u062A\u0646", X = 82, Y = 160, Width = 210, Height = 24, Confidence = 88, IsRtl = true }
            }, 600, 800, 90, true, out highConfidence);

            Assert(useHighLayout, "high-confidence non-overlapping Arabic OCR boxes remain available for layout");
            Assert(highConfidence >= 55, "high-confidence Arabic layout clears RTL layout threshold");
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
                vm.SelectedDocumentLanguage = OcrLanguageMapper.English;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(vm.LastConversionUsedNativeLayoutPath, "searchable PDF uses native layout path");
                Assert(!vm.LastConversionUsedOcr, "searchable PDF does not call OCR");
                Assert(!vm.LastConversionUsedNativePlainTextFallback, "English searchable PDF does not use native plain fallback");
                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "English searchable PDF does not use direct fallback");
                Assert(!vm.LastWordExportUsedLegacyFallback, "normal native path does not use legacy ExportService fallback");
                AssertEqual("NativePdfLayout", vm.LastConversionExportPath, "English searchable PDF records native layout source");
                Assert(!vm.IsRtl, "English searchable PDF remains LTR");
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
                vm.EnableExperimentalTableReconstruction = false;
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
                Assert(vm.LastConversionRoutingLog.Contains("DocumentLanguage=" + OcrLanguageMapper.PersianDariPashtoEnglish), "routing log records document language");
                Assert(vm.LastConversionRoutingLog.Contains("HasNativeText=True"), "routing log records native text inspection");
                Assert(vm.LastConversionRoutingLog.Contains("IsLikelyScanned=False"), "routing log records scanned inspection");
                Assert(vm.ConversionLog.Contains("DocumentLanguage=" + OcrLanguageMapper.PersianDariPashtoEnglish), "conversion log records document language");
                Assert(vm.ConversionLog.Contains("ExperimentalTableReconstruction=false"), "conversion log records experimental table reconstruction disabled by default");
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
                vm.SelectedDocumentLanguage = OcrLanguageMapper.English;
                vm.EnableExperimentalTableReconstruction = false;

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
                vm.SelectedDocumentLanguage = OcrLanguageMapper.English;
                vm.EnableExperimentalTableReconstruction = false;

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

        private static void TestNativeRtlRepairBuildsGlyphTextByDescendingX()
        {
            var repair = new NativeRtlTextRepairService();
            var line = new TextLineModel
            {
                IsRightToLeft = true,
                Runs = new List<TextRunModel>
                {
                    BuildGlyphBackedRtlRun("\u0647\u0646\u0648\u0645\u0646", "\u0646\u0645\u0648\u0646\u0647", 300),
                    BuildGlyphBackedRtlRun("\u0634\u0648\u0647", "\u0647\u0648\u0634", 220),
                    BuildGlyphBackedRtlRun("\u0631\u062F", "\u062F\u0631", 160),
                    BuildGlyphBackedRtlRun(":\u0627\u0647\u0646\u0627\u0628\u0632", "\u0632\u0628\u0627\u0646\u0647\u0627:", 100),
                    BuildGlyphBackedRtlRun("\u0641\u0627\u0631\u0633\u06CC\u060C/\u06CC\u0631\u062F", "\u062F\u0631\u06CC/\u0641\u0627\u0631\u0633\u06CC\u060C", 40),
                    BuildGlyphBackedLatinRun("FDP", "PDF", 360),
                    BuildGlyphBackedLatinRun("RCO", "OCR", 420),
                    BuildGlyphBackedLatinRun("noitingoceR retcarahC lacitpO", "Optical Character Recognition", 480),
                    BuildGlyphBackedLatinRun("retrevnoC droW oT FDP", "PDF To Word Converter", 760)
                }
            };
            var rawTextBefore = line.Runs.Select(r => r.RawText).ToList();

            var result = repair.RepairLineRuns(line, true);

            AssertSequence(
                new[]
                {
                    "\u0646\u0645\u0648\u0646\u0647",
                    "\u0647\u0648\u0634",
                    "\u062F\u0631",
                    "\u0632\u0628\u0627\u0646\u0647\u0627:",
                    "\u062F\u0631\u06CC/\u0641\u0627\u0631\u0633\u06CC\u060C",
                    "PDF",
                    "OCR",
                    "Optical Character Recognition",
                    "PDF To Word Converter"
                },
                line.Runs.Select(r => r.Text),
                "glyph-backed runs are rebuilt from glyphs using script direction");
            AssertSequence(rawTextBefore, line.Runs.Select(r => r.RawText), "glyph-backed RTL repair keeps RawText unchanged");
            AssertEqual(9, result.TokensInspected, "glyph-backed repair inspects each token");
            AssertEqual(9, result.TokensRepaired, "glyph-backed repair counts changed tokens");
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

        private static void TestNativeRtlRepairRestoresPersianProductiveSuffixZwnj()
        {
            var service = new NativeRtlTextRepairService();

            AssertEqual(
                "\u062A\u0635\u0645\u06CC\u0645\u200C\u06AF\u06CC\u0631\u06CC",
                service.RepairText("\u062A\u0635\u0645\u06CC\u0645\u06AF\u06CC\u0631\u06CC", true).Text,
                "Persian productive suffix گیری gets conservative ZWNJ");
            AssertEqual(
                "\u0634\u062E\u0635\u06CC\u200C\u0633\u0627\u0632\u06CC",
                service.RepairText("\u0634\u062E\u0635\u06CC\u0633\u0627\u0632\u06CC", true).Text,
                "Persian productive suffix سازی gets conservative ZWNJ");
            AssertEqual(
                "\u0627\u0633\u06A9\u0646\u200C\u0634\u062F\u0647",
                service.RepairText("\u0627\u0633\u06A9\u0646\u0634\u062F\u0647", true).Text,
                "Persian productive suffix شده gets conservative ZWNJ");
            AssertEqual(
                "\u062A\u0635\u0645\u06CC\u0645\u200C\u06AF\u06CC\u0631\u06CC",
                service.RepairText("\u062A\u0635\u0645\u06CC\u0645\u200C\u06AF\u06CC\u0631\u06CC", true).Text,
                "existing ZWNJ is preserved");
            AssertEqual(
                "\u067E\u0627\u062A\u06D0\u0634\u062F\u0647",
                service.RepairText("\u067E\u0627\u062A\u06D0\u0634\u062F\u0647", true).Text,
                "Pashto-shaped words remain unchanged");
            AssertEqual(
                "\u0646\u0648\u0634\u062A\u0646",
                service.RepairText("\u0646\u0648\u0634\u062A\u0646", true).Text,
                "unrelated Persian word remains unchanged");
            AssertEqual(
                "OCR123",
                service.RepairText("OCR123", true).Text,
                "Latin and digits remain unchanged");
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

        private static void TestNativeWriterSavesReadableUnsafeRtlLayout()
        {
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var layout = BuildManualNativeLayout(badRtl, true);
                layout.RtlQualityPassed = false;
                layout.RtlTokensStillSuspicious = 3;
                layout.Warnings.Add("Synthetic native quality warning.");
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = true,
                    RtlLanguage = RtlLanguage.PersianDari
                };
                var quality = new NativeTextQualityValidator().EvaluateLayout(layout);
                Assert(!quality.IsAcceptable, "synthetic readable RTL layout is unsafe according to native quality");

                new DocxLayoutWriter().SaveAsync(layout, output, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(output, "readable unsafe RTL layout still saves through native writer");
                string text = ReadDocxText(output);
                Assert(text.Contains(badRtl), "writer preserves readable native text even when upstream quality warned");
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeWriterRejectsEmptyNoTextLayout()
        {
            string output = CreateTempDocxPath();
            try
            {
                var emptyLayout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-empty-native-test.pdf",
                    RawPlainText = "",
                    PlainText = "",
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 612,
                            Height = 792,
                            Blocks = new List<TextBlockModel>()
                        }
                    }
                };

                var ex = AssertThrows<InvalidOperationException>(() =>
                    new DocxLayoutWriter().SaveAsync(emptyLayout, output, new ResolvedConversionPlan { UseNativeText = true }, true, null, CancellationToken.None)
                        .GetAwaiter()
                        .GetResult(),
                    "empty native layout is rejected by writer");

                Assert(ex.Message.Contains("does not contain readable text"), "empty native layout reports readable text failure");
                Assert(!File.Exists(output), "empty native layout does not create DOCX");
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeWriterSectionBreaksDoNotCreateTrailingBlankPage()
        {
            string multiOutput = CreateTempDocxPath();
            string onePageOutput = CreateTempDocxPath();
            try
            {
                var pages = new List<Tuple<double, double>>();
                for (int i = 0; i < 7; i++)
                    pages.Add(Tuple.Create(612.0, 792.0));
                pages.Add(Tuple.Create(700.0, 900.0));
                var multiPageLayout = BuildPagedNativeLayout(pages);
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = false,
                    RtlLanguage = RtlLanguage.English
                };

                new DocxLayoutWriter().SaveAsync(multiPageLayout, multiOutput, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(multiOutput, "multi-page native DOCX is valid");
                using (var doc = WordprocessingDocument.Open(multiOutput, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(body.ChildElements.Last() is SectionProperties, "final body child is the body-level sectPr");
                    Assert(!string.IsNullOrWhiteSpace(body.Elements<Paragraph>().Last().InnerText), "last paragraph before final sectPr contains page content");
                    AssertEqual(1, body.Elements<SectionProperties>().Count(), "8-page document has one final body-level sectPr");
                    AssertEqual(7, body.Elements<Paragraph>().Count(p => p.ParagraphProperties != null && p.ParagraphProperties.GetFirstChild<SectionProperties>() != null), "8 pages create seven paragraph section breaks");
                    AssertEqual(8, body.Descendants<SectionProperties>().Count(), "8-page document has exactly eight section property records");
                    var finalSection = body.Elements<SectionProperties>().Single();
                    var pageSize = finalSection.GetFirstChild<PageSize>();
                    AssertEqual((UInt32Value)14000U, pageSize.Width, "final body sectPr preserves final page width");
                    AssertEqual((UInt32Value)18000U, pageSize.Height, "final body sectPr preserves final page height");
                    var finalMargin = finalSection.GetFirstChild<PageMargin>();
                    AssertEqual(1080, finalMargin.Top.Value, "final page margin top is preserved");
                    AssertEqual(1080, finalMargin.Bottom.Value, "final page margin bottom is preserved");
                }

                var onePageLayout = BuildPagedNativeLayout(new[] { Tuple.Create(700.0, 900.0) });
                new DocxLayoutWriter().SaveAsync(onePageLayout, onePageOutput, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(onePageOutput, "one-page native DOCX is valid");
                using (var doc = WordprocessingDocument.Open(onePageOutput, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(body.ChildElements.Last() is SectionProperties, "one-page final body child is sectPr");
                    Assert(!string.IsNullOrWhiteSpace(body.Elements<Paragraph>().Last().InnerText), "one-page content paragraph precedes final body sectPr");
                    AssertEqual(1, body.Elements<SectionProperties>().Count(), "one-page document has one body-level sectPr");
                    AssertEqual(0, body.Elements<Paragraph>().Count(p => p.ParagraphProperties != null && p.ParagraphProperties.GetFirstChild<SectionProperties>() != null), "one-page document has no paragraph section breaks");
                    var pageSize = body.Elements<SectionProperties>().Single().GetFirstChild<PageSize>();
                    AssertEqual((UInt32Value)14000U, pageSize.Width, "one-page body sectPr preserves page width");
                    AssertEqual((UInt32Value)18000U, pageSize.Height, "one-page body sectPr preserves page height");
                }
            }
            finally
            {
                TryDelete(multiOutput);
                TryDelete(onePageOutput);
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

        private static void TestNativeUnsafeRtlPreservesCoordinatesWhenCleanRepairExists()
        {
            string input = CreatePdfWithText("Searchable host PDF for native coordinate preservation.");
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            string repairedRtl = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u062F\u0631 \u0622\u0645\u0648\u0632\u0634";
            string englishText = "English paragraph remains left to right.";
            string nativePlainText = repairedRtl + "\n\n" + englishText;
            try
            {
                Assert(RtlTextService.ContainsLikelyReversedRtlText(badRtl), "known bad reversed RTL string is detected");
                Assert(!RtlTextService.ContainsLikelyReversedRtlText(repairedRtl), "known repaired RTL string is clean");
                var writer = new CountingDocxLayoutWriter();
                var vm = CreateNativeRtlSaveViewModel(input, output, nativePlainText, badRtl, 60, 60);
                vm.DocxLayoutWriterService = writer;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.LastConversionUsedNativePlainTextFallback, "unsafe RTL output does not use native plain fallback even when repaired text looks clean");
                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "unsafe RTL output does not switch to direct selectable text fallback");
                Assert(vm.LastConversionUsedNativeLayoutPath, "unsafe RTL output keeps the native layout path");
                Assert(!vm.LastConversionUsedOcr, "native coordinate preservation does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "native coordinate preservation does not call old legacy fallback");
                AssertEqual(1, writer.SaveCount, "unsafe native RTL routes SaveWord through DocxLayoutWriter");
                AssertEqual("NativePdfLayout", vm.LastConversionExportPath, "native layout is recorded as final export path");
                Assert(vm.ConversionLog.Contains("RawQuality="), "raw native quality is logged");
                Assert(vm.ConversionLog.Contains("PlainQuality="), "plain native quality is logged");
                Assert(vm.ConversionLog.Contains("RtlTokensRepaired=60"), "repaired token count is logged");
                Assert(vm.ConversionLog.Contains("RepairedRatio=1.00"), "repaired ratio is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutUnsafeButCoordinatesPreserved=true"), "unsafe native layout preservation is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=NativePdfLayout"), "final native layout source is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutMode=AbsoluteCoordinates"), "absolute coordinate writer mode is logged");
                Assert(!vm.ConversionLog.Contains("DirectTextLength="), "direct selectable text is not extracted");
                Assert(!vm.ConversionLog.Contains("FinalTextSource=DirectSelectableTextFallback"), "direct fallback source is not logged");
                Assert(vm.ConversionLog.Contains("UseOcr=false"), "native coordinate path logs OCR disabled");
                AssertDocxValidNotEmpty(output, "native coordinate writer creates DOCX");
                string text = ReadDocxText(output);
                Assert(text.Contains(repairedRtl), "DOCX contains repaired native RTL text");
                Assert(!text.Contains("\u0634\u0632\u0648\u0645\u0622"), "DOCX does not contain corrupted native RTL token");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestNativeUnsafeRtlKeepsNativeLayoutWhenPlainTextUnsafe()
        {
            string input = CreatePdfWithText("Searchable host PDF for unsafe native layout.");
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                Assert(RtlTextService.ContainsLikelyReversedRtlText(badRtl), "known bad reversed RTL string is detected");
                var writer = new CountingDocxLayoutWriter();
                var vm = CreateNativeRtlSaveViewModel(input, output, badRtl, badRtl, 3, 0);
                vm.DocxLayoutWriterService = writer;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "unsafe native RTL does not switch to direct selectable text fallback");
                Assert(!vm.LastConversionUsedNativePlainTextFallback, "bad native plain text does not use native plain fallback");
                Assert(vm.LastConversionUsedNativeLayoutPath, "unsafe native RTL keeps the native layout path");
                Assert(!vm.LastConversionUsedOcr, "unsafe native RTL native path does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "unsafe native RTL native path does not call old legacy fallback");
                AssertEqual(1, writer.SaveCount, "unsafe native RTL still reaches DocxLayoutWriter");
                AssertEqual("NativePdfLayout", vm.LastConversionExportPath, "native layout is recorded as final export path");
                Assert(vm.ConversionLog.Contains("RawQuality="), "raw native quality is logged");
                Assert(vm.ConversionLog.Contains("PlainQuality="), "plain native quality is logged");
                Assert(vm.ConversionLog.Contains("RtlTokensRepaired=0"), "repaired token count is logged");
                Assert(vm.ConversionLog.Contains("RepairedRatio=0.00"), "repaired ratio is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutUnsafeButCoordinatesPreserved=true"), "unsafe native layout preservation is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=NativePdfLayout"), "final native layout source is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutMode=AbsoluteCoordinates"), "absolute coordinate writer mode is logged");
                Assert(!vm.ConversionLog.Contains("DirectTextLength="), "direct selectable text is not extracted");
                Assert(!vm.ConversionLog.Contains("FinalTextSource=DirectSelectableTextFallback"), "direct fallback source is not logged");
                Assert(vm.ConversionLog.Contains("UseOcr=false"), "native coordinate path logs OCR disabled");
                AssertDocxValidNotEmpty(output, "unsafe native RTL remains saved by native writer");
                Assert(ReadDocxText(output).Contains(badRtl), "unsafe native RTL text is preserved for upstream quality handling");
            }
            finally
            {
                TryDelete(input);
                TryDelete(output);
            }
        }

        private static void TestUnsafeNativeRtlRoutesSaveWordToDocxLayoutWriter()
        {
            string input = CreatePdfWithText("Searchable host PDF for native writer routing.");
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var writer = new CountingDocxLayoutWriter();
                var vm = CreateNativeRtlSaveViewModel(input, output, badRtl, badRtl, 3, 0);
                vm.DocxLayoutWriterService = writer;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "direct selectable fallback is not marked on ViewModel");
                Assert(!vm.LastConversionUsedNativePlainTextFallback, "native plain fallback is not marked on ViewModel");
                Assert(vm.LastConversionUsedNativeLayoutPath, "native layout path remains selected");
                AssertEqual(1, writer.SaveCount, "SaveWord routes unsafe native RTL to DocxLayoutWriter");
                Assert(!vm.LastConversionUsedOcr, "native writer route does not call OCR");
                Assert(!vm.LastWordExportUsedLegacyFallback, "native writer route is not old legacy fallback");
                Assert(vm.ConversionLog.Contains("NativeLayoutUnsafeButCoordinatesPreserved=true"), "unsafe native coordinate preservation is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=NativePdfLayout"), "native final source is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutMode=AbsoluteCoordinates"), "absolute coordinate writer mode is logged");
                Assert(!vm.ConversionLog.Contains("DirectTextLength="), "direct selectable text is not extracted");
                AssertDocxValidNotEmpty(output, "unsafe native writer route still saves readable DOCX");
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

        private static void TestDirectSelectableTextFallbackDefaultDoesNotWriteTextTables()
        {
            string output = CreateTempDocxPath();
            string pashtoWord = "\u06AB\u0632\u0627\u0631\u0634";
            string dariWord = "\u06A9\u0627\u0644";
            string fallbackText = string.Join("\n", new[]
            {
                "Intro paragraph remains outside the table.",
                "",
                "Name\tLanguage\tStatus",
                pashtoWord + "\t\u067E\u069A\u062A\u0648\tReady",
                dariWord + "\t\u062F\u0631\u06CC\tDone",
                "",
                "After paragraph remains outside the table."
            });
            var layout = BuildCoordinateTableLayout(new string[][]
            {
                new[] { "Name", "Language", "Status" },
                new[] { pashtoWord, "\u067E\u069A\u062A\u0648", "Ready" },
                new[] { dariWord, "\u062F\u0631\u06CC", "Done" }
            });
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, false, layout);

                AssertEqual(0, result.Item5, "default direct fallback detects no tables");
                AssertEqual(0, result.Item6, "default direct fallback writes no table rows");
                AssertEqual(0, result.Item7, "default direct fallback writes no table columns");
                AssertEqual(0, result.GeometryPagesScanned, "default direct fallback does not run geometry table reconstruction");
                AssertEqual(0, result.GeometryCandidateTables, "default direct fallback produces no geometry table candidates");
                AssertEqual(0, result.GeometryTablesSkippedUnsafeText, "default direct fallback skips no unsafe table text");
                AssertEqual(0, result.GeometryTablesSkippedBadSizing, "default direct fallback skips no bad table sizing");
                AssertEqual("", result.GeometryTableWidthMode, "default direct fallback has no table width mode");
                AssertEqual("", result.GeometryTableCellWidthMode, "default direct fallback has no cell width mode");
                AssertEqual("", result.GeometryTableFontSize, "default direct fallback has no table font size");
                AssertEqual("", result.GeometryUnsafeCellSamples, "default direct fallback has no unsafe cell samples");
                AssertDocxValidNotEmpty(output, "default direct fallback DOCX is valid");
                string text = ReadDocxText(output);
                Assert(text.Contains("Intro paragraph remains outside the table."), "non-table intro remains a paragraph");
                Assert(text.Contains("After paragraph remains outside the table."), "non-table after text remains a paragraph");
                Assert(text.Contains(pashtoWord), "Pashto table text is not reversed");
                Assert(text.Contains(dariWord), "Dari table text is not reversed");
                Assert(!text.Contains("\u0634\u0631\u0627\u0632\u06AB"), "Pashto table text does not contain reversed word");
                Assert(!text.Contains("\u0644\u0627\u06A9"), "Dari table text does not contain reversed word");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Elements<Table>().Count(), "default direct fallback writes no Word tables");
                    var paragraphTexts = body.Elements<Paragraph>().Select(p => p.InnerText).ToList();
                    Assert(paragraphTexts.Any(x => x.Contains("Name")), "default direct fallback writes delimited text as a paragraph");
                    Assert(body.Descendants<FontSize>().All(f => f.Val != null && f.Val.Value == "22"), "default direct fallback keeps normal paragraph font size");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestDirectSelectableTextFallbackWritesStackedWordTable()
        {
            string output = CreateTempDocxPath();
            string pashtoWord = "\u06AB\u0632\u0627\u0631\u0634";
            string dariWord = "\u06A9\u0627\u0644";
            var layout = BuildCoordinateTableLayout(new string[][]
            {
                new[] { pashtoWord, "Score", "Ready", "Now" },
                new[] { dariWord, null, "Done", "Later" },
                new[] { "Status", "Total", "80", "Complete" }
            });
            string fallbackText = string.Join("\n", new[]
            {
                "Standalone introduction remains a paragraph.",
                pashtoWord,
                "Score",
                "Ready",
                "Now",
                dariWord,
                "Done",
                "Later",
                "Status",
                "Total",
                "80",
                "Complete",
                "Standalone ending remains a paragraph."
            });
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, true, layout);

                AssertEqual(1, result.Item5, "stacked direct fallback detects one table block");
                AssertEqual(3, result.Item6, "stacked direct fallback writes three table rows");
                AssertEqual(4, result.Item7, "sparse direct fallback writes four table columns");
                AssertEqual(1, result.GeometryCandidateTables, "sparse geometry produces one table candidate");
                AssertEqual(1, result.GeometryAcceptedTables, "sparse geometry accepts one table candidate");
                AssertEqual(1, result.GeometryWrittenTables, "sparse geometry writes the accepted table");
                AssertEqual(0, result.GeometryTableMaterializationFailed, "sparse geometry materializes without failures");
                AssertEqual(2, result.GeometryRtlCellsChecked, "sparse geometry checks RTL table cells");
                AssertEqual(0, result.GeometryRtlCellsRepaired, "sparse geometry does not repair already-safe RTL table cells");
                AssertEqual(0, result.GeometryTablesSkippedUnsafeText, "sparse geometry skips no unsafe table text");
                AssertEqual("none", result.GeometryUnsafeCellSamples, "sparse geometry logs no unsafe cell samples");
                AssertEqual(0, result.GeometryTablesSkippedBadSizing, "sparse geometry skips no bad sizing");
                AssertEqual("FixedPageWidth", result.GeometryTableWidthMode, "sparse geometry logs fixed page-width table mode");
                AssertEqual("FromLocalGeometry", result.GeometryTableCellWidthMode, "sparse geometry logs local geometry cell widths");
                AssertEqual("9pt", result.GeometryTableFontSize, "sparse geometry logs compact table font size");
                Assert(result.GeometryXClusters >= 4, "sparse geometry reports four or more X clusters");
                Assert(result.GeometryMultiColumnRows >= 3, "sparse geometry reports multi-column rows");
                AssertDocxValidNotEmpty(output, "stacked direct fallback table DOCX is valid");
                string text = ReadDocxText(output);
                Assert(text.Contains("Standalone introduction remains a paragraph."), "stacked table intro remains a paragraph");
                Assert(text.Contains("Standalone ending remains a paragraph."), "stacked table ending remains a paragraph");
                Assert(text.Contains(pashtoWord), "stacked Pashto table text is not reversed");
                Assert(text.Contains(dariWord), "stacked Dari table text is not reversed");
                Assert(!text.Contains("\u0634\u0631\u0627\u0632\u06AB"), "stacked Pashto table text does not contain reversed word");
                Assert(!text.Contains("\u0644\u0627\u06A9"), "stacked Dari table text does not contain reversed word");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    using (var reader = new StreamReader(doc.MainDocumentPart.GetStream(FileMode.Open, FileAccess.Read)))
                    {
                        string documentXml = reader.ReadToEnd();
                        Assert(documentXml.Contains("<w:tbl"), "document.xml contains a real w:tbl element");
                    }

                    var body = doc.MainDocumentPart.Document.Body;
                    var tables = body.Elements<Table>().ToList();
                    AssertEqual(1, tables.Count, "stacked direct fallback writes a real Word table");
                    var table = tables[0];
                    AssertEqual(3, table.Elements<TableRow>().Count(), "stacked direct fallback table has expected row count");
                    Assert(table.Elements<TableRow>().All(r => r.Elements<TableCell>().Count() == 4), "sparse direct fallback table has expected cell count");
                    Assert(table.Descendants<TableBorders>().Any(), "stacked direct fallback table has borders");
                    var tableProperties = table.GetFirstChild<TableProperties>();
                    Assert(tableProperties != null, "stacked direct fallback table has properties");
                    var tableWidth = tableProperties.GetFirstChild<TableWidth>();
                    Assert(tableWidth != null && tableWidth.Type != null && tableWidth.Type.Value == TableWidthUnitValues.Dxa, "stacked direct fallback table uses fixed dxa width");
                    AssertEqual("9360", tableWidth.Width.Value, "stacked direct fallback table uses full usable page width");
                    var tableLayout = tableProperties.GetFirstChild<TableLayout>();
                    Assert(tableLayout != null && tableLayout.Type != null && tableLayout.Type.Value == TableLayoutValues.Fixed, "stacked direct fallback table uses fixed layout");
                    var tableJustification = tableProperties.GetFirstChild<TableJustification>();
                    Assert(tableJustification != null && tableJustification.Val != null && tableJustification.Val.Value == TableRowAlignmentValues.Right, "RTL stacked direct fallback table is right aligned");
                    var margins = tableProperties.GetFirstChild<TableCellMarginDefault>();
                    Assert(margins != null, "stacked direct fallback table has default cell margins");
                    AssertEqual("40", margins.GetFirstChild<TopMargin>().Width.Value, "stacked direct fallback table has compact top cell margin");
                    AssertEqual("60", Convert.ToString(margins.GetFirstChild<TableCellLeftMargin>().Width.Value), "stacked direct fallback table has compact left cell margin");
                    AssertEqual("40", margins.GetFirstChild<BottomMargin>().Width.Value, "stacked direct fallback table has compact bottom cell margin");
                    AssertEqual("60", Convert.ToString(margins.GetFirstChild<TableCellRightMargin>().Width.Value), "stacked direct fallback table has compact right cell margin");

                    foreach (var row in table.Elements<TableRow>())
                    {
                        var cellWidths = row.Elements<TableCell>()
                            .Select(c => c.GetFirstChild<TableCellProperties>().GetFirstChild<TableCellWidth>())
                            .ToList();
                        Assert(cellWidths.Count == 4, "stacked direct fallback table row has tcW on every cell");
                        Assert(cellWidths.All(w => w != null && w.Type != null && w.Type.Value == TableWidthUnitValues.Dxa), "stacked direct fallback table uses dxa tcW values");
                        int rowWidth = cellWidths.Sum(w => int.Parse(w.Width.Value, System.Globalization.CultureInfo.InvariantCulture));
                        AssertEqual(9360, rowWidth, "stacked direct fallback table cell widths fill usable page width");
                    }

                    Assert(table.Descendants<FontSize>().Any(), "stacked direct fallback table has explicit font sizes");
                    Assert(table.Descendants<FontSize>().All(f => f.Val != null && f.Val.Value == "18"), "stacked direct fallback table uses 9 point font");
                    Assert(table.Descendants<FontSizeComplexScript>().All(f => f.Val != null && f.Val.Value == "18"), "stacked direct fallback table uses 9 point complex-script font");

                    var paragraphTexts = body.Elements<Paragraph>().Select(p => p.InnerText).ToList();
                    Assert(paragraphTexts.Contains("Standalone introduction remains a paragraph."), "stacked intro text is a normal paragraph");
                    Assert(paragraphTexts.Contains("Standalone ending remains a paragraph."), "stacked ending text is a normal paragraph");
                    Assert(!paragraphTexts.Any(p => p.Contains(pashtoWord) || p.Contains(dariWord) || p == "Status" || p == "Complete"), "stacked table text is not duplicated as normal paragraphs");

                    var rtlCellParagraph = table.Descendants<TableCell>()
                        .First(c => c.InnerText.Contains(pashtoWord))
                        .Descendants<Paragraph>()
                        .First();
                    var rtlProperties = rtlCellParagraph.ParagraphProperties;
                    Assert(rtlProperties != null && rtlProperties.GetFirstChild<BiDi>() != null, "stacked Pashto table cell has bidi paragraph settings");
                    Assert(rtlCellParagraph.Descendants<RightToLeftText>().Any(), "stacked Pashto table cell has RTL run settings");

                    var englishCellParagraph = table.Descendants<TableCell>()
                        .First(c => c.InnerText.Contains("Status"))
                        .Descendants<Paragraph>()
                        .First();
                    Assert(!englishCellParagraph.Descendants<BiDi>().Any(), "stacked English table cell has no bidi paragraph settings");
                    Assert(!englishCellParagraph.Descendants<RightToLeftText>().Any(), "stacked English table cell has no RTL run settings");
                    var englishJustification = englishCellParagraph.ParagraphProperties == null ? null : englishCellParagraph.ParagraphProperties.GetFirstChild<Justification>();
                    Assert(englishJustification != null && englishJustification.Val != null && englishJustification.Val.Value == JustificationValues.Left, "stacked English table cell is left aligned");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalRawReversedRtlCellIsRepairedBeforeWriting()
        {
            string output = CreateTempDocxPath();
            string rawRtl = "\u0634\u0631\u0627\u0632\u06AF";
            string repairedRtl = "\u06AF\u0632\u0627\u0631\u0634";
            var layout = BuildCoordinateTableLayoutWithRawText(
                new string[][]
                {
                    new[] { repairedRtl, "Score", "Ready" },
                    new[] { "\u06A9\u0627\u0628\u0644", "80", "Done" },
                    new[] { "Total", "100", "Complete" }
                },
                new string[][]
                {
                    new[] { rawRtl, "Score", "Ready" },
                    new[] { "\u06A9\u0627\u0628\u0644", "80", "Done" },
                    new[] { "Total", "100", "Complete" }
                });
            string fallbackText = string.Join("\n", new[]
            {
                repairedRtl,
                "Score",
                "Ready",
                "\u06A9\u0627\u0628\u0644",
                "80",
                "Done",
                "Total",
                "100",
                "Complete"
            });
            try
            {
                Assert(new NativeTextQualityValidator().IsLikelyReversedToken(rawRtl), "raw RTL cell starts reversed");
                Assert(!new NativeTextQualityValidator().IsLikelyReversedToken(repairedRtl), "plain RTL cell is safe");
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, true, layout);

                AssertEqual(0, result.GeometryWrittenTables, "raw reversed RTL geometry table is skipped in RTL documents even when repaired");
                Assert(result.GeometryRtlCellsChecked >= 2, "raw reversed RTL geometry checks RTL cells");
                AssertEqual(1, result.GeometryRtlCellsRepaired, "raw reversed RTL geometry repairs the unsafe raw cell");
                Assert(result.GeometryRtlCellRepairSamples.Contains(rawRtl + "=>" + repairedRtl), "raw reversed RTL geometry logs raw to repaired sample");
                AssertEqual(1, result.GeometryTablesSkippedRepairedRtl, "raw reversed RTL geometry skips table because an RTL cell required repair");
                AssertEqual(0, result.GeometryTablesSkippedUnsafeText, "raw reversed RTL geometry is not skipped when repaired text is safe");
                AssertDocxValidNotEmpty(output, "raw reversed repaired table DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Elements<Table>().Count(), "raw reversed repaired RTL cell creates no Word table in RTL documents");
                    Assert(body.InnerText.Contains(repairedRtl), "normal fallback paragraph text remains after repaired RTL table skip");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalUnsafeRtlCellSkipsTableWithoutTextLoss()
        {
            string output = CreateTempDocxPath();
            string badRtl = "\u0647\u067E \u062F\u0627\u0648\u06D0\u0647 \u062F";
            var layout = BuildCoordinateTableLayout(new string[][]
            {
                new[] { badRtl, "Score", "Ready" },
                new[] { "Amount", "80", "Done" },
                new[] { "Total", "100", "Complete" }
            });
            string fallbackText = string.Join("\n", new[]
            {
                "Paragraph before unsafe table.",
                badRtl,
                "Score",
                "Ready",
                "Amount",
                "80",
                "Done",
                "Total",
                "100",
                "Complete",
                "Paragraph after unsafe table."
            });
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, true, layout);

                AssertEqual(1, result.GeometryAcceptedTables, "unsafe RTL geometry candidate is accepted before materialization safety check");
                AssertEqual(0, result.GeometryWrittenTables, "unsafe RTL geometry table is not written");
                AssertEqual(0, result.Item5, "unsafe RTL geometry writes no fallback tables");
                AssertEqual(1, result.GeometryTableMaterializationFailed, "unsafe RTL geometry is counted as materialization failure");
                AssertEqual(1, result.GeometryRtlCellsChecked, "unsafe RTL geometry checks the unsafe RTL cell");
                AssertEqual(0, result.GeometryRtlCellsRepaired, "unsafe RTL geometry does not count unrepaired unsafe cells as repaired");
                AssertEqual(1, result.GeometryRtlCellsStillUnsafe, "unsafe RTL geometry counts repaired cell text that is still unsafe");
                AssertEqual(1, result.GeometryTablesSkippedUnsafeText, "unsafe RTL geometry increments unsafe text skip count");
                AssertEqual(0, result.GeometryTablesSkippedBadSizing, "unsafe RTL geometry is not counted as bad sizing");
                Assert(result.GeometryTableMaterializationRejectReasons.Contains("UnsafeRtlCellText"), "unsafe RTL geometry reject reason is logged");
                Assert(result.GeometryUnsafeCellSamples.Contains(badRtl), "unsafe RTL geometry logs a short unsafe cell sample");
                AssertDocxValidNotEmpty(output, "unsafe RTL table skip DOCX is valid");

                string text = ReadDocxText(output);
                Assert(text.Contains("Paragraph before unsafe table."), "paragraph before unsafe table is preserved");
                Assert(text.Contains("Paragraph after unsafe table."), "paragraph after unsafe table is preserved");
                Assert(text.Contains(badRtl), "unsafe RTL cell text is preserved as normal fallback text");
                Assert(text.Contains("Score"), "unsafe skipped table keeps first row text");
                Assert(text.Contains("Complete"), "unsafe skipped table keeps final row text");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Elements<Table>().Count(), "unsafe RTL cell creates no Word table");
                    var paragraphTexts = body.Elements<Paragraph>().Select(p => p.InnerText).ToList();
                    Assert(paragraphTexts.Any(p => p.Contains(badRtl)), "unsafe RTL cell remains as a normal paragraph");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalSafeRtlTableStillWrites()
        {
            string output = CreateTempDocxPath();
            string safeRtl = "\u06AF\u0632\u0627\u0631\u0634";
            string safeRtlSecond = "\u06A9\u0627\u0628\u0644";
            var layout = BuildCoordinateTableLayout(new string[][]
            {
                new[] { safeRtl, "Score", "Ready" },
                new[] { safeRtlSecond, "80", "Done" },
                new[] { "Total", "100", "Complete" }
            });
            string fallbackText = string.Join("\n", new[]
            {
                safeRtl,
                "Score",
                "Ready",
                safeRtlSecond,
                "80",
                "Done",
                "Total",
                "100",
                "Complete"
            });
            try
            {
                Assert(!new NativeTextQualityValidator().IsLikelyReversedToken(safeRtl), "safe RTL test cell is not detected as reversed");
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, true, layout);

                AssertEqual(1, result.GeometryWrittenTables, "safe RTL geometry table is written");
                Assert(result.GeometryRtlCellsChecked >= 2, "safe RTL geometry checks RTL table cells");
                AssertEqual(0, result.GeometryRtlCellsRepaired, "safe RTL geometry repairs no cells");
                AssertEqual(0, result.GeometryTablesSkippedUnsafeText, "safe RTL geometry table is not skipped as unsafe");
                AssertEqual("none", result.GeometryUnsafeCellSamples, "safe RTL geometry logs no unsafe samples");
                AssertDocxValidNotEmpty(output, "safe RTL table DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var table = doc.MainDocumentPart.Document.Body.Elements<Table>().Single();
                    Assert(table.InnerText.Contains(safeRtl), "safe RTL cell remains inside the table");
                    var englishCellParagraph = table.Descendants<TableCell>()
                        .First(c => c.InnerText.Contains("Total"))
                        .Descendants<Paragraph>()
                        .First();
                    Assert(!englishCellParagraph.Descendants<BiDi>().Any(), "English cell in safe RTL table stays LTR");
                    Assert(!englishCellParagraph.Descendants<RightToLeftText>().Any(), "English cell in safe RTL table has no RTL run setting");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalTableDetectionAcceptsManySparseCandidates()
        {
            string output = CreateTempDocxPath();
            string fallbackText;
            var layout = BuildManySparseCandidateTables(58, out fallbackText);
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, false, true, true, layout);

                Assert(result.GeometryCandidateTables >= 58, "experimental geometry reports many candidate table regions");
                Assert(result.GeometryAcceptedTables >= 1, "experimental geometry accepts at least one sparse candidate");
                Assert(result.Item5 >= 1, "experimental geometry writes at least one sparse table");
                Assert(result.GeometryWrittenTables > 0, "experimental geometry records written tables");
                Assert(result.GeometryWrittenTables == result.Item5, "written table count matches detected table count");
                AssertDocxValidNotEmpty(output, "many sparse candidate DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(body.Elements<Table>().Any(), "many sparse candidates create a real Word table");
                    Assert(body.Elements<Table>().First().Elements<TableRow>().Count() >= 3, "accepted sparse table has table rows");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalAcceptedTableWritesWithoutFallbackAnchor()
        {
            string output = CreateTempDocxPath();
            var layout = BuildCoordinateTableLayout(new string[][]
            {
                new[] { "Cell A1", "Cell A2", "Cell A3" },
                new[] { "Cell B1", "Cell B2", "Cell B3" },
                new[] { "Cell C1", "Cell C2", "Cell C3" }
            });
            string fallbackText = "Paragraph before unmatched accepted table.\nParagraph after unmatched accepted table.";
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, false, true, true, layout);

                AssertEqual(1, result.GeometryAcceptedTables, "unmatched geometry table is accepted");
                AssertEqual(1, result.GeometryWrittenTables, "unmatched accepted geometry table is written");
                AssertEqual(1, result.Item5, "unmatched accepted geometry table is counted as detected");
                AssertEqual(3, result.Item6, "unmatched accepted geometry table writes three rows");
                AssertEqual(3, result.Item7, "unmatched accepted geometry table writes three columns");
                AssertEqual(0, result.GeometryTableMaterializationFailed, "unmatched accepted geometry table materializes");
                AssertDocxValidNotEmpty(output, "unmatched accepted geometry DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(1, body.Elements<Table>().Count(), "unmatched accepted geometry writes a real Word table");
                    Assert(body.InnerText.Contains("Paragraph before unmatched accepted table."), "paragraph before unmatched table is preserved");
                    Assert(body.InnerText.Contains("Paragraph after unmatched accepted table."), "paragraph after unmatched table is preserved");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestExperimentalTableDetectionRejectsIndentedProse()
        {
            string output = CreateTempDocxPath();
            string fallbackText;
            var layout = BuildIndentedProseLayout(out fallbackText);
            try
            {
                var result = SaveDirectSelectableTextFallbackDocx(fallbackText, output, false, true, true, layout);

                Assert(result.GeometryCandidateTables >= 1, "indented prose is considered as a geometry candidate");
                AssertEqual(0, result.GeometryAcceptedTables, "indented prose is not accepted as a table");
                AssertEqual(0, result.Item5, "indented prose writes no tables");
                Assert(result.GeometryCandidateRejectReasons.Contains("MostlyLongProse"), "indented prose rejection is diagnosed");
                AssertDocxValidNotEmpty(output, "indented prose DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Elements<Table>().Count(), "indented prose creates no Word tables");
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
            string third = "A third normal paragraph remains outside tables.";
            string fallbackText = first + "\n\n" + second + "\n" + third;
            var layout = BuildCoordinateLineLayout(new[] { first, second, third });
            try
            {
                var direction = SaveDirectSelectableTextFallbackDocx(fallbackText, output, true, true, true, layout);

                AssertEqual(0, direction.Item3, "English-only direct fallback writes no RTL paragraphs");
                AssertEqual(3, direction.Item4, "English-only direct fallback writes LTR paragraphs");
                AssertEqual(0, direction.Item5, "normal English paragraphs do not become tables");
                AssertEqual(0, direction.Item6, "normal English paragraphs write no table rows");
                AssertEqual(0, direction.GeometryCandidateTables, "normal English paragraphs produce no geometry table candidates");
                Assert(direction.GeometrySkipReason == "NotEnoughXClusters" || direction.GeometrySkipReason == "NotEnoughMultiColumnRows", "normal English paragraph geometry reports a low-confidence reason");
                AssertDocxValidNotEmpty(output, "English direct fallback creates editable DOCX");
                string text = ReadDocxText(output);
                Assert(text.Contains(first), "English punctuation remains readable");
                Assert(text.Contains(second), "English numbered punctuation remains readable");
                Assert(text.Contains(third), "English normal paragraph remains readable");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Elements<Table>().Count(), "normal English paragraphs do not create Word tables");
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

        private static void TestUnsafeNativeRtlDoesNotExtractDirectTextWhenWriterRejects()
        {
            string input = CreateEmptyPdf();
            string output = CreateTempDocxPath();
            string badRtl = "\u0634\u0632\u0648\u0645\u0622 \u06CC\u0639\u0648\u0646\u0635\u0645 \u062A\u06CC\u0645\u0647\u0627";
            try
            {
                var writer = new CountingDocxLayoutWriter();
                var vm = CreateNativeRtlSaveViewModel(input, output, badRtl, badRtl, 3, 3);
                vm.DocxLayoutWriterService = writer;

                vm.SaveWordAsync().GetAwaiter().GetResult();

                AssertDocxValidNotEmpty(output, "unsafe native RTL writer saves readable native DOCX");
                AssertEqual(1, writer.SaveCount, "unsafe native RTL reaches DocxLayoutWriter");
                Assert(!vm.LastConversionUsedOcr, "unsafe native RTL failure does not call OCR");
                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "unsafe direct text is not marked as fallback");
                Assert(!vm.LastConversionUsedNativePlainTextFallback, "native plain fallback is not marked");
                Assert(vm.LastConversionUsedNativeLayoutPath, "unsafe native RTL keeps native layout path");
                Assert(!vm.LastWordExportUsedLegacyFallback, "unsafe native RTL failure does not call old legacy fallback");
                Assert(vm.ConversionLog.Contains("NativeLayoutUnsafeButCoordinatesPreserved=true"), "unsafe native coordinate preservation is logged");
                Assert(vm.ConversionLog.Contains("FinalTextSource=NativePdfLayout"), "native final source is logged");
                Assert(vm.ConversionLog.Contains("NativeLayoutMode=AbsoluteCoordinates"), "absolute coordinate writer mode is logged");
                Assert(!vm.ConversionLog.Contains("DirectTextLength="), "direct selectable text is not extracted");
                Assert(!vm.ConversionLog.Contains("DirectFallbackRejectedReason="), "direct selectable fallback is not evaluated");
                Assert(!vm.ConversionLog.Contains("FinalTextSource=None"), "native coordinate route does not log no final text source");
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
            string repairedRtl = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u062F\u0631 \u0622\u0645\u0648\u0632\u0634";
            try
            {
                var vm = new MainViewModel
                {
                    SelectedFilePath = input,
                    OutputFolder = Path.GetTempPath(),
                    SourceHasSelectableTextHint = true,
                    SuppressErrorDialogs = true,
                    StrictRtlValidation = true,
                    NativeLayoutService = new FixedNativePdfLayoutExtractionService(
                        BuildManualNativeLayout(repairedRtl, badRtl, true, 3, 3))
                };
                vm.SelectedDocumentLanguage = OcrLanguageMapper.PersianDari;

                bool converted = vm.ConvertAsync().GetAwaiter().GetResult();

                Assert(converted, "strict RTL validation accepts repaired native coordinate text");
                Assert(!vm.LastConversionUsedDirectSelectableTextFallback, "strict path does not mark direct selectable text fallback");
                Assert(!vm.LastConversionUsedNativePlainTextFallback, "strict path does not mark native plain fallback");
                Assert(vm.LastConversionUsedNativeLayoutPath, "strict path keeps native layout coordinates");
                Assert(vm.ConversionLog.Contains("NativeLayoutUnsafeButCoordinatesPreserved=true"), "strict path logs coordinate preservation");
                Assert(vm.ConversionLog.Contains("FinalTextSource=NativePdfLayout"), "strict path logs native final source");
                Assert(!vm.StatusMessage.Contains("Visual Reference"), "strict path does not suggest Visual Reference");
                Assert(!vm.LastConversionUsedOcr, "strict native coordinate path does not call OCR");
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

        private static void TestNativeGraphicsExtractionCapturesImagesAndVectorPaths()
        {
            string input = CreatePdfWithNativeGraphicsSamples();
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

                Assert(layout.Pages.Count == 2, "native graphics extraction keeps both pages");
                Assert(Math.Abs(layout.Pages[0].Width - 360) <= 0.1 && Math.Abs(layout.Pages[0].Height - 480) <= 0.1, "first graphics page size is preserved");
                Assert(Math.Abs(layout.Pages[1].Width - 540) <= 0.1 && Math.Abs(layout.Pages[1].Height - 720) <= 0.1, "second graphics page size is preserved");
                Assert(layout.Pages.All(p => p.Images.Count > 0), "images are extracted on each native page");
                Assert(layout.Pages.All(p => p.VectorPaths.Count > 0), "vector paths are extracted on each native page");

                var images = layout.Pages.SelectMany(p => p.Images).ToList();
                Assert(images.All(i => i.SourceOrder > 0 && i.ImageNumber > 0), "native images preserve source order");
                Assert(images.All(i => i.Width > 0 && i.Height > 0), "native image placement bounds are captured");
                Assert(images.All(i => i.PixelWidth > 0 && i.PixelHeight > 0), "native image sample dimensions are captured");
                Assert(images.All(i => (i.RawBytes != null && i.RawBytes.Length > 0) || (i.PngBytes != null && i.PngBytes.Length > 0)), "native image bytes are captured");

                var paths = layout.Pages.SelectMany(p => p.VectorPaths).ToList();
                Assert(paths.All(p => p.SourceOrder > 0 && p.PathNumber > 0), "native vector paths preserve source order");
                Assert(paths.Any(p => p.Width > 0 && p.Height > 0), "native vector path bounds are captured");
                Assert(paths.Any(p => p.SubPaths.Count > 0), "native vector subpaths are captured");
                Assert(paths.SelectMany(p => p.SubPaths).Any(s => s.Points.Count >= 2), "native vector points are captured");
                Assert(layout.Warnings.Any(w => w.Contains("NativeImages=") && w.Contains("NativeVectorPaths=")), "native graphics counts are logged");
            }
            finally
            {
                TryDelete(input);
            }
        }

        private static void TestNativeRuledTableDetectionAssignsCellsAndKeepsFallback()
        {
            string rtlText = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC";
            var page = BuildNativeRuledTablePage(true, rtlText);
            var result = new NativeTableDetectionService().DetectAndApply(page);

            AssertEqual(1, result.DetectedTables, "closed native ruled grid is detected");
            Assert(result.AssignedRuns > 0, "native ruled table assigns text runs to cells");
            AssertEqual(1, page.NativeTables.Count, "page stores one native table");
            var table = page.NativeTables[0];
            Assert(table.Confidence >= 0.85, "native ruled table has high confidence");
            AssertEqual(2, table.Rows.Count, "native ruled table has two rows");
            Assert(table.Rows.All(r => r.Cells.Count == 2), "native ruled table has two physical columns");
            Assert(table.Rows[0].Cells[0].Width < table.Rows[0].Cells[1].Width, "native ruled table preserves unequal column widths");
            Assert(table.Rows[0].Cells[1].Text.Contains("AI OCR PDF"), "mixed English cell text is assigned");
            Assert(table.Rows[1].Cells[0].Text.Contains(rtlText), "RTL cell text is assigned");
            Assert(!string.IsNullOrWhiteSpace(table.Rows[0].Cells[0].FillColor), "header fill is detected");

            string remainingText = string.Join("\n", page.Blocks.SelectMany(b => b.Lines).Select(l => l.Text));
            Assert(remainingText.Contains("Paragraph before table"), "normal text before table remains");
            Assert(remainingText.Contains("Paragraph after table"), "normal text after table remains");
            Assert(!remainingText.Contains("AI OCR PDF"), "assigned table text is removed from normal flow");
            Assert(!remainingText.Contains(rtlText), "assigned RTL table text is removed from normal flow");

            var lowConfidence = BuildNativeRuledTablePage(false, rtlText);
            var lowResult = new NativeTableDetectionService().DetectAndApply(lowConfidence);
            AssertEqual(0, lowResult.DetectedTables, "low-confidence open grid is not accepted");
            string fallbackText = string.Join("\n", lowConfidence.Blocks.SelectMany(b => b.Lines).Select(l => l.Text));
            Assert(fallbackText.Contains("AI OCR PDF"), "low-confidence table-like region remains normal text");
            Assert(fallbackText.Contains(rtlText), "low-confidence RTL table-like text remains normal text");
        }

        private static void TestNativeRuledTableDocxWritesFixedTablesInPageOrder()
        {
            string output = CreateTempDocxPath();
            string rtlText = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC";
            try
            {
                var page = BuildNativeRuledTablePage(true, rtlText);
                new NativeTableDetectionService().DetectAndApply(page);
                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-native-ruled-table.pdf",
                    Pages = new List<PageModel> { page },
                    PlainText = "Paragraph before table\nAI OCR PDF\n" + rtlText + "\nParagraph after table",
                    RawPlainText = "Paragraph before table\nAI OCR PDF\n" + rtlText + "\nParagraph after table"
                };
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = false,
                    RtlLanguage = RtlLanguage.English
                };

                new DocxLayoutWriter().SaveAsync(layout, output, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(output, "native ruled table DOCX is valid");
                Assert(layout.Warnings.Contains("NativeTablesWritten=1"), "native table writer logs written table count");
                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var content = body.ChildElements.Where(e => !(e is SectionProperties)).ToList();
                    Assert(content.Count >= 3, "native table page has paragraphs around the table");
                    Assert(content[0] is Paragraph && ((Paragraph)content[0]).InnerText.Contains("Paragraph before table"), "paragraph before table is first");
                    Assert(content[1] is Table, "native ruled table is written between paragraphs");
                    Assert(content[2] is Paragraph && ((Paragraph)content[2]).InnerText.Contains("Paragraph after table"), "paragraph after table follows table");

                    var wordTable = body.Elements<Table>().Single();
                    var properties = wordTable.GetFirstChild<TableProperties>();
                    Assert(properties.GetFirstChild<TableLayout>().Type.Value == TableLayoutValues.Fixed, "native ruled table uses fixed layout");
                    Assert(properties.GetFirstChild<TableBorders>() != null, "native ruled table preserves borders");
                    var gridWidths = wordTable.GetFirstChild<TableGrid>().Elements<GridColumn>().Select(c => ParseOpenXmlInt(c.Width)).ToList();
                    AssertEqual(2, gridWidths.Count, "native ruled table writes two grid columns");
                    Assert(gridWidths[0] < gridWidths[1], "native ruled table preserves physical unequal column ratio");

                    var rtlCell = wordTable.Descendants<TableCell>().First(c => c.InnerText.Contains(rtlText));
                    Assert(rtlCell.Descendants<BiDi>().Any(), "RTL native table cell uses bidi paragraph direction from cell text");
                    var englishCell = wordTable.Descendants<TableCell>().First(c => c.InnerText.Contains("AI OCR PDF"));
                    Assert(!englishCell.Descendants<BiDi>().Any(), "English native table cell remains LTR");
                    Assert(englishCell.InnerText.Contains("AI OCR PDF"), "mixed English table text order is preserved");
                    Assert(wordTable.Descendants<Shading>().Any(), "detectable header fill is written as cell shading");

                    string extracted = body.InnerText;
                    AssertEqual(1, CountOccurrences(extracted, "AI OCR PDF"), "table text is not duplicated in DOCX output");
                    AssertEqual(1, CountOccurrences(extracted, rtlText), "RTL table text is not duplicated in DOCX output");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativePdfLayoutUsesLetterPointSizeForRuns()
        {
            string input = CreatePdfWithFontSizeSamples();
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
                var runs = layout.Pages
                    .SelectMany(p => p.Blocks)
                    .SelectMany(b => b.Lines)
                    .SelectMany(l => l.Runs)
                    .ToList();
                var twelve = runs.FirstOrDefault(r => string.Equals(r.Text, "TwelvePoint", StringComparison.Ordinal));
                var eighteen = runs.FirstOrDefault(r => string.Equals(r.Text, "EighteenPoint", StringComparison.Ordinal));

                Assert(twelve != null, "12pt native run is extracted");
                Assert(eighteen != null, "18pt native run is extracted");
                Assert(Math.Abs(twelve.FontSize - 12) <= 0.75, "native run uses 12pt Letter.PointSize");
                Assert(Math.Abs(eighteen.FontSize - 18) <= 0.75, "native run uses 18pt Letter.PointSize");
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

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    Assert(body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Any(), "native layout DOCX uses absolute DrawingML anchors");
                    Assert(body.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.WordprocessingShape>().Any(), "native layout DOCX uses DrawingML text boxes");
                    var section = body.Descendants<SectionProperties>().Last();
                    var pageSize = section.GetFirstChild<PageSize>();
                    var margin = section.GetFirstChild<PageMargin>();
                    AssertEqual((UInt32Value)12240U, pageSize.Width, "native layout section width matches PDF page width");
                    AssertEqual((UInt32Value)15840U, pageSize.Height, "native layout section height matches PDF page height");
                    AssertEqual(1080, margin.Top.Value, "native layout top margin is 54pt");
                    AssertEqual(1080, margin.Bottom.Value, "native layout bottom margin is 54pt");
                    AssertEqual(857U, margin.Left.Value, "native layout left margin follows adaptive page margin");
                    AssertEqual(857U, margin.Right.Value, "native layout right margin equals left margin");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeAdaptiveFlowWritesParagraphsWithMarginsAndLists()
        {
            string output = CreateTempDocxPath();
            try
            {
                var runningHeaderRun = BuildPositionedRun("PDF To Word Converter", 70, 760, 150, false);
                runningHeaderRun.FontSize = 18;
                var persianHeadingRun = BuildPositionedRun("\u06AF\u0632\u0627\u0631\u0634", 520, 700, 60, true);
                persianHeadingRun.FontSize = 18;
                var englishHeadingRun = BuildPositionedRun("Overview", 70, 560, 80, false);
                englishHeadingRun.FontSize = 18;
                var pageNumberRun = BuildPositionedRun("7", 345, 24, 10, false);
                pageNumberRun.FontSize = 10;

                var runningHeaderBlock = BuildFlowBlock(
                    1,
                    false,
                    BuildFlowLine(1, false, runningHeaderRun));
                var headingBlock = BuildFlowBlock(
                    2,
                    true,
                    BuildFlowLine(1, true, persianHeadingRun));
                var rtlBlock = BuildFlowBlock(
                    3,
                    true,
                    BuildFlowLine(1, true, BuildPositionedRun("\u0645\u062A\u0646", 360, 652, 45, true), BuildPositionedRun("\u0627\u06CC\u0646", 430, 652, 35, true)),
                    BuildFlowLine(2, true, BuildPositionedRun("\u0622\u0632\u0645\u0627\u06CC\u0634", 360, 628, 80, true), BuildPositionedRun("\u0628\u0631\u0627\u06CC", 450, 628, 50, true)),
                    BuildFlowLine(3, true, BuildPositionedRun("\u062E\u0644\u0627\u0635\u0647", 490, 604, 46, true)));
                var englishHeadingBlock = BuildFlowBlock(
                    4,
                    false,
                    BuildFlowLine(1, false, englishHeadingRun));
                var ltrBlock = BuildFlowBlock(
                    5,
                    false,
                    BuildFlowLine(1, false, BuildPositionedRun("This", 70, 520, 35, false), BuildPositionedRun("paragraph", 150, 520, 80, false)),
                    BuildFlowLine(2, false, BuildPositionedRun("uses", 110, 496, 35, false), BuildPositionedRun("flow", 170, 496, 35, false)));
                var technicalBlock = BuildFlowBlock(
                    6,
                    false,
                    BuildFlowLine(1, false, BuildPositionedRun("API:", 70, 456, 30, false), BuildPositionedRun("OCR", 112, 456, 28, false), BuildPositionedRun("+", 150, 456, 8, false), BuildPositionedRun("PDF/Word", 168, 456, 70, false), BuildPositionedRun("=", 248, 456, 8, false), BuildPositionedRun("DOCX", 266, 456, 42, false)),
                    BuildFlowLine(2, false, BuildPositionedRun("Version", 70, 432, 54, false), BuildPositionedRun("2.0", 136, 432, 24, false), BuildPositionedRun("/", 170, 432, 8, false), BuildPositionedRun("SHA-256", 188, 432, 58, false)));
                var mixedTermsBlock = BuildFlowBlock(
                    7,
                    true,
                    BuildFlowLine(1, true,
                        BuildPositionedRun("English", 230, 392, 46, false),
                        BuildPositionedRun("terms", 286, 392, 36, false),
                        BuildPositionedRun("English", 332, 392, 46, false),
                        BuildPositionedRun("terms", 388, 392, 36, false),
                        BuildPositionedRun("\u0627\u0635\u0637\u0644\u0627\u062D\u0627\u062A", 450, 392, 72, true),
                        BuildPositionedRun("\u062A\u062E\u0646\u06CC\u06A9\u064A", 540, 392, 65, true)),
                    BuildFlowLine(2, true,
                        BuildPositionedRun("\u0634\u064A", 310, 368, 24, true),
                        BuildPositionedRun("\u067E\u0627\u062A\u06D0", 350, 368, 44, true),
                        BuildPositionedRun("LTR", 432, 368, 26, false),
                        BuildPositionedRun("\u0628\u0627\u06CC\u062F", 520, 368, 44, true)));
                var ltrListBlock = BuildFlowBlock(
                    8,
                    false,
                    BuildFlowLine(1, false, BuildPositionedRun("1.", 95, 328, 16, false), BuildPositionedRun("First item wraps across available width", 130, 328, 245, false)),
                    BuildFlowLine(2, false, BuildPositionedRun("*", 145, 304, 10, false), BuildPositionedRun("Second item", 190, 304, 90, false)),
                    BuildFlowLine(3, false, BuildPositionedRun("1", 105, 280, 10, false), BuildPositionedRun("Third item", 130, 280, 75, false)));
                var rtlListBlock = BuildFlowBlock(
                    9,
                    true,
                    BuildFlowLine(1, true, BuildPositionedRun("\u0645\u0648\u0631\u062F \u0627\u0648\u0644 \u0628\u0627 \u0645\u062A\u0646 \u0637\u0648\u0644\u0627\u0646\u06CC", 260, 236, 150, true), BuildPositionedRun("\u2022", 430, 236, 10, true)),
                    BuildFlowLine(2, true, BuildPositionedRun("\u0645\u0648\u0631\u062F \u062F\u0648\u0645", 330, 212, 80, true), BuildPositionedRun("\u2022", 430, 212, 10, true)),
                    BuildFlowLine(3, true, BuildPositionedRun("\u0645\u0648\u0631\u062F \u0633\u0648\u0645", 350, 188, 60, true), BuildPositionedRun("\u2022", 430, 188, 10, true)),
                    BuildFlowLine(4, true, BuildPositionedRun("\u0645\u0648\u0631\u062F \u0686\u0647\u0627\u0631\u0645", 315, 164, 95, true), BuildPositionedRun("\u2022", 430, 164, 10, true)));
                var pageNumberBlock = BuildFlowBlock(
                    10,
                    false,
                    BuildFlowLine(1, false, pageNumberRun));
                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-adaptive-flow-test.pdf",
                    RawPlainText = "PDF To Word Converter\n\u06AF\u0632\u0627\u0631\u0634\n\u0627\u06CC\u0646 \u0645\u062A\u0646 \u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634 \u062E\u0644\u0627\u0635\u0647\nOverview\nThis paragraph uses flow\nAPI: OCR + PDF/Word = DOCX\nVersion 2.0 / SHA-256\n\u062A\u062E\u0646\u06CC\u06A9\u064A \u0627\u0635\u0637\u0644\u0627\u062D\u0627\u062A English terms English terms \u0628\u0627\u06CC\u062F LTR \u067E\u0627\u062A\u06D0 \u0634\u064A\n1. First item wraps across available width\n* Second item\n1 Third item\n\u2022 \u0645\u0648\u0631\u062F \u0627\u0648\u0644 \u0628\u0627 \u0645\u062A\u0646 \u0637\u0648\u0644\u0627\u0646\u06CC\n\u2022 \u0645\u0648\u0631\u062F \u062F\u0648\u0645\n\u2022 \u0645\u0648\u0631\u062F \u0633\u0648\u0645\n\u2022 \u0645\u0648\u0631\u062F \u0686\u0647\u0627\u0631\u0645\n7",
                    PlainText = "PDF To Word Converter\n\u06AF\u0632\u0627\u0631\u0634\n\u0627\u06CC\u0646 \u0645\u062A\u0646 \u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634 \u062E\u0644\u0627\u0635\u0647\nOverview\nThis paragraph uses flow\nAPI: OCR + PDF/Word = DOCX\nVersion 2.0 / SHA-256\n\u062A\u062E\u0646\u06CC\u06A9\u064A \u0627\u0635\u0637\u0644\u0627\u062D\u0627\u062A English terms English terms \u0628\u0627\u06CC\u062F LTR \u067E\u0627\u062A\u06D0 \u0634\u064A\n1. First item wraps across available width\n* Second item\n1 Third item\n\u2022 \u0645\u0648\u0631\u062F \u0627\u0648\u0644 \u0628\u0627 \u0645\u062A\u0646 \u0637\u0648\u0644\u0627\u0646\u06CC\n\u2022 \u0645\u0648\u0631\u062F \u062F\u0648\u0645\n\u2022 \u0645\u0648\u0631\u062F \u0633\u0648\u0645\n\u2022 \u0645\u0648\u0631\u062F \u0686\u0647\u0627\u0631\u0645\n7",
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 700,
                            Height = 800,
                            Blocks = new List<TextBlockModel> { runningHeaderBlock, headingBlock, rtlBlock, englishHeadingBlock, ltrBlock, technicalBlock, mixedTermsBlock, ltrListBlock, rtlListBlock, pageNumberBlock }
                        }
                    }
                };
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

                AssertDocxValidNotEmpty(output, "adaptive native flow DOCX is valid");
                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    AssertEqual(0, body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Count(), "adaptive flow body paragraphs do not use anchors");

                    var section = body.Descendants<SectionProperties>().Last();
                    var margin = section.GetFirstChild<PageMargin>();
                    AssertEqual(1080, margin.Top.Value, "adaptive flow top margin is 54pt");
                    AssertEqual(1080, margin.Bottom.Value, "adaptive flow bottom margin is 54pt");
                    AssertEqual(480U, margin.Footer.Value, "detected page number footer uses 24pt footer distance");
                    Assert(margin.Left.Value > 0U, "adaptive flow left margin is nonzero");
                    AssertEqual(margin.Left.Value, margin.Right.Value, "adaptive flow left and right margins are equal");
                    AssertEqual(980U, margin.Left.Value, "adaptive flow margin is max(42pt, 7% page width)");
                    var pageSize = section.GetFirstChild<PageSize>();
                    int contentWidth = (int)pageSize.Width.Value - (int)margin.Left.Value - (int)margin.Right.Value;
                    var pageNumberType = section.GetFirstChild<PageNumberType>();
                    Assert(pageNumberType != null && pageNumberType.Start != null && pageNumberType.Start.Value == 7, "detected first page number starts Word PAGE field at 7");

                    var directParagraphs = body.Elements<Paragraph>().ToList();
                    var allParagraphs = body.Descendants<Paragraph>().ToList();
                    var paragraphs = directParagraphs.Where(p => !string.IsNullOrWhiteSpace(p.InnerText)).ToList();
                    AssertNoNegativeParagraphIndents(allParagraphs);
                    AssertParagraphBoundsInsideMargins(allParagraphs, contentWidth);
                    Assert(paragraphs.All(p => p.ParagraphProperties == null || p.ParagraphProperties.GetFirstChild<SectionProperties>() == null), "section properties are never attached to content paragraphs");
                    Assert(body.ChildElements.Last() is SectionProperties, "single-page flow document ends with body-level sectPr");
                    AssertEqual(1, body.Elements<SectionProperties>().Count(), "single-page flow document has one body-level sectPr");
                    AssertEqual(0, directParagraphs.Count(p => p.ParagraphProperties != null && p.ParagraphProperties.GetFirstChild<SectionProperties>() != null), "single-page flow document has no paragraph section break");
                    Assert(!string.IsNullOrWhiteSpace(directParagraphs.Last().InnerText), "last paragraph before body-level sectPr contains content");
                    AssertSequence(
                        new[]
                        {
                            "PDF To Word Converter",
                            "\u06AF\u0632\u0627\u0631\u0634",
                            "\u0627\u06CC\u0646 \u0645\u062A\u0646 \u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634",
                            "\u062E\u0644\u0627\u0635\u0647",
                            "Overview",
                            "This paragraph uses flow",
                            "API: OCR + PDF/Word = DOCX Version 2.0/SHA-256",
                            "\u062A\u062E\u0646\u06CC\u06A9\u064A \u0627\u0635\u0637\u0644\u0627\u062D\u0627\u062A English terms English terms \u0628\u0627\u06CC\u062F LTR \u067E\u0627\u062A\u06D0 \u0634\u064A"
                        },
                        paragraphs.Select(p => p.InnerText),
                        "adaptive flow preserves page paragraph order and mixed English text");

                    var runningHeaderProperties = paragraphs[0].ParagraphProperties;
                    AssertEqual(JustificationValues.Start, runningHeaderProperties.GetFirstChild<Justification>().Val.Value, "running header near page top uses start alignment");
                    Assert(runningHeaderProperties.GetFirstChild<KeepNext>() == null, "running header near page top does not get heading KeepNext");
                    Assert(runningHeaderProperties.GetFirstChild<SpacingBetweenLines>().Before.Value == "0", "running header near page top keeps normal spacing");

                    var headingProperties = paragraphs[1].ParagraphProperties;
                    Assert(headingProperties.GetFirstChild<BiDi>() != null, "RTL heading uses BiDi");
                    AssertEqual(JustificationValues.Start, headingProperties.GetFirstChild<Justification>().Val.Value, "RTL heading uses start alignment");
                    AssertFlowFrameIndent(headingProperties.GetFirstChild<Indentation>(), "RTL heading");
                    AssertEqual("160", headingProperties.GetFirstChild<SpacingBetweenLines>().Before.Value, "source-size heading has 160 twip before spacing");
                    AssertEqual("120", headingProperties.GetFirstChild<SpacingBetweenLines>().After.Value, "source-size heading has normal after spacing");
                    Assert(headingProperties.GetFirstChild<KeepNext>() != null, "source-size heading uses KeepNext");
                    Assert(headingProperties.GetFirstChild<KeepLines>() != null, "source-size heading uses KeepLines");
                    AssertEqual("36", paragraphs[1].Descendants<FontSize>().First().Val.Value, "18pt Persian heading remains 18pt");

                    var rtlProperties = paragraphs[2].ParagraphProperties;
                    Assert(rtlProperties.GetFirstChild<BiDi>() != null, "RTL flow body uses BiDi");
                    AssertEqual(JustificationValues.Both, rtlProperties.GetFirstChild<Justification>().Val.Value, "RTL prose main source lines remain justified");
                    AssertFlowFrameIndent(rtlProperties.GetFirstChild<Indentation>(), "RTL flow body");
                    AssertEqual("24", paragraphs[2].Descendants<FontSize>().First().Val.Value, "12pt RTL body remains 12pt");

                    var rtlContinuationProperties = paragraphs[3].ParagraphProperties;
                    Assert(rtlContinuationProperties.GetFirstChild<BiDi>() != null, "short final RTL source line keeps BiDi");
                    AssertEqual(JustificationValues.Start, rtlContinuationProperties.GetFirstChild<Justification>().Val.Value, "short final RTL source line uses start alignment");
                    AssertEqual("0", rtlContinuationProperties.GetFirstChild<SpacingBetweenLines>().Before.Value, "continuation paragraph has zero before spacing");
                    AssertFlowFrameIndent(rtlContinuationProperties.GetFirstChild<Indentation>(), "short final RTL continuation");

                    var englishHeadingProperties = paragraphs[4].ParagraphProperties;
                    Assert(englishHeadingProperties.GetFirstChild<BiDi>() == null, "English heading stays LTR");
                    AssertEqual(JustificationValues.Start, englishHeadingProperties.GetFirstChild<Justification>().Val.Value, "English heading uses start alignment");
                    AssertFlowFrameIndent(englishHeadingProperties.GetFirstChild<Indentation>(), "English heading");
                    Assert(englishHeadingProperties.GetFirstChild<KeepNext>() != null, "English source-size heading uses KeepNext");
                    AssertEqual("36", paragraphs[4].Descendants<FontSize>().First().Val.Value, "18pt English heading remains 18pt");

                    var ltrProperties = paragraphs[5].ParagraphProperties;
                    Assert(ltrProperties.GetFirstChild<BiDi>() == null, "LTR flow body stays LTR");
                    AssertEqual(JustificationValues.Both, ltrProperties.GetFirstChild<Justification>().Val.Value, "LTR flow body uses justified alignment");
                    AssertFlowFrameIndent(ltrProperties.GetFirstChild<Indentation>(), "LTR flow body");
                    AssertEqual("24", paragraphs[5].Descendants<FontSize>().First().Val.Value, "12pt LTR body remains 12pt");

                    var technicalProperties = paragraphs[6].ParagraphProperties;
                    Assert(technicalProperties.GetFirstChild<BiDi>() == null, "technical English paragraph stays LTR");
                    AssertEqual(JustificationValues.Start, technicalProperties.GetFirstChild<Justification>().Val.Value, "technical English paragraph uses start alignment");
                    AssertFlowFrameIndent(technicalProperties.GetFirstChild<Indentation>(), "technical English paragraph");

                    var mixedProperties = paragraphs[7].ParagraphProperties;
                    Assert(mixedProperties.GetFirstChild<BiDi>() != null, "mixed Pashto/English paragraph uses BiDi");
                    AssertEqual(JustificationValues.Start, mixedProperties.GetFirstChild<Justification>().Val.Value, "mixed RTL/LTR terms use start alignment instead of stretched justification");
                    AssertFlowFrameIndent(mixedProperties.GetFirstChild<Indentation>(), "mixed paragraph");
                    Assert(paragraphs[7].InnerText.Contains("English terms English terms"), "mixed English terms remain in LTR order");
                    Assert(paragraphs[7].InnerText.Contains("LTR"), "LTR acronym remains readable inside mixed paragraph");

                    var listTables = body.Elements<Table>().ToList();
                    AssertEqual(7, listTables.Count, "seven flow list rows are written as fixed tables");
                    foreach (var table in listTables)
                        AssertFlowListTable(table, contentWidth);
                    AssertFlowListCellOrder(listTables[0], "1.\u00A0", "First item wraps across available width", false);
                    AssertFlowListCellOrder(listTables[2], "1\u00A0", "Third item", false);
                    AssertFlowListCellOrder(listTables[3], "\u2022\u00A0", "\u0645\u0648\u0631\u062F \u0627\u0648\u0644 \u0628\u0627 \u0645\u062A\u0646 \u0637\u0648\u0644\u0627\u0646\u06CC", true);
                    AssertFlowListCellOrder(listTables[6], "\u2022\u00A0", "\u0645\u0648\u0631\u062F \u0686\u0647\u0627\u0631\u0645", true);

                    var footerPart = doc.MainDocumentPart.FooterParts.Single();
                    var footerParagraph = footerPart.Footer.Elements<Paragraph>().Single();
                    AssertEqual(JustificationValues.Center, footerParagraph.ParagraphProperties.GetFirstChild<Justification>().Val.Value, "detected page number writes centered footer");
                    Assert(footerPart.Footer.Descendants<SimpleField>().Any(f => (f.Instruction == null ? "" : f.Instruction.Value).Contains("PAGE")), "footer uses a PAGE field");
                    AssertEqual("20", footerPart.Footer.Descendants<FontSize>().First().Val.Value, "footer page number uses 10pt text");
                    AssertEqual("7", footerPart.Footer.InnerText, "detected page number appears only in footer cache text");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeFlowListsPreserveTextRunSpaces()
        {
            string output = CreateTempDocxPath();
            string intro = "\u0645\u0642\u062F\u0645\u0647";
            string importance = "\u0627\u0647\u0645\u06CC\u062A \u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u062F\u0631 \u0622\u0645\u0648\u0632\u0634";
            string access = "\u062F\u0633\u062A\u0631\u0633\u06CC \u0633\u0631\u06CC\u0639\u062A\u0631 \u0628\u0647 \u0645\u0646\u0627\u0628\u0639 \u0622\u0645\u0648\u0632\u0634\u06CC \u0648 \u0627\u0633\u0646\u0627\u062F \u0642\u0627\u0628\u0644 \u0648\u06CC\u0631\u0627\u06CC\u0634.";
            string mixed = "Mixed AI and OCR text";
            try
            {
                var listBlock = BuildFlowBlock(
                    1,
                    true,
                    BuildFlowLine(1, true,
                        BuildPositionedRun("1", 560, 680, 10, true),
                        BuildPositionedRun(intro, 490, 680, 58, true)),
                    BuildFlowLine(2, true,
                        BuildPositionedRun("2", 560, 656, 10, true),
                        BuildPositionedRun("\u0627\u0647\u0645\u06CC\u062A", 500, 656, 45, true),
                        BuildPositionedRun("\u0647\u0648\u0634", 450, 656, 35, true),
                        BuildPositionedRun("\u0645\u0635\u0646\u0648\u0639\u06CC", 370, 656, 65, true),
                        BuildPositionedRun("\u062F\u0631", 340, 656, 22, true),
                        BuildPositionedRun("\u0622\u0645\u0648\u0632\u0634", 280, 656, 52, true)),
                    BuildFlowLine(3, true,
                        BuildPositionedRun("\u2022", 560, 632, 10, true),
                        BuildPositionedRun("\u062F\u0633\u062A\u0631\u0633\u06CC", 500, 632, 58, true),
                        BuildPositionedRun("\u0633\u0631\u06CC\u0639\u062A\u0631", 430, 632, 58, true),
                        BuildPositionedRun("\u0628\u0647", 400, 632, 20, true),
                        BuildPositionedRun("\u0645\u0646\u0627\u0628\u0639", 350, 632, 42, true),
                        BuildPositionedRun("\u0622\u0645\u0648\u0632\u0634\u06CC", 290, 632, 52, true),
                        BuildPositionedRun("\u0648", 270, 632, 12, true),
                        BuildPositionedRun("\u0627\u0633\u0646\u0627\u062F", 225, 632, 38, true),
                        BuildPositionedRun("\u0642\u0627\u0628\u0644", 180, 632, 36, true),
                        BuildPositionedRun("\u0648\u06CC\u0631\u0627\u06CC\u0634.", 120, 632, 52, true)),
                    BuildFlowLine(4, false,
                        BuildPositionedRun("\u2022", 80, 608, 10, false),
                        BuildPositionedRun("Mixed", 120, 608, 42, false),
                        BuildPositionedRun("AI", 178, 608, 18, false),
                        BuildPositionedRun("and", 214, 608, 28, false),
                        BuildPositionedRun("OCR", 260, 608, 32, false),
                        BuildPositionedRun("text", 310, 608, 34, false)));
                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-flow-list-spacing-test.pdf",
                    RawPlainText = "1 " + intro + "\n2 " + importance + "\n\u2022 " + access + "\n\u2022 " + mixed,
                    PlainText = "1 " + intro + "\n2 " + importance + "\n\u2022 " + access + "\n\u2022 " + mixed,
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 700,
                            Height = 800,
                            Blocks = new List<TextBlockModel> { listBlock }
                        }
                    }
                };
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

                AssertDocxValidNotEmpty(output, "native flow list spacing DOCX is valid");
                string extracted = ReadDocxText(output);
                Assert(extracted.Contains(intro), "numbered RTL list keeps single-word text");
                Assert(extracted.Contains(importance), "numbered RTL list preserves every Persian word boundary");
                Assert(extracted.Contains(access), "RTL bullet list preserves every Persian word boundary");
                Assert(extracted.Contains(mixed), "LTR mixed bullet list preserves English word boundaries");
                Assert(!extracted.Contains("\u0627\u0647\u0645\u06CC\u062A\u0647\u0648\u0634"), "importance and hoosh are not collapsed");
                Assert(!extracted.Contains("\u0647\u0648\u0634\u0645\u0635\u0646\u0648\u0639\u06CC"), "hoosh and artificial are not collapsed");
                Assert(!extracted.Contains("MixedAI"), "mixed English words are not collapsed");
                Assert(!extracted.Contains("AIand"), "AI and conjunction are not collapsed");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var tables = doc.MainDocumentPart.Document.Body.Elements<Table>().ToList();
                    AssertEqual(4, tables.Count, "four flow list rows are written as tables");
                    AssertFlowListCellOrder(tables[0], "1\u00A0", intro, true);
                    AssertFlowListCellOrder(tables[1], "2\u00A0", importance, true);
                    AssertFlowListCellOrder(tables[2], "\u2022\u00A0", access, true);
                    AssertFlowListCellOrder(tables[3], "\u2022\u00A0", mixed, false);
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeAbsoluteWriterUsesOneBoxPerLine()
        {
            string output = CreateTempDocxPath();
            string rtlPhrase = "\u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u062F\u0631 \u0622\u0645\u0648\u0632\u0634";
            string reversed = new string(rtlPhrase.Reverse().ToArray());
            try
            {
                var rtlRuns = new List<TextRunModel>
                {
                    BuildPositionedRun("\u0622\u0645\u0648\u0632\u0634", 140, 680, 70, true),
                    BuildPositionedRun("\u062F\u0631", 220, 680, 30, true),
                    BuildPositionedRun("\u0645\u0635\u0646\u0648\u0639\u06CC", 270, 680, 80, true),
                    BuildPositionedRun("\u0647\u0648\u0634", 360, 680, 45, true)
                };
                var ltrRuns = new List<TextRunModel>
                {
                    BuildPositionedRun("Word", 300, 640, 50, false),
                    BuildPositionedRun("PDF", 235, 640, 35, false),
                    BuildPositionedRun("OCR", 180, 640, 35, false),
                    BuildPositionedRun("AI", 120, 640, 25, false)
                };
                var mixedPdfRuns = new List<TextRunModel>
                {
                    BuildPositionedRun("Converter", 280, 600, 80, false),
                    BuildPositionedRun("Word", 210, 600, 45, false),
                    BuildPositionedRun("To", 170, 600, 20, false),
                    BuildPositionedRun("PDF", 120, 600, 35, false),
                    BuildPositionedRun("\u062F\u0631", 430, 600, 30, true)
                };
                var mixedOcrRuns = new List<TextRunModel>
                {
                    BuildPositionedRun("Recognition", 310, 560, 100, false),
                    BuildPositionedRun("Character", 200, 560, 80, false),
                    BuildPositionedRun("Optical", 120, 560, 60, false),
                    BuildPositionedRun("\u0645\u062A\u0646", 460, 560, 40, true)
                };
                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-absolute-order-test.pdf",
                    RawPlainText = rtlPhrase + "\nAI OCR PDF Word\n\u062F\u0631 PDF To Word Converter\n\u0645\u062A\u0646 Optical Character Recognition",
                    PlainText = rtlPhrase + "\nAI OCR PDF Word\n\u062F\u0631 PDF To Word Converter\n\u0645\u062A\u0646 Optical Character Recognition",
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 612,
                            Height = 792,
                            Blocks = new List<TextBlockModel>
                            {
                                BuildPositionedBlock(1, true, rtlRuns),
                                BuildPositionedBlock(2, false, ltrRuns),
                                BuildPositionedBlock(3, true, mixedPdfRuns),
                                BuildPositionedBlock(4, true, mixedOcrRuns)
                            }
                        }
                    }
                };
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

                AssertDocxValidNotEmpty(output, "absolute writer run-order DOCX is valid");

                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var drawings = body.Descendants<Drawing>().ToList();
                    AssertEqual(4, drawings.Count, "absolute writer keeps one anchored DrawingML text box per line");
                    AssertEqual(4, body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Count(), "absolute writer preserves one DrawingML anchor per line");
                    AssertEqual(4, body.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.WordprocessingShape>().Count(), "absolute writer preserves one OpenXML text box per line");

                    var positioned = drawings
                        .Select(d => new
                        {
                            Text = string.Concat(d.Descendants<Text>().Select(t => t.Text)),
                            Parts = d.Descendants<Text>().Select(t => t.Text).ToList(),
                            X = ReadDrawingAnchorX(d),
                            Width = ReadDrawingExtentWidth(d)
                        })
                        .ToList();

                    var rtl = positioned[0];
                    var ltr = positioned[1];
                    var mixedPdf = positioned[2];
                    var mixedOcr = positioned[3];
                    AssertEqual(rtlPhrase, rtl.Text, "RTL absolute writer emits logical Persian/Dari text");
                    Assert(!rtl.Text.Contains(reversed), "RTL absolute writer never reverses the final text string");
                    AssertSequence(
                        new[] { "\u0647\u0648\u0634", " ", "\u0645\u0635\u0646\u0648\u0639\u06CC", " ", "\u062F\u0631", " ", "\u0622\u0645\u0648\u0632\u0634" },
                        rtl.Parts,
                        "RTL line paragraph orders runs by descending X and inserts geometric spaces");
                    AssertEqual(ExpectedEmu(140), rtl.X, "RTL line anchor uses line X");
                    AssertEqual(ExpectedEmu(265), rtl.Width, "RTL line anchor uses line width");
                    Assert(drawings[0].Descendants<Paragraph>().First().ParagraphProperties.GetFirstChild<BiDi>() != null, "RTL line paragraph is BiDi");

                    AssertEqual("AI OCR PDF Word", ltr.Text, "LTR absolute writer emits logical English text");
                    AssertSequence(new[] { "AI", " ", "OCR", " ", "PDF", " ", "Word" }, ltr.Parts, "LTR line paragraph orders runs by ascending X and inserts geometric spaces");
                    AssertEqual(ExpectedEmu(120), ltr.X, "LTR line anchor uses line X");
                    AssertEqual(ExpectedEmu(230), ltr.Width, "LTR line anchor uses line width");
                    Assert(!drawings[1].Descendants<Run>().Any(r => r.InnerText.Trim().Length > 0 && r.Descendants<RightToLeftText>().Any()), "Latin runs stay LTR");

                    AssertEqual("\u062F\u0631 PDF To Word Converter", mixedPdf.Text, "RTL line keeps PDF To Word Converter readable inside an LTR group");
                    AssertSequence(new[] { "\u062F\u0631", " ", "PDF", " ", "To", " ", "Word", " ", "Converter" }, mixedPdf.Parts, "RTL line orders direction groups right-to-left but keeps PDF group ascending");
                    Assert(drawings[2].Descendants<Paragraph>().First().ParagraphProperties.GetFirstChild<BiDi>() != null, "mixed PDF line paragraph is BiDi");
                    Assert(!drawings[2].Descendants<Run>().Any(r => (r.InnerText.Contains("PDF") || r.InnerText.Contains("To") || r.InnerText.Contains("Word") || r.InnerText.Contains("Converter")) && r.Descendants<RightToLeftText>().Any()), "PDF To Word Converter runs stay LTR in RTL line");

                    AssertEqual("\u0645\u062A\u0646 Optical Character Recognition", mixedOcr.Text, "RTL line keeps Optical Character Recognition readable inside an LTR group");
                    AssertSequence(new[] { "\u0645\u062A\u0646", " ", "Optical", " ", "Character", " ", "Recognition" }, mixedOcr.Parts, "RTL line orders direction groups right-to-left but keeps OCR phrase ascending");
                    Assert(drawings[3].Descendants<Paragraph>().First().ParagraphProperties.GetFirstChild<BiDi>() != null, "mixed OCR line paragraph is BiDi");
                    Assert(!drawings[3].Descendants<Run>().Any(r => (r.InnerText.Contains("Optical") || r.InnerText.Contains("Character") || r.InnerText.Contains("Recognition")) && r.Descendants<RightToLeftText>().Any()), "Optical Character Recognition runs stay LTR in RTL line");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeAbsoluteWriterAddsWordSpacesAndScalesLongLines()
        {
            string output = CreateTempDocxPath();
            try
            {
                var darAmozesh = new List<TextRunModel>
                {
                    BuildPositionedRun("\u0622\u0645\u0648\u0632\u0634", 100, 320, 50, true),
                    BuildPositionedRun("\u062F\u0631", 150, 320, 20, true)
                };
                var barayeAzmayesh = new List<TextRunModel>
                {
                    BuildPositionedRun("\u0622\u0632\u0645\u0627\u06CC\u0634", 100, 280, 60, true),
                    BuildPositionedRun("\u0628\u0631\u0627\u06CC", 160, 280, 40, true)
                };
                var mawadAmozeshi = new List<TextRunModel>
                {
                    BuildPositionedRun("\u0622\u0645\u0648\u0632\u0634\u06CC", 100, 240, 60, true),
                    BuildPositionedRun("\u0645\u0648\u0627\u062F", 160, 240, 45, true)
                };
                var longRuns = new List<TextRunModel>
                {
                    BuildPositionedRun("Native", 40, 190, 16, false),
                    BuildPositionedRun("absolute", 56, 190, 16, false),
                    BuildPositionedRun("coordinate", 72, 190, 16, false),
                    BuildPositionedRun("text", 88, 190, 16, false),
                    BuildPositionedRun("stays", 104, 190, 16, false)
                };
                foreach (var run in longRuns)
                {
                    run.FontSize = 16;
                    run.Height = 14;
                }

                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-line-spacing-test.pdf",
                    RawPlainText = "\u062F\u0631 \u0622\u0645\u0648\u0632\u0634\n\u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634\n\u0645\u0648\u0627\u062F \u0622\u0645\u0648\u0632\u0634\u06CC\nNative absolute coordinate text stays",
                    PlainText = "\u062F\u0631 \u0622\u0645\u0648\u0632\u0634\n\u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634\n\u0645\u0648\u0627\u062F \u0622\u0645\u0648\u0632\u0634\u06CC\nNative absolute coordinate text stays",
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 300,
                            Height = 400,
                            Blocks = new List<TextBlockModel>
                            {
                                BuildPositionedBlock(1, true, darAmozesh),
                                BuildPositionedBlock(2, true, barayeAzmayesh),
                                BuildPositionedBlock(3, true, mawadAmozeshi),
                                BuildPositionedBlock(4, false, longRuns)
                            }
                        }
                    }
                };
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

                AssertDocxValidNotEmpty(output, "native absolute writer spacing and scaling output is valid");
                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var drawings = body.Descendants<Drawing>().ToList();
                    AssertEqual(4, drawings.Count, "spacing test keeps one textbox per line");

                    AssertEqual("\u062F\u0631 \u0622\u0645\u0648\u0632\u0634", string.Concat(drawings[0].Descendants<Text>().Select(t => t.Text)), "adjacent RTL words get a space: در آموزش");
                    AssertEqual("\u0628\u0631\u0627\u06CC \u0622\u0632\u0645\u0627\u06CC\u0634", string.Concat(drawings[1].Descendants<Text>().Select(t => t.Text)), "adjacent RTL words get a space: برای آزمایش");
                    AssertEqual("\u0645\u0648\u0627\u062F \u0622\u0645\u0648\u0632\u0634\u06CC", string.Concat(drawings[2].Descendants<Text>().Select(t => t.Text)), "adjacent RTL words get a space: مواد آموزشی");

                    var longDrawing = drawings[3];
                    AssertEqual("Native absolute coordinate text stays", string.Concat(longDrawing.Descendants<Text>().Select(t => t.Text)), "long line remains readable with inserted spaces");
                    long x = ReadDrawingAnchorX(longDrawing);
                    long y = ReadDrawingAnchorY(longDrawing);
                    long width = ReadDrawingExtentWidth(longDrawing);
                    long height = ReadDrawingExtentHeight(longDrawing);
                    Assert(x + width <= ExpectedEmu(300), "long line textbox stays inside page width");
                    Assert(y + height <= ExpectedEmu(400), "long line textbox stays inside page height");

                    var bodyProperties = longDrawing.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBodyProperties>().First();
                    AssertEqual(DocumentFormat.OpenXml.Drawing.TextHorizontalOverflowValues.Clip, bodyProperties.HorizontalOverflow.Value, "long line text is clipped horizontally instead of overflowing");
                    AssertEqual(DocumentFormat.OpenXml.Drawing.TextVerticalOverflowValues.Clip, bodyProperties.VerticalOverflow.Value, "long line text is clipped vertically instead of overflowing");
                    AssertEqual(DocumentFormat.OpenXml.Drawing.TextWrappingValues.None, bodyProperties.Wrap.Value, "long line text does not wrap");

                    var fontSizes = longDrawing.Descendants<Run>()
                        .Where(r => !string.IsNullOrWhiteSpace(r.InnerText))
                        .Select(r => int.Parse(r.RunProperties.GetFirstChild<FontSize>().Val.Value, System.Globalization.CultureInfo.InvariantCulture))
                        .ToList();
                    Assert(fontSizes.Count >= 5, "long line has multiple scaled runs");
                    Assert(fontSizes.All(s => s == fontSizes[0]), "long line scales all runs uniformly");
                    Assert(fontSizes[0] < 32, "long line font is scaled down from 16pt");
                }
            }
            finally
            {
                TryDelete(output);
            }
        }

        private static void TestNativeAbsoluteWriterStripsSubsetFontAndAvoids16PtClipping()
        {
            string output = CreateTempDocxPath();
            try
            {
                var run = BuildPositionedRun("No clipped 16pt text", 144, 620, 220, false);
                run.FontName = "ABCDEF+Arial";
                run.FontSize = 16;
                run.Height = 10;
                var layout = new NativePdfLayoutResult
                {
                    SourceFilePath = "manual-absolute-height-test.pdf",
                    RawPlainText = run.Text,
                    PlainText = run.Text,
                    Pages = new List<PageModel>
                    {
                        new PageModel
                        {
                            PageNumber = 1,
                            Width = 612,
                            Height = 792,
                            Blocks = new List<TextBlockModel>
                            {
                                BuildPositionedBlock(1, false, new List<TextRunModel> { run })
                            }
                        }
                    }
                };
                var plan = new ResolvedConversionPlan
                {
                    UseNativeText = true,
                    UseOcr = false,
                    IsRightToLeft = false,
                    RtlLanguage = RtlLanguage.English
                };

                new DocxLayoutWriter().SaveAsync(layout, output, plan, true, null, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                AssertDocxValidNotEmpty(output, "native absolute writer 16pt output is valid");
                using (var doc = WordprocessingDocument.Open(output, false))
                {
                    var drawing = doc.MainDocumentPart.Document.Body.Descendants<Drawing>().Single();
                    long height = ReadDrawingExtentHeight(drawing);
                    long y = ReadDrawingAnchorY(drawing);
                    Assert(height >= ExpectedEmu(16 * 1.6 + 2), "16pt absolute text box has enough height plus padding");
                    AssertEqual(ExpectedEmu(792 - 620 - (16 * 1.6 + 2)), y, "expanded text box preserves original PDF baseline");

                    var fonts = drawing.Descendants<RunFonts>().First();
                    AssertEqual("Arial", fonts.Ascii.Value, "PDF subset font prefix is stripped from Ascii font");
                    AssertEqual("Arial", fonts.HighAnsi.Value, "PDF subset font prefix is stripped from HighAnsi font");
                    AssertEqual("Arial", fonts.ComplexScript.Value, "PDF subset font prefix is stripped from complex-script font");
                }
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

            vm.ClearPagesCommand.Execute(null);
            AssertSequence(new int[0], vm.GetCheckedPageNumbersForSplit(), "Clear Selection unchecks all thumbnails");

            vm.SelectAllPagesCommand.Execute(null);
            AssertSequence(new[] { 1, 2, 3, 4, 5 }, vm.GetCheckedPageNumbersForSplit(), "Select All checks all thumbnails");
        }

        private static void TestExtractSelectedPagesNoSelectionValidation()
        {
            string input = CreatePdfWithMarkedPages(2);
            try
            {
                var vm = CreateSplitViewModel(input, Path.Combine(Path.GetTempPath(), "unused-" + Guid.NewGuid().ToString("N") + ".pdf"));
                AddSelectionThumbs(vm, 2, new int[0]);

                vm.ExtractSelectedPagesAsync().GetAwaiter().GetResult();

                Assert(vm.StatusMessage.Contains("No pages selected."), "no selected pages shows clear validation message");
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
                Assert(vm.ConversionLog.Contains("SplitMode=SelectedPages"), "selected page extraction logs split mode");
                Assert(vm.ConversionLog.Contains("SplitInput=thumbnail-checkboxes"), "selected page extraction logs input source");
                Assert(vm.ConversionLog.Contains("SplitNormalizedInput=1,3,5"), "selected page extraction logs normalized selection");
                Assert(vm.ConversionLog.Contains("SplitSelectedPages=1,3,5"), "selected page extraction logs checked pages");
                Assert(vm.ConversionLog.Contains("SplitOutputPages=3"), "selected page extraction logs output page count");
                Assert(vm.ConversionLog.Contains("SplitOutputFile=" + output), "selected page extraction logs output file");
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
                vm.PageRange = "\u06F2\u2013\u06F4";

                vm.SplitRangeAsync().GetAwaiter().GetResult();

                AssertPdfPageMarkers(output, new[] { 2, 3, 4 }, "manual page range split remains independent of checked thumbnails");
                Assert(vm.ConversionLog.Contains("SplitMode=PageRange"), "manual page range split logs split mode");
                Assert(vm.ConversionLog.Contains("SplitInput=\u06F2\u2013\u06F4"), "manual page range split logs original input");
                Assert(vm.ConversionLog.Contains("SplitNormalizedInput=2-4"), "manual page range split logs normalized input");
                Assert(vm.ConversionLog.Contains("SplitSelectedPages=2-4"), "manual page range split logs parsed pages");
                Assert(vm.ConversionLog.Contains("SplitOutputPages=3"), "manual page range split logs output page count");
                Assert(vm.ConversionLog.Contains("SplitOutputFile=" + output), "manual page range split logs output file");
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

        private static TextLineModel BuildCoordinateTextLine(int lineNumber, string text, double x, double y, double width)
        {
            string value = text ?? "";
            bool rtl = RtlTextService.IsDominantRtl(value);
            return new TextLineModel
            {
                LineNumber = lineNumber,
                X = x,
                Y = y,
                Width = width,
                Height = 14,
                IsRightToLeft = rtl,
                Runs = new List<TextRunModel>
                {
                    new TextRunModel
                    {
                        RawText = value,
                        Text = value,
                        X = x,
                        Y = y,
                        Width = width,
                        Height = 14,
                        FontName = "Arial",
                        FontSize = 12,
                        IsRightToLeft = rtl
                    }
                }
            };
        }

        private static NativePdfLayoutResult BuildManySparseCandidateTables(int candidateCount, out string fallbackText)
        {
            var pages = new List<PageModel>();
            var fallbackPages = new List<string>();
            int tableIndex = 0;
            int lineNumber = 1;
            int pageNumber = 1;
            while (tableIndex < candidateCount)
            {
                var lines = new List<TextLineModel>();
                var pageText = new List<string>();
                for (int tableOnPage = 0; tableOnPage < 4 && tableIndex < candidateCount; tableOnPage++, tableIndex++)
                {
                    double baseY = 720 - (tableOnPage * 150);
                    string prefix = "S" + tableIndex.ToString("00", System.Globalization.CultureInfo.InvariantCulture);
                    string[][] rows =
                    {
                        new[] { prefix + "A1", prefix + "A2", prefix + "A3" },
                        new[] { prefix + "B1", null, prefix + "B3" },
                        new[] { prefix + "C1", prefix + "C2", prefix + "C3" }
                    };

                    for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++)
                    {
                        for (int columnIndex = 0; columnIndex < rows[rowIndex].Length; columnIndex++)
                        {
                            string value = rows[rowIndex][columnIndex];
                            if (string.IsNullOrWhiteSpace(value))
                                continue;

                            double x = 72 + (columnIndex * 120);
                            double y = baseY - (rowIndex * 24);
                            lines.Add(BuildCoordinateTextLine(lineNumber++, value, x, y, 90));
                            pageText.Add(value);
                        }
                    }
                }

                fallbackPages.Add("--- Page " + pageNumber + " ---\n" + string.Join("\n", pageText));
                pages.Add(new PageModel
                {
                    PageNumber = pageNumber,
                    Width = 612,
                    Height = 792,
                    Blocks = new List<TextBlockModel>
                    {
                        new TextBlockModel
                        {
                            BlockNumber = 1,
                            X = 72,
                            Y = 90,
                            Width = 420,
                            Height = 650,
                            IsRightToLeft = false,
                            RtlLanguage = RtlLanguage.English,
                            Lines = lines
                        }
                    }
                });
                pageNumber++;
            }

            fallbackText = string.Join("\n", fallbackPages);
            string plainText = string.Join("\n", pages.SelectMany(p => p.Blocks).SelectMany(b => b.Lines).Select(l => l.Text));
            return new NativePdfLayoutResult
            {
                SourceFilePath = "synthetic-many-sparse-candidates.pdf",
                RawPlainText = plainText,
                PlainText = plainText,
                Pages = pages
            };
        }

        private static NativePdfLayoutResult BuildIndentedProseLayout(out string fallbackText)
        {
            string[] left =
            {
                "This introductory explanation is deliberately long and reads like a continuous prose paragraph with many words.",
                "Another long explanatory line continues the same idea in sentence form rather than tabular form.",
                "A final long narrative line keeps flowing as prose and should not be treated as structured data."
            };
            string[] right =
            {
                "The side note is also long enough to look like wrapped narrative text instead of a compact table cell.",
                "This continuation contains many descriptive words and no repeated compact row structure.",
                "The closing continuation remains natural prose with multiple words and sentence rhythm."
            };

            var lines = new List<TextLineModel>();
            var fallbackLines = new List<string>();
            int lineNumber = 1;
            for (int rowIndex = 0; rowIndex < left.Length; rowIndex++)
            {
                double y = 700 - (rowIndex * 24);
                lines.Add(BuildCoordinateTextLine(lineNumber++, left[rowIndex], 72, y, 240));
                lines.Add(BuildCoordinateTextLine(lineNumber++, right[rowIndex], 330, y, 230));
                fallbackLines.Add(left[rowIndex]);
                fallbackLines.Add(right[rowIndex]);
            }

            fallbackText = string.Join("\n", fallbackLines);
            return new NativePdfLayoutResult
            {
                SourceFilePath = "synthetic-indented-prose.pdf",
                RawPlainText = fallbackText,
                PlainText = fallbackText,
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
                                Y = 650,
                                Width = 500,
                                Height = 90,
                                IsRightToLeft = false,
                                RtlLanguage = RtlLanguage.English,
                                Lines = lines
                            }
                        }
                    }
                }
            };
        }

        private static NativePdfLayoutResult BuildCoordinateTableLayout(IEnumerable<IEnumerable<string>> rows)
        {
            var safeRows = (rows ?? Enumerable.Empty<IEnumerable<string>>())
                .Select(row => (row ?? Enumerable.Empty<string>()).ToArray())
                .ToArray();
            return BuildCoordinateTableLayoutWithRawText(safeRows, safeRows);
        }

        private static NativePdfLayoutResult BuildCoordinateTableLayoutWithRawText(string[][] safeRows, string[][] rawRows)
        {
            var lines = new List<TextLineModel>();
            int lineNumber = 1;
            int rowIndex = 0;
            foreach (var row in safeRows ?? new string[0][])
            {
                int columnIndex = 0;
                foreach (string value in row)
                {
                    string text = value ?? "";
                    string rawText = rawRows != null &&
                                     rowIndex < rawRows.Length &&
                                     rawRows[rowIndex] != null &&
                                     columnIndex < rawRows[rowIndex].Length
                        ? rawRows[rowIndex][columnIndex] ?? ""
                        : text;
                    bool rtl = RtlTextService.IsDominantRtl(text);
                    double x = 72 + (columnIndex * 140);
                    double y = 700 - (rowIndex * 24);
                    lines.Add(new TextLineModel
                    {
                        LineNumber = lineNumber++,
                        X = x,
                        Y = y,
                        Width = 110,
                        Height = 14,
                        IsRightToLeft = rtl,
                        Runs = new List<TextRunModel>
                        {
                            new TextRunModel
                            {
                                RawText = rawText,
                                Text = text,
                                X = x,
                                Y = y,
                                Width = 110,
                                Height = 14,
                                FontName = "Arial",
                                FontSize = 12,
                                IsRightToLeft = rtl
                            }
                        }
                    });
                    columnIndex++;
                }
                rowIndex++;
            }

            string plainText = string.Join("\n", lines.Select(x => x.Text));
            return new NativePdfLayoutResult
            {
                SourceFilePath = "synthetic-coordinate-table.pdf",
                RawPlainText = plainText,
                PlainText = plainText,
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
                                Y = 628,
                                Width = 360,
                                Height = 86,
                                IsRightToLeft = lines.Any(x => x.IsRightToLeft),
                                RtlLanguage = lines.Any(x => x.IsRightToLeft) ? RtlLanguage.MixedRtl : RtlLanguage.English,
                                Lines = lines
                            }
                        }
                    }
                }
            };
        }

        private static NativePdfLayoutResult BuildCoordinateLineLayout(IEnumerable<string> lines)
        {
            return BuildCoordinateTableLayout((lines ?? Enumerable.Empty<string>()).Select(x => new[] { x }));
        }

        private sealed class DirectFallbackSaveResult
        {
            public int Item1 { get; set; }
            public int Item2 { get; set; }
            public int Item3 { get; set; }
            public int Item4 { get; set; }
            public int Item5 { get; set; }
            public int Item6 { get; set; }
            public int Item7 { get; set; }
            public int GeometryPagesScanned { get; set; }
            public int GeometryLinesScanned { get; set; }
            public int GeometryXClusters { get; set; }
            public int GeometryMultiColumnRows { get; set; }
            public int GeometryCandidateTables { get; set; }
            public int GeometryAcceptedTables { get; set; }
            public int GeometryWrittenTables { get; set; }
            public int GeometryTableMaterializationFailed { get; set; }
            public int GeometryRtlCellsChecked { get; set; }
            public int GeometryRtlCellsRepaired { get; set; }
            public int GeometryRtlCellsStillUnsafe { get; set; }
            public int GeometryTablesSkippedRepairedRtl { get; set; }
            public int GeometryTablesSkippedUnsafeText { get; set; }
            public int GeometryTablesSkippedBadSizing { get; set; }
            public string GeometryTableWidthMode { get; set; }
            public string GeometryTableCellWidthMode { get; set; }
            public string GeometryTableFontSize { get; set; }
            public string GeometryUnsafeCellSamples { get; set; }
            public string GeometryRtlCellRepairSamples { get; set; }
            public string GeometryTableMaterializationRejectReasons { get; set; }
            public string GeometryCandidateTopScores { get; set; }
            public string GeometryCandidateRejectReasons { get; set; }
            public string GeometrySkipReason { get; set; }
        }

        private static DirectFallbackSaveResult SaveDirectSelectableTextFallbackDocx(
            string text,
            string path,
            bool documentRtl,
            bool preservePageBreaks,
            bool enableExperimentalTableReconstruction = false,
            NativePdfLayoutResult nativeLayout = null)
        {
            var method = typeof(MainViewModel).GetMethod(
                "SaveDirectSelectableTextWordAsync",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
            Assert(method != null, "direct selectable text fallback writer exists");
            object taskObject = method.Invoke(null, new object[] { text, path, documentRtl, preservePageBreaks, nativeLayout, enableExperimentalTableReconstruction, CancellationToken.None });
            var task = taskObject as System.Threading.Tasks.Task;
            Assert(task != null, "direct selectable text fallback writer returns a task");
            task.GetAwaiter().GetResult();
            var resultProperty = taskObject.GetType().GetProperty("Result");
            var result = resultProperty == null ? null : resultProperty.GetValue(taskObject);
            Assert(result != null, "direct selectable text fallback writer returns cleanup and direction counts");
            return new DirectFallbackSaveResult
            {
                Item1 = ReadIntProperty(result, "Item1"),
                Item2 = ReadIntProperty(result, "Item2"),
                Item3 = ReadIntProperty(result, "Item3"),
                Item4 = ReadIntProperty(result, "Item4"),
                Item5 = ReadIntProperty(result, "Item5"),
                Item6 = ReadIntProperty(result, "Item6"),
                Item7 = ReadIntProperty(result, "Item7"),
                GeometryPagesScanned = ReadIntProperty(result, "GeometryPagesScanned"),
                GeometryLinesScanned = ReadIntProperty(result, "GeometryLinesScanned"),
                GeometryXClusters = ReadIntProperty(result, "GeometryXClusters"),
                GeometryMultiColumnRows = ReadIntProperty(result, "GeometryMultiColumnRows"),
                GeometryCandidateTables = ReadIntProperty(result, "GeometryCandidateTables"),
                GeometryAcceptedTables = ReadIntProperty(result, "GeometryAcceptedTables"),
                GeometryWrittenTables = ReadIntProperty(result, "GeometryWrittenTables"),
                GeometryTableMaterializationFailed = ReadIntProperty(result, "GeometryTableMaterializationFailed"),
                GeometryRtlCellsChecked = ReadIntProperty(result, "GeometryRtlCellsChecked"),
                GeometryRtlCellsRepaired = ReadIntProperty(result, "GeometryRtlCellsRepaired"),
                GeometryRtlCellsStillUnsafe = ReadIntProperty(result, "GeometryRtlCellsStillUnsafe"),
                GeometryTablesSkippedRepairedRtl = ReadIntProperty(result, "GeometryTablesSkippedRepairedRtl"),
                GeometryTablesSkippedUnsafeText = ReadIntProperty(result, "GeometryTablesSkippedUnsafeText"),
                GeometryTablesSkippedBadSizing = ReadIntProperty(result, "GeometryTablesSkippedBadSizing"),
                GeometryTableWidthMode = ReadStringProperty(result, "GeometryTableWidthMode"),
                GeometryTableCellWidthMode = ReadStringProperty(result, "GeometryTableCellWidthMode"),
                GeometryTableFontSize = ReadStringProperty(result, "GeometryTableFontSize"),
                GeometryUnsafeCellSamples = ReadStringProperty(result, "GeometryUnsafeCellSamples"),
                GeometryRtlCellRepairSamples = ReadStringProperty(result, "GeometryRtlCellRepairSamples"),
                GeometryTableMaterializationRejectReasons = ReadStringProperty(result, "GeometryTableMaterializationRejectReasons"),
                GeometryCandidateTopScores = ReadStringProperty(result, "GeometryCandidateTopScores"),
                GeometryCandidateRejectReasons = ReadStringProperty(result, "GeometryCandidateRejectReasons"),
                GeometrySkipReason = ReadStringProperty(result, "GeometrySkipReason")
            };
        }

        private static int ReadIntProperty(object source, string propertyName)
        {
            var property = source.GetType().GetProperty(propertyName);
            Assert(property != null, "result exposes " + propertyName);
            return Convert.ToInt32(property.GetValue(source, null));
        }

        private static string ReadStringProperty(object source, string propertyName)
        {
            var property = source.GetType().GetProperty(propertyName);
            Assert(property != null, "result exposes " + propertyName);
            return Convert.ToString(property.GetValue(source, null));
        }

        private static string BuildOcrTextForTest(MainViewModel vm, IEnumerable<OcrPageResult> pages)
        {
            var method = typeof(MainViewModel).GetMethod(
                "BuildOcrText",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            Assert(method != null, "OCR text builder exists");
            return Convert.ToString(method.Invoke(vm, new object[] { (pages ?? Enumerable.Empty<OcrPageResult>()).ToList() }));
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

        private static NativePdfLayoutResult BuildPagedNativeLayout(IEnumerable<Tuple<double, double>> pageSizes)
        {
            var pages = new List<PageModel>();
            int pageNumber = 1;
            foreach (var size in pageSizes ?? Enumerable.Empty<Tuple<double, double>>())
            {
                double width = size == null || size.Item1 <= 0 ? 612 : size.Item1;
                double height = size == null || size.Item2 <= 0 ? 792 : size.Item2;
                string text = "Native page " + pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                pages.Add(new PageModel
                {
                    PageNumber = pageNumber,
                    Width = width,
                    Height = height,
                    Blocks = new List<TextBlockModel>
                    {
                        new TextBlockModel
                        {
                            BlockNumber = 1,
                            X = 72,
                            Y = Math.Max(72, height - 120),
                            Width = Math.Max(100, width - 144),
                            Height = 24,
                            IsRightToLeft = false,
                            RtlLanguage = RtlLanguage.English,
                            Lines = new List<TextLineModel>
                            {
                                new TextLineModel
                                {
                                    LineNumber = 1,
                                    X = 72,
                                    Y = Math.Max(72, height - 120),
                                    Width = Math.Max(100, width - 144),
                                    Height = 24,
                                    IsRightToLeft = false,
                                    Runs = new List<TextRunModel>
                                    {
                                        new TextRunModel
                                        {
                                            RawText = text,
                                            Text = text,
                                            X = 72,
                                            Y = Math.Max(72, height - 120),
                                            Width = Math.Max(100, width - 144),
                                            Height = 24,
                                            FontName = "Calibri",
                                            FontSize = 12,
                                            IsRightToLeft = false
                                        }
                                    }
                                }
                            }
                        }
                    }
                });
                pageNumber++;
            }

            string plainText = string.Join("\n", pages.SelectMany(p => p.Blocks).SelectMany(b => b.Lines).Select(l => l.Text));
            return new NativePdfLayoutResult
            {
                SourceFilePath = "manual-paged-native-test.pdf",
                RawPlainText = plainText,
                PlainText = plainText,
                Pages = pages
            };
        }

        private static TextRunModel BuildPositionedRun(string text, double x, double y, double width, bool rtl)
        {
            return new TextRunModel
            {
                RawText = text,
                Text = text,
                X = x,
                Y = y,
                Width = width,
                Height = 18,
                FontName = rtl ? "Arial" : "Calibri",
                FontSize = 12,
                IsRightToLeft = rtl
            };
        }

        private static TextRunModel BuildGlyphBackedRtlRun(string rawText, string logicalText, double rightX)
        {
            var glyphs = new List<TextGlyphModel>();
            for (int i = 0; i < logicalText.Length; i++)
            {
                glyphs.Add(new TextGlyphModel
                {
                    Text = logicalText[i].ToString(),
                    X = rightX - i * 10,
                    Y = 680,
                    Width = 8,
                    Height = 12
                });
            }

            return new TextRunModel
            {
                RawText = rawText,
                Text = rawText,
                X = rightX - Math.Max(1, logicalText.Length) * 10,
                Y = 680,
                Width = Math.Max(1, logicalText.Length) * 10,
                Height = 12,
                FontName = "Arial",
                FontSize = 12,
                IsRightToLeft = true,
                Glyphs = glyphs.OrderBy(g => g.X).ToList()
            };
        }

        private static TextRunModel BuildGlyphBackedLatinRun(string rawText, string logicalText, double leftX)
        {
            var glyphs = new List<TextGlyphModel>();
            for (int i = 0; i < logicalText.Length; i++)
            {
                glyphs.Add(new TextGlyphModel
                {
                    Text = logicalText[i].ToString(),
                    X = leftX + i * 8,
                    Y = 680,
                    Width = 7,
                    Height = 12
                });
            }

            return new TextRunModel
            {
                RawText = rawText,
                Text = rawText,
                X = leftX,
                Y = 680,
                Width = Math.Max(1, logicalText.Length) * 8,
                Height = 12,
                FontName = "Calibri",
                FontSize = 12,
                IsRightToLeft = false,
                Glyphs = glyphs.OrderByDescending(g => g.X).ToList()
            };
        }

        private static TextBlockModel BuildPositionedBlock(int blockNumber, bool rtl, IList<TextRunModel> runs)
        {
            var lineRuns = runs == null ? new List<TextRunModel>() : runs.ToList();
            double minX = lineRuns.Count == 0 ? 0 : lineRuns.Min(r => r.X);
            double minY = lineRuns.Count == 0 ? 0 : lineRuns.Min(r => r.Y);
            double maxX = lineRuns.Count == 0 ? 1 : lineRuns.Max(r => r.X + r.Width);
            double maxY = lineRuns.Count == 0 ? 1 : lineRuns.Max(r => r.Y + r.Height);
            return new TextBlockModel
            {
                BlockNumber = blockNumber,
                X = minX,
                Y = minY,
                Width = Math.Max(1, maxX - minX),
                Height = Math.Max(1, maxY - minY),
                IsRightToLeft = rtl,
                RtlLanguage = rtl ? RtlLanguage.PersianDari : RtlLanguage.English,
                Lines = new List<TextLineModel>
                {
                    new TextLineModel
                    {
                        LineNumber = 1,
                        X = minX,
                        Y = minY,
                        Width = Math.Max(1, maxX - minX),
                        Height = Math.Max(1, maxY - minY),
                        IsRightToLeft = rtl,
                        Runs = lineRuns
                    }
                }
            };
        }

        private static TextLineModel BuildFlowLine(int lineNumber, bool rtl, params TextRunModel[] runs)
        {
            var lineRuns = runs == null ? new List<TextRunModel>() : runs.Where(r => r != null).ToList();
            double minX = lineRuns.Count == 0 ? 0 : lineRuns.Min(r => r.X);
            double minY = lineRuns.Count == 0 ? 0 : lineRuns.Min(r => r.Y);
            double maxX = lineRuns.Count == 0 ? 1 : lineRuns.Max(r => r.X + r.Width);
            double maxY = lineRuns.Count == 0 ? 1 : lineRuns.Max(r => r.Y + r.Height);
            return new TextLineModel
            {
                LineNumber = lineNumber,
                X = minX,
                Y = minY,
                Width = Math.Max(1, maxX - minX),
                Height = Math.Max(1, maxY - minY),
                IsRightToLeft = rtl,
                Runs = lineRuns
            };
        }

        private static TextBlockModel BuildFlowBlock(int blockNumber, bool rtl, params TextLineModel[] lines)
        {
            var blockLines = lines == null ? new List<TextLineModel>() : lines.Where(l => l != null).ToList();
            double minX = blockLines.Count == 0 ? 0 : blockLines.Min(l => l.X);
            double minY = blockLines.Count == 0 ? 0 : blockLines.Min(l => l.Y);
            double maxX = blockLines.Count == 0 ? 1 : blockLines.Max(l => l.X + l.Width);
            double maxY = blockLines.Count == 0 ? 1 : blockLines.Max(l => l.Y + l.Height);
            return new TextBlockModel
            {
                BlockNumber = blockNumber,
                X = minX,
                Y = minY,
                Width = Math.Max(1, maxX - minX),
                Height = Math.Max(1, maxY - minY),
                IsRightToLeft = rtl,
                RtlLanguage = rtl ? RtlLanguage.PersianDari : RtlLanguage.English,
                Lines = blockLines
            };
        }

        private static PageModel BuildNativeRuledTablePage(bool closedGrid, string rtlText)
        {
            var page = new PageModel
            {
                PageNumber = 1,
                Width = 600,
                Height = 800
            };

            page.Blocks = new List<TextBlockModel>
            {
                BuildFlowBlock(
                    1,
                    false,
                    BuildFlowLine(1, false, BuildPositionedRun("Paragraph before table", 72, 660, 170, false)),
                    BuildFlowLine(2, false, BuildPositionedRun("continues above the grid", 72, 636, 180, false))),
                BuildFlowBlock(
                    2,
                    false,
                    BuildFlowLine(1, false,
                        BuildPositionedRun("Name", 100, 574, 44, false),
                        BuildPositionedRun("AI OCR PDF", 245, 574, 110, false)),
                    BuildFlowLine(2, false,
                        BuildPositionedRun(rtlText, 98, 534, 90, true),
                        BuildPositionedRun("Value 123", 245, 534, 90, false))),
                BuildFlowBlock(
                    3,
                    false,
                    BuildFlowLine(1, false, BuildPositionedRun("Paragraph after table", 72, 470, 155, false)),
                    BuildFlowLine(2, false, BuildPositionedRun("continues below the grid", 72, 446, 175, false)))
            };

            var paths = new List<VectorPathModel>();
            int order = 1;
            paths.Add(new VectorPathModel
            {
                PathNumber = order,
                SourceOrder = order++,
                X = 80,
                Y = 560,
                Width = 340,
                Height = 40,
                IsFilled = true,
                FillColor = "#D9EAF7"
            });

            if (closedGrid)
            {
                AddFragmentedHorizontalRule(paths, ref order, 80, 200, 420, 600);
                AddFragmentedHorizontalRule(paths, ref order, 80, 200, 420, 560);
                AddFragmentedHorizontalRule(paths, ref order, 80, 200, 420, 520);
                paths.Add(BuildNativeVectorLine(order++, 80, 520, 80, 600));
                paths.Add(BuildNativeVectorLine(order++, 200, 520, 200, 600));
                paths.Add(BuildNativeVectorLine(order++, 420, 520, 420, 600));
            }
            else
            {
                paths.Add(BuildNativeVectorLine(order++, 80, 600, 420, 600));
                paths.Add(BuildNativeVectorLine(order++, 80, 520, 420, 520));
                paths.Add(BuildNativeVectorLine(order++, 80, 520, 80, 600));
                paths.Add(BuildNativeVectorLine(order++, 420, 520, 420, 600));
            }

            page.VectorPaths = paths;
            return page;
        }

        private static void AddFragmentedHorizontalRule(IList<VectorPathModel> paths, ref int order, double left, double split, double right, double y)
        {
            paths.Add(BuildNativeVectorLine(order++, left, y, split + 1.0, y));
            paths.Add(BuildNativeVectorLine(order++, split - 1.0, y + 0.6, right, y + 0.6));
        }

        private static VectorPathModel BuildNativeVectorLine(int sourceOrder, double x1, double y1, double x2, double y2)
        {
            return new VectorPathModel
            {
                PathNumber = sourceOrder,
                SourceOrder = sourceOrder,
                X = Math.Min(x1, x2),
                Y = Math.Min(y1, y2),
                Width = Math.Abs(x2 - x1),
                Height = Math.Abs(y2 - y1),
                IsStroked = true,
                StrokeColor = "#808080",
                LineWidth = 1,
                SubPaths = new List<VectorSubPathModel>
                {
                    new VectorSubPathModel
                    {
                        SubPathNumber = 1,
                        X = Math.Min(x1, x2),
                        Y = Math.Min(y1, y2),
                        Width = Math.Abs(x2 - x1),
                        Height = Math.Abs(y2 - y1),
                        Points = new List<VectorPointModel>
                        {
                            new VectorPointModel { X = x1, Y = y1 },
                            new VectorPointModel { X = x2, Y = y2 }
                        }
                    }
                }
            };
        }

        private static long ReadDrawingAnchorX(Drawing drawing)
        {
            var anchor = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().First();
            var horizontal = anchor.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.HorizontalPosition>();
            var offset = horizontal.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.PositionOffset>();
            return long.Parse(offset.InnerText, System.Globalization.CultureInfo.InvariantCulture);
        }

        private static long ReadDrawingAnchorY(Drawing drawing)
        {
            var anchor = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().First();
            var vertical = anchor.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.VerticalPosition>();
            var offset = vertical.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.PositionOffset>();
            return long.Parse(offset.InnerText, System.Globalization.CultureInfo.InvariantCulture);
        }

        private static long ReadDrawingExtentHeight(Drawing drawing)
        {
            var anchor = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().First();
            var extent = anchor.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>();
            return extent.Cy.Value;
        }

        private static long ReadDrawingExtentWidth(Drawing drawing)
        {
            var anchor = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().First();
            var extent = anchor.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>();
            return extent.Cx.Value;
        }

        private static long ExpectedEmu(double points)
        {
            return (long)Math.Round(points * 12700.0);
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

        private static string CreatePdfWithFontSizeSamples()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "font-size-test-" + Guid.NewGuid().ToString("N") + ".pdf");
            var document = new PdfDocument();
            var page = document.AddPage();
            using (var gfx = XGraphics.FromPdfPage(page))
            {
                gfx.DrawString("TwelvePoint", new XFont("Arial", 12), XBrushes.Black, new XRect(72, 96, page.Width - 144, 40), XStringFormats.TopLeft);
                gfx.DrawString("EighteenPoint", new XFont("Arial", 18), XBrushes.Black, new XRect(72, 150, page.Width - 144, 50), XStringFormats.TopLeft);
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

        private static string CreatePdfWithNativeGraphicsSamples()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.Tests");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "native-graphics-test-" + Guid.NewGuid().ToString("N") + ".pdf");
            string imagePath = Path.Combine(dir, "native-graphics-image-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                using (var bitmap = new System.Drawing.Bitmap(24, 18))
                {
                    using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                    {
                        graphics.Clear(System.Drawing.Color.White);
                        graphics.FillRectangle(System.Drawing.Brushes.MediumSeaGreen, 2, 2, 20, 14);
                        graphics.DrawLine(System.Drawing.Pens.Navy, 0, 0, 23, 17);
                    }
                    bitmap.Save(imagePath, System.Drawing.Imaging.ImageFormat.Png);
                }

                var document = new PdfDocument();
                AddNativeGraphicsPage(document, imagePath, 360, 480, "Native graphics page one.");
                AddNativeGraphicsPage(document, imagePath, 540, 720, "Native graphics page two.");
                document.Save(path);
                document.Close();
                return path;
            }
            finally
            {
                TryDelete(imagePath);
            }
        }

        private static void AddNativeGraphicsPage(PdfDocument document, string imagePath, double width, double height, string text)
        {
            var page = document.AddPage();
            page.Width = width;
            page.Height = height;
            using (var gfx = XGraphics.FromPdfPage(page))
            {
                var font = new XFont("Arial", 12);
                gfx.DrawString(text, font, XBrushes.Black, new XRect(30, 24, width - 60, 40), XStringFormats.TopLeft);
                gfx.DrawRectangle(new XPen(XColors.SteelBlue, 2), XBrushes.LightGray, 40, 84, width * 0.25, height * 0.12);
                gfx.DrawLine(new XPen(XColors.DarkGreen, 1.5), 36, height * 0.55, width - 36, height * 0.55 + 24);
                using (var image = XImage.FromFile(imagePath))
                    gfx.DrawImage(image, width - 120, 120, 64, 48);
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
            vm.EnableExperimentalTableReconstruction = false;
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

        private static int CountOccurrences(string text, string value)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value))
                return 0;

            int count = 0;
            int index = 0;
            while (true)
            {
                index = text.IndexOf(value, index, StringComparison.Ordinal);
                if (index < 0)
                    return count;
                count++;
                index += value.Length;
            }
        }

        private static void AssertNoNegativeParagraphIndents(IEnumerable<Paragraph> paragraphs)
        {
            foreach (var paragraph in paragraphs ?? Enumerable.Empty<Paragraph>())
            {
                var indent = paragraph.ParagraphProperties == null
                    ? null
                    : paragraph.ParagraphProperties.GetFirstChild<Indentation>();
                if (indent == null)
                    continue;

                Assert(IndentValue(indent.Left) >= 0, "paragraph left indent is not negative");
                Assert(IndentValue(indent.Right) >= 0, "paragraph right indent is not negative");
                Assert(IndentValue(indent.Hanging) >= 0, "paragraph hanging indent is not negative");
                Assert(IndentValue(indent.FirstLine) >= 0, "paragraph first-line indent is not negative");
            }
        }

        private static void AssertParagraphBoundsInsideMargins(IEnumerable<Paragraph> paragraphs, int contentWidth)
        {
            foreach (var paragraph in paragraphs ?? Enumerable.Empty<Paragraph>())
            {
                var properties = paragraph.ParagraphProperties;
                var indent = properties == null ? null : properties.GetFirstChild<Indentation>();
                if (indent == null)
                    continue;

                int left = IndentValue(indent.Left);
                int right = IndentValue(indent.Right);
                int hanging = LogicalHangingIndent(indent);
                bool rtl = properties.GetFirstChild<BiDi>() != null;
                int start = LogicalStartIndent(indent, rtl);
                int end = LogicalEndIndent(indent, rtl);

                Assert(left + right <= contentWidth, "paragraph left/right indents stay inside section margins");
                if (hanging > 0)
                {
                    Assert(start >= hanging, "list start indent is not smaller than hanging indent");
                    Assert(start + end <= contentWidth, "list text start stays inside section margins");
                    Assert(start - hanging + end <= contentWidth, "list marker stays inside section margins");
                }
            }
        }

        private static void AssertFlowFrameIndent(Indentation indent, string label)
        {
            Assert(indent != null, label + " has a safe inner frame indent");
            AssertEqual(120, IndentValue(indent.Left), label + " left frame is 120 twips");
            AssertEqual(120, IndentValue(indent.Right), label + " right frame is 120 twips");
            AssertEqual(0, LogicalHangingIndent(indent), label + " has no hanging indent");
        }

        private static void AssertFlowListTable(Table table, int contentWidth)
        {
            Assert(table != null, "flow list table exists");
            var properties = table.GetFirstChild<TableProperties>();
            Assert(properties != null, "flow list table has properties");
            AssertEqual("PdfFlowList", properties.GetFirstChild<TableStyle>().Val.Value, "flow list table is tagged with PdfFlowList style");
            AssertEqual(TableLayoutValues.Fixed, properties.GetFirstChild<TableLayout>().Type.Value, "flow list table uses fixed layout");
            int tableWidth = ParseOpenXmlInt(properties.GetFirstChild<TableWidth>().Width);
            Assert(tableWidth > 0, "flow list table width is positive");
            AssertEqual(contentWidth - 240, tableWidth, "flow list table stays inside the safe content frame");

            var borders = properties.GetFirstChild<TableBorders>();
            Assert(borders != null, "flow list table has explicit borders");
            Assert(borders.ChildElements.OfType<BorderType>().All(b => b.Val != null && b.Val.Value == BorderValues.Nil), "flow list table is borderless");

            var cells = table.Descendants<TableCell>().ToList();
            AssertEqual(2, cells.Count, "flow list table has marker and text cells");
            var widths = cells.Select(c => ParseOpenXmlInt(c.GetFirstChild<TableCellProperties>().GetFirstChild<TableCellWidth>().Width)).ToList();
            Assert(widths.All(w => w > 0), "flow list cell widths are positive");
            AssertEqual(tableWidth, widths.Sum(), "flow list cell widths fill the table");

            foreach (var paragraph in table.Descendants<Paragraph>())
            {
                var indent = paragraph.ParagraphProperties == null ? null : paragraph.ParagraphProperties.GetFirstChild<Indentation>();
                Assert(indent == null || LogicalHangingIndent(indent) == 0, "flow list cell paragraphs do not use hanging indents");
                if (indent != null)
                {
                    Assert(IndentValue(indent.Left) >= 0, "flow list cell left indent is not negative");
                    Assert(IndentValue(indent.Right) >= 0, "flow list cell right indent is not negative");
                }
            }
        }

        private static void AssertFlowListCellOrder(Table table, string markerText, string text, bool rtl)
        {
            var cells = table.Descendants<TableRow>().First().Elements<TableCell>().ToList();
            var markerCell = rtl ? cells[1] : cells[0];
            var textCell = rtl ? cells[0] : cells[1];
            AssertEqual(markerText, markerCell.InnerText, "flow list marker is in the logical marker cell");
            Assert(textCell.InnerText.Contains(text), "flow list text is in the logical text cell");
            var markerWidth = markerCell.GetFirstChild<TableCellProperties>().GetFirstChild<TableCellWidth>();
            AssertEqual(360, ParseOpenXmlInt(markerWidth.Width), "flow list marker cell uses fixed marker width");
        }

        private static bool IsListIndentInsideContentFrame(Indentation indent, bool rtl, int contentWidth)
        {
            int start = LogicalStartIndent(indent, rtl);
            int hanging = LogicalHangingIndent(indent);
            int end = LogicalEndIndent(indent, rtl);
            int markerOffset = start - hanging;
            return start >= hanging &&
                   hanging >= 0 &&
                   start >= 120 &&
                   end >= 120 &&
                   markerOffset >= 120 &&
                   start + end <= contentWidth &&
                   markerOffset + end <= contentWidth;
        }

        private static int LogicalStartIndent(Indentation indent, bool rtl)
        {
            return rtl ? IndentValue(indent == null ? null : indent.Right) : IndentValue(indent == null ? null : indent.Left);
        }

        private static int LogicalEndIndent(Indentation indent, bool rtl)
        {
            return rtl ? IndentValue(indent == null ? null : indent.Left) : IndentValue(indent == null ? null : indent.Right);
        }

        private static int LogicalHangingIndent(Indentation indent)
        {
            return IndentValue(indent == null ? null : indent.Hanging);
        }

        private static int IndentValue(StringValue value)
        {
            if (value == null || string.IsNullOrWhiteSpace(value.Value))
                return 0;
            return int.Parse(value.Value, System.Globalization.CultureInfo.InvariantCulture);
        }

        private static int ParseOpenXmlInt(StringValue value)
        {
            if (value == null || string.IsNullOrWhiteSpace(value.Value))
                return 0;
            return int.Parse(value.Value, System.Globalization.CultureInfo.InvariantCulture);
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
