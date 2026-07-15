using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Models;
using PdfiumViewer;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace PdfToWordConverter.Services
{
    /// <summary>
    /// Legacy export service. Searchable native-text PDFs should use DocxLayoutWriter;
    /// this service remains for OCR, visual exports, and explicit fallback paths.
    /// </summary>
    public class ExportService
    {
        private const int TwipsPerPoint = 20;
        private const int EmusPerInch = 914400;
        private const int DefaultPageWidthTwips = 12240;
        private const int DefaultPageHeightTwips = 15840;
        private static readonly HashSet<string> RtlCommonWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "بسم", "الله", "اللهم", "الرحمن", "الرحیم", "رحمان", "رحیم", "محمد", "اسلام", "علیکم",
            "سلام", "احترام", "محترم", "محترمه", "جناب", "آقای", "خانم", "ریاست", "وزارت",
            "دانشگاه", "دانشکده", "مرکز", "اداره", "مکتب", "مدرسه", "کابل", "افغانستان",
            "شماره", "تاریخ", "موضوع", "عنوان", "نام", "نامزد", "جدول", "صفحه", "فصل",
            "مشخصات", "مقدار", "نتیجه", "هدف", "منبع", "فایل", "نسخه", "آماده", "تبدیل",
            "پردازش", "توسط", "متن", "فارسی", "دری", "پشتو", "عربی", "سند", "مدرک",
            "این", "آن", "است", "هست", "شد", "شده", "شود", "کرد", "گردد", "باشد", "میباشد",
            "برای", "در", "به", "از", "با", "را", "که", "یک", "یا", "تا", "و", "نیز", "هر",
            "های", "ها", "تر", "ترین"
        };

        public sealed class OcrWordLayoutSaveResult
        {
            public int PagesWritten { get; set; }
            public int LinesWritten { get; set; }
            public int LayoutLines { get; set; }
            public int OriginalPages { get; set; }
            public int WordPagesExpected { get; set; }
            public string PageFitScale { get; set; } = "1.00";
            public int OverflowLines { get; set; }
            public int ExtraPagesCreated { get; set; }
            public bool BoundingBoxesAvailable { get; set; }
            public bool BoundingBoxesUsed { get; set; }
            public string LayoutMode { get; set; } = "LinePreservingFallback";
        }

        public Task SaveAsWordAsync(string text, string savePath, bool rtl, bool preservePageBreaks, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    var pages = preservePageBreaks ? SplitTextPages(text).ToList() : new List<string> { text ?? "" };
                    if (pages.Count == 0)
                        pages.Add(string.Empty);
                    for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
                    {
                        var paragraphs = SplitTextParagraphs(pages[pageIndex]).ToList();
                        if (paragraphs.Count == 0)
                            paragraphs.Add(string.Empty);
                        foreach (var paragraph in paragraphs)
                        {
                            var block = MakePlainTextBlock(paragraph, rtl);
                            AppendBlock(body, block);
                        }
                        if (preservePageBreaks && pageIndex < pages.Count - 1)
                            AppendPageBreak(body);
                    }

                    AppendSectionProps(body, PageLayoutMetrics.Default(), main, new HeaderFooterInfo(), rtl);
                    main.Document.Save();
                }
            }, ct);
        }

        public Task<OcrWordLayoutSaveResult> SaveOcrLinePreservingWordAsync(
            string pdfPath,
            IList<OcrPageResult> pages,
            string fallbackText,
            string savePath,
            bool rtl,
            bool preservePageBreaks,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                var orderedPages = NormalizeOcrPagesForWord(pages, fallbackText);
                var metrics = BuildOcrPageMetrics(pdfPath, orderedPages.Count);
                var result = new OcrWordLayoutSaveResult
                {
                    PagesWritten = orderedPages.Count,
                    OriginalPages = orderedPages.Count,
                    WordPagesExpected = orderedPages.Count,
                    BoundingBoxesAvailable = orderedPages.Any(p => HasUsableOcrLayout(p == null ? null : p.Layout)),
                    BoundingBoxesUsed = false,
                    LayoutMode = "LinePreservingFallback"
                };
                double minPageFitScale = 1.0;

                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    for (int pageIndex = 0; pageIndex < orderedPages.Count; pageIndex++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var page = orderedPages[pageIndex];
                        var pageMetrics = metrics[Math.Min(pageIndex, metrics.Count - 1)];
                        var layoutLines = GetUsableOcrLayoutLines(page == null ? null : page.Layout).ToList();
                        if (layoutLines.Count > 0)
                        {
                            result.BoundingBoxesUsed = true;
                            result.LayoutLines += layoutLines.Count;
                            var pageFit = BuildOcrPageFit(layoutLines, page == null ? null : page.Layout, pageMetrics);
                            minPageFitScale = Math.Min(minPageFitScale, pageFit.Scale);
                            result.OverflowLines += pageFit.OverflowLines;
                            result.ExtraPagesCreated += pageFit.ExtraPagesCreated;
                            int previousBottomTwips = -1;
                            foreach (var line in layoutLines)
                            {
                                AppendOcrLayoutLineParagraph(body, line, page == null ? null : page.Layout, rtl, pageMetrics, pageFit, ref previousBottomTwips);
                                result.LinesWritten++;
                            }
                        }
                        else
                        {
                            var lines = SplitOcrLines(page == null ? "" : page.Text).ToList();
                            if (lines.Count == 0)
                                lines.Add("");

                            foreach (string line in lines)
                            {
                                AppendOcrLineParagraph(body, line, rtl, pageMetrics);
                                result.LinesWritten++;
                            }
                        }

                        if (pageIndex < orderedPages.Count - 1)
                            AppendOcrSectionBreak(body, pageMetrics, rtl);
                    }

                    AppendSectionProps(body, metrics[Math.Min(Math.Max(0, orderedPages.Count - 1), metrics.Count - 1)], main, new HeaderFooterInfo(), rtl);
                    main.Document.Save();
                }

                result.LayoutMode = result.BoundingBoxesUsed ? "BoundingBoxLines" : "LinePreservingFallback";
                result.PageFitScale = minPageFitScale.ToString("F2", CultureInfo.InvariantCulture);
                return result;
            }, ct);
        }

        private static List<OcrPageResult> NormalizeOcrPagesForWord(IList<OcrPageResult> pages, string fallbackText)
        {
            var orderedPages = pages == null
                ? new List<OcrPageResult>()
                : pages.OrderBy(p => p == null || p.PageNumber <= 0 ? int.MaxValue : p.PageNumber).ToList();
            var fallbackPages = SplitOcrFallbackPages(fallbackText);

            if (fallbackPages.Count > 0 && (orderedPages.Count == 0 || fallbackPages.Count == orderedPages.Count))
            {
                var normalized = new List<OcrPageResult>();
                for (int i = 0; i < fallbackPages.Count; i++)
                {
                    var source = i < orderedPages.Count ? orderedPages[i] : null;
                    normalized.Add(new OcrPageResult
                    {
                        PageNumber = source == null || source.PageNumber <= 0 ? i + 1 : source.PageNumber,
                        Text = fallbackPages[i] ?? "",
                        Confidence = source == null ? 0 : source.Confidence,
                        LanguageUsed = source == null ? "" : source.LanguageUsed,
                        IsRtl = source != null && source.IsRtl,
                        Warnings = source == null || source.Warnings == null ? new List<string>() : source.Warnings.ToList(),
                        Layout = CloneOcrLayoutForWord(source == null ? null : source.Layout, fallbackPages[i])
                    });
                }
                return normalized;
            }

            if (orderedPages.Count > 0)
            {
                return orderedPages.Select((page, index) => new OcrPageResult
                {
                    PageNumber = page == null || page.PageNumber <= 0 ? index + 1 : page.PageNumber,
                    Text = page == null ? "" : page.Text ?? "",
                    Confidence = page == null ? 0 : page.Confidence,
                    LanguageUsed = page == null ? "" : page.LanguageUsed,
                    IsRtl = page != null && page.IsRtl,
                    Warnings = page == null || page.Warnings == null ? new List<string>() : page.Warnings.ToList(),
                    Layout = CloneOcrLayoutForWord(page == null ? null : page.Layout, page == null ? "" : page.Text)
                }).ToList();
            }

            if (fallbackPages.Count > 0)
            {
                return fallbackPages.Select((text, index) => new OcrPageResult
                {
                    PageNumber = index + 1,
                    Text = text ?? ""
                }).ToList();
            }

            return new List<OcrPageResult> { new OcrPageResult { PageNumber = 1, Text = "" } };
        }

        private static OcrPageLayout CloneOcrLayoutForWord(OcrPageLayout source, string fallbackPageText)
        {
            if (source == null || source.Lines == null || source.Lines.Count == 0)
                return null;

            var fallbackLines = SplitOcrLines(fallbackPageText)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .ToList();
            bool canUseFallbackText = fallbackLines.Count == source.Lines.Count;

            var layout = new OcrPageLayout
            {
                PageNumber = source.PageNumber,
                PageWidth = source.PageWidth,
                PageHeight = source.PageHeight,
                Lines = new List<OcrLayoutLine>()
            };

            int index = 0;
            foreach (var line in source.Lines)
            {
                if (line == null)
                    continue;
                string text = canUseFallbackText && index < fallbackLines.Count
                    ? fallbackLines[index]
                    : line.Text ?? "";
                layout.Lines.Add(new OcrLayoutLine
                {
                    Text = text,
                    X = line.X,
                    Y = line.Y,
                    Width = line.Width,
                    Height = line.Height,
                    Confidence = line.Confidence,
                    IsRtl = IsDominantRtl(text, line.IsRtl)
                });
                index++;
            }

            return layout;
        }

        private static bool HasUsableOcrLayout(OcrPageLayout layout)
        {
            return GetUsableOcrLayoutLines(layout).Any();
        }

        private static IEnumerable<OcrLayoutLine> GetUsableOcrLayoutLines(OcrPageLayout layout)
        {
            if (layout == null || layout.PageWidth <= 0 || layout.PageHeight <= 0 || layout.Lines == null)
                yield break;

            foreach (var line in layout.Lines.OrderBy(l => l == null ? double.MaxValue : l.Y).ThenBy(l => l == null ? double.MaxValue : l.X))
            {
                if (line == null || string.IsNullOrWhiteSpace(line.Text) || line.Width <= 0 || line.Height <= 0)
                    continue;
                yield return line;
            }
        }

        private static List<string> SplitOcrFallbackPages(string text)
        {
            var result = new List<string>();
            if (string.IsNullOrEmpty(text))
                return result;

            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            var matches = Regex.Matches(normalized, @"(?im)^\s*-{3,}\s*Page\s+\d+(?:\s*:\s*OCR failed)?\s*-{3,}\s*$");
            if (matches.Count == 0)
            {
                result.Add(normalized);
                return result;
            }

            for (int i = 0; i < matches.Count; i++)
            {
                int start = matches[i].Index + matches[i].Length;
                if (start < normalized.Length && normalized[start] == '\n')
                    start++;
                int end = (i + 1 < matches.Count) ? matches[i + 1].Index : normalized.Length;
                string pageText = normalized.Substring(start, Math.Max(0, end - start));
                if (pageText.EndsWith("\n", StringComparison.Ordinal))
                    pageText = pageText.Substring(0, pageText.Length - 1);
                result.Add(pageText);
            }

            return result;
        }

        private static List<PageLayoutMetrics> BuildOcrPageMetrics(string pdfPath, int expectedPages)
        {
            var metrics = new List<PageLayoutMetrics>();
            if (!string.IsNullOrWhiteSpace(pdfPath) && File.Exists(pdfPath))
            {
                try
                {
                    using (var document = PdfDocument.Load(pdfPath))
                    {
                        for (int i = 0; i < document.PageCount; i++)
                        {
                            var size = document.PageSizes[i];
                            metrics.Add(PageLayoutMetrics.FromPoints(size.Width, size.Height, 18, 18, 18, 18));
                        }
                    }
                }
                catch
                {
                    metrics.Clear();
                }
            }

            int targetCount = Math.Max(1, expectedPages);
            while (metrics.Count < targetCount)
                metrics.Add(PageLayoutMetrics.FromPoints(612, 792, 18, 18, 18, 18));
            return metrics;
        }

        private static IEnumerable<string> SplitOcrLines(string text)
        {
            if (text == null)
                yield break;

            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            foreach (string line in normalized.Split('\n'))
                yield return line;
        }

        private static OcrPageFitInfo BuildOcrPageFit(IList<OcrLayoutLine> lines, OcrPageLayout layout, PageLayoutMetrics metrics)
        {
            int contentHeight = metrics == null
                ? DefaultPageHeightTwips - 720
                : Math.Max(720, metrics.PageHeightTwips - metrics.TopMarginTwips - metrics.BottomMarginTwips);
            var fit = new OcrPageFitInfo
            {
                ContentHeightTwips = contentHeight,
                Scale = 1.0
            };
            if (lines == null || lines.Count == 0 || layout == null || layout.PageHeight <= 0 || metrics == null)
                return fit;

            double pageScale = contentHeight / layout.PageHeight;
            double scale = 1.0;
            List<OcrLineFit> prepared = null;
            OcrFlowEstimate estimate = null;

            for (int attempt = 0; attempt < 8; attempt++)
            {
                prepared = PrepareOcrLineFits(lines, pageScale, scale, contentHeight);
                estimate = EstimateOcrFlow(prepared, contentHeight);
                if (estimate.OverflowLines == 0)
                    break;

                if (estimate.EstimatedBottomTwips <= 0)
                    break;

                double nextScale = scale * contentHeight / estimate.EstimatedBottomTwips * 0.98;
                if (nextScale >= scale - 0.005)
                    nextScale = scale * 0.94;
                scale = Math.Max(0.72, nextScale);
                if (Math.Abs(scale - fit.Scale) < 0.001 && scale <= 0.721)
                    break;
                fit.Scale = scale;
            }

            prepared = prepared ?? PrepareOcrLineFits(lines, pageScale, scale, contentHeight);
            estimate = estimate ?? EstimateOcrFlow(prepared, contentHeight);
            foreach (var item in prepared)
                fit.Lines[item.Line] = item;
            fit.Scale = scale;
            fit.OverflowLines = estimate.OverflowLines;
            fit.ExtraPagesCreated = estimate.EstimatedBottomTwips <= contentHeight
                ? 0
                : Math.Max(0, (int)Math.Ceiling(estimate.EstimatedBottomTwips / (double)Math.Max(1, contentHeight)) - 1);
            return fit;
        }

        private static List<OcrLineFit> PrepareOcrLineFits(IList<OcrLayoutLine> lines, double pageScale, double fitScale, int contentHeightTwips)
        {
            var result = new List<OcrLineFit>();
            foreach (var line in lines.OrderBy(l => l == null ? double.MaxValue : l.Y).ThenBy(l => l == null ? double.MaxValue : l.X))
            {
                if (line == null)
                    continue;

                int lineHeight = ClampTwips((int)Math.Round(Math.Max(1, line.Height) * pageScale * fitScale), 180, 480);
                int maxTop = Math.Max(0, contentHeightTwips - lineHeight);
                int top = ClampTwips((int)Math.Round(Math.Max(0, line.Y) * pageScale * fitScale), 0, maxTop);
                result.Add(new OcrLineFit
                {
                    Line = line,
                    TopTwips = top,
                    HeightTwips = lineHeight
                });
            }
            return result;
        }

        private static OcrFlowEstimate EstimateOcrFlow(IList<OcrLineFit> lines, int contentHeightTwips)
        {
            int previousBottom = 0;
            int overflowLines = 0;
            if (lines != null)
            {
                foreach (var line in lines)
                {
                    int before = Math.Max(0, line.TopTwips - previousBottom);
                    int actualBottom = previousBottom + before + line.HeightTwips;
                    if (actualBottom > contentHeightTwips)
                        overflowLines++;
                    previousBottom = actualBottom;
                }
            }

            return new OcrFlowEstimate
            {
                EstimatedBottomTwips = previousBottom,
                OverflowLines = overflowLines
            };
        }

        private static void AppendOcrLayoutLineParagraph(
            Body body,
            OcrLayoutLine line,
            OcrPageLayout layout,
            bool documentRtl,
            PageLayoutMetrics metrics,
            OcrPageFitInfo pageFit,
            ref int previousBottomTwips)
        {
            string text = RemoveInvalidXmlChars(line == null ? "" : line.Text ?? "").Replace('\u00A0', ' ');
            bool lineRtl = IsDominantRtl(text, documentRtl || (line != null && line.IsRtl));
            var paragraph = new Paragraph();
            var paragraphProperties = new ParagraphProperties();
            if (lineRtl)
                paragraphProperties.Append(new BiDi());

            OcrLineFit lineFit = null;
            if (pageFit != null && line != null)
                pageFit.Lines.TryGetValue(line, out lineFit);
            int yTwips = lineFit == null ? ScaleOcrYToTwips(line == null ? 0 : line.Y, layout, metrics, pageFit) : lineFit.TopTwips;
            int lineHeightTwips = lineFit == null
                ? ClampTwips(ScaleOcrHeightToTwips(line == null ? 0 : line.Height, layout, metrics, pageFit), 180, 480)
                : lineFit.HeightTwips;
            int beforeTwips = previousBottomTwips < 0
                ? yTwips
                : yTwips - previousBottomTwips;
            int maxBeforeTwips = pageFit == null
                ? Math.Max(720, metrics.PageHeightTwips - metrics.TopMarginTwips - metrics.BottomMarginTwips)
                : pageFit.ContentHeightTwips;
            beforeTwips = ClampTwips(beforeTwips, 0, maxBeforeTwips);

            paragraphProperties.Append(new SpacingBetweenLines
            {
                Before = beforeTwips.ToString(CultureInfo.InvariantCulture),
                After = "0",
                Line = lineHeightTwips.ToString(CultureInfo.InvariantCulture),
                LineRule = LineSpacingRuleValues.Exact
            });

            int indent = EstimateOcrLineIndentTwips(line, layout, metrics, lineRtl);
            if (indent > 0)
            {
                if (lineRtl)
                    paragraphProperties.Append(new Indentation { Right = indent.ToString(CultureInfo.InvariantCulture) });
                else
                    paragraphProperties.Append(new Indentation { Left = indent.ToString(CultureInfo.InvariantCulture) });
            }

            paragraphProperties.Append(new Justification { Val = lineRtl ? JustificationValues.Right : JustificationValues.Left });
            if (lineRtl)
                paragraphProperties.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            paragraph.Append(paragraphProperties);

            var runProperties = new RunProperties();
            runProperties.Append(new RunFonts
            {
                Ascii = lineRtl ? "Tahoma" : "Consolas",
                HighAnsi = lineRtl ? "Tahoma" : "Consolas",
                ComplexScript = lineRtl ? "Tahoma" : "Consolas"
            });
            runProperties.Append(new FontSize { Val = "18" });
            runProperties.Append(new FontSizeComplexScript { Val = "18" });
            if (lineRtl)
                runProperties.Append(new RightToLeftText());
            runProperties.Append(new Languages { Val = "en-US", Bidi = lineRtl ? "fa-IR" : "en-US" });

            paragraph.Append(new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
            body.Append(paragraph);

            int bottomTwips = yTwips + lineHeightTwips;
            previousBottomTwips = Math.Max(previousBottomTwips, bottomTwips);
        }

        private static int EstimateOcrLineIndentTwips(OcrLayoutLine line, OcrPageLayout layout, PageLayoutMetrics metrics, bool rtl)
        {
            if (line == null || layout == null || metrics == null || layout.PageWidth <= 0)
                return 0;

            double scale = metrics.ContentWidthTwips / layout.PageWidth;
            int rawIndent;
            if (rtl)
            {
                rawIndent = (int)Math.Round(Math.Max(0, layout.PageWidth - line.X - line.Width) * scale);
            }
            else
            {
                rawIndent = (int)Math.Round(Math.Max(0, line.X) * scale);
            }

            return ClampTwips(rawIndent, 0, Math.Max(0, metrics.ContentWidthTwips - 360));
        }

        private static int ScaleOcrYToTwips(double y, OcrPageLayout layout, PageLayoutMetrics metrics, OcrPageFitInfo pageFit)
        {
            if (layout == null || metrics == null || layout.PageHeight <= 0)
                return 0;
            int contentHeight = pageFit == null
                ? Math.Max(720, metrics.PageHeightTwips - metrics.TopMarginTwips - metrics.BottomMarginTwips)
                : pageFit.ContentHeightTwips;
            double scale = contentHeight / layout.PageHeight * (pageFit == null ? 1.0 : pageFit.Scale);
            return ClampTwips((int)Math.Round(Math.Max(0, y) * scale), 0, contentHeight);
        }

        private static int ScaleOcrHeightToTwips(double height, OcrPageLayout layout, PageLayoutMetrics metrics, OcrPageFitInfo pageFit)
        {
            if (layout == null || metrics == null || layout.PageHeight <= 0)
                return 240;
            int contentHeight = pageFit == null
                ? Math.Max(720, metrics.PageHeightTwips - metrics.TopMarginTwips - metrics.BottomMarginTwips)
                : pageFit.ContentHeightTwips;
            double scale = contentHeight / layout.PageHeight * (pageFit == null ? 1.0 : pageFit.Scale);
            return (int)Math.Round(Math.Max(1, height) * scale);
        }

        private static void AppendOcrLineParagraph(Body body, string line, bool documentRtl, PageLayoutMetrics metrics)
        {
            string text = ExpandTabs(RemoveInvalidXmlChars(line ?? "").Replace('\u00A0', ' '));
            bool lineRtl = IsDominantRtl(text, documentRtl);
            var paragraph = new Paragraph();
            var paragraphProperties = new ParagraphProperties();
            if (lineRtl)
                paragraphProperties.Append(new BiDi());
            paragraphProperties.Append(new SpacingBetweenLines
            {
                Before = "0",
                After = "0",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });

            int leadingSpaces = CountLeadingLayoutSpaces(text);
            if (leadingSpaces > 0)
            {
                int maxIndent = Math.Max(720, metrics == null ? 9360 : metrics.ContentWidthTwips / 2);
                int indent = Math.Min(maxIndent, leadingSpaces * 90);
                if (lineRtl)
                    paragraphProperties.Append(new Indentation { Right = indent.ToString() });
                else
                    paragraphProperties.Append(new Indentation { Left = indent.ToString() });
            }

            paragraphProperties.Append(new Justification { Val = lineRtl ? JustificationValues.Right : JustificationValues.Left });
            if (lineRtl)
                paragraphProperties.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            paragraph.Append(paragraphProperties);

            var runProperties = new RunProperties();
            runProperties.Append(new RunFonts
            {
                Ascii = lineRtl ? "Tahoma" : "Consolas",
                HighAnsi = lineRtl ? "Tahoma" : "Consolas",
                ComplexScript = lineRtl ? "Tahoma" : "Consolas"
            });
            runProperties.Append(new FontSize { Val = "20" });
            runProperties.Append(new FontSizeComplexScript { Val = "20" });
            if (lineRtl)
                runProperties.Append(new RightToLeftText());
            runProperties.Append(new Languages { Val = "en-US", Bidi = lineRtl ? "fa-IR" : "en-US" });

            paragraph.Append(new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
            body.Append(paragraph);
        }

        private static void AppendOcrSectionBreak(Body body, PageLayoutMetrics metrics, bool rtl)
        {
            var section = new SectionProperties(
                new SectionType { Val = SectionMarkValues.NextPage },
                new PageSize { Width = (UInt32Value)(uint)metrics.PageWidthTwips, Height = (UInt32Value)(uint)metrics.PageHeightTwips },
                new PageMargin
                {
                    Top = metrics.TopMarginTwips,
                    Right = (UInt32Value)(uint)metrics.RightMarginTwips,
                    Bottom = metrics.BottomMarginTwips,
                    Left = (UInt32Value)(uint)metrics.LeftMarginTwips,
                    Header = 360,
                    Footer = 360,
                    Gutter = 0
                });
            if (rtl)
                section.Append(new BiDi());
            body.Append(new Paragraph(new ParagraphProperties(section)));
        }

        private static string ExpandTabs(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf('\t') < 0)
                return text ?? "";
            return text.Replace("\t", "    ");
        }

        private static int CountLeadingLayoutSpaces(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0;
            int count = 0;
            foreach (char c in text)
            {
                if (c == ' ')
                    count++;
                else
                    break;
            }
            return Math.Min(count, 80);
        }

        public Task SaveRealWordAsync(string pdfPath, string savePath, bool rtl, bool preservePageBreaks, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                using (var source = PdfDocument.Load(pdfPath))
                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    var metrics = BuildMetricsFromPdf(source);
                    for (int page = 0; page < source.PageCount; page++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var text = RtlTextService.NormalizeExtractedText(source.GetPdfText(page) ?? "", RtlLanguage.Auto, DigitMode.PreserveOriginal);
                        foreach (var paragraph in SplitTextParagraphs(text))
                        {
                            var block = MakePlainTextBlock(paragraph, rtl);
                            AppendBlock(body, block);
                        }
                        if (preservePageBreaks && page < source.PageCount - 1)
                            AppendPageBreak(body);
                        progress?.Report((page + 1) * 100 / Math.Max(1, source.PageCount));
                    }

                    AppendSectionProps(body, metrics, main, new HeaderFooterInfo(), rtl);
                    main.Document.Save();
                }
            }, ct);
        }

        public Task SavePaddleLayoutWordAsync(PaddleOcrLayoutResult layout, string savePath, bool rtl, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                if (layout == null) throw new ArgumentNullException(nameof(layout));
                ct.ThrowIfCancellationRequested();

                var pageMetrics = DetectDocumentMetrics(layout);
                var repeatedHeaders = DetectRepeatedEdgeLines(layout, true);
                var repeatedFooters = DetectRepeatedEdgeLines(layout, false);
                var headerFooter = DetectHeaderFooterInfo(layout, repeatedHeaders, repeatedFooters);

                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    var orderedPages = layout.Pages.OrderBy(p => p.PageNumber).ToList();
                    int total = Math.Max(1, orderedPages.Count);
                    int done = 0;
                    for (int pageIndex = 0; pageIndex < orderedPages.Count; pageIndex++)
                    {
                        var page = orderedPages[pageIndex];
                        ct.ThrowIfCancellationRequested();
                        var blocks = ReconstructElementsFromPaddle(page, pageMetrics, repeatedHeaders, repeatedFooters, headerFooter, rtl);
                        foreach (var block in blocks)
                        {
                            AppendLayoutBlock(body, main, block, pageMetrics);
                        }
                        if (pageIndex < orderedPages.Count - 1)
                            AppendPageBreak(body);
                        done++;
                        progress?.Report(done * 100 / total);
                    }

                    AppendSectionProps(body, pageMetrics, main, headerFooter, rtl);
                    main.Document.Save();
                }
            }, ct);
        }

        public Task SaveHybridWordAsync(IList<Bitmap> pages, string extractedText, string savePath, bool rtl, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    int total = Math.Max(1, pages == null ? 0 : pages.Count);
                    if (pages != null)
                    {
                        for (int i = 0; i < pages.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            AppendPageImage(body, main, pages[i], i + 1, PageLayoutMetrics.Default());
                            if (i < pages.Count - 1)
                                AppendPageBreak(body);
                            progress?.Report((i + 1) * 80 / total);
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(extractedText))
                    {
                        AppendBlock(body, new LayoutBlock
                        {
                            Text = "Editable text",
                            Kind = BlockKind.Heading2,
                            Bold = true,
                            FontSizePt = 14,
                            SpacingBefore = 240,
                            SpacingAfter = 120
                        });

                        foreach (var paragraph in SplitTextParagraphs(extractedText))
                        {
                            AppendBlock(body, MakePlainTextBlock(paragraph, rtl));
                        }
                    }

                    AppendSectionProps(body, PageLayoutMetrics.Default(), main, new HeaderFooterInfo(), rtl);
                    main.Document.Save();
                }
            }, ct);
        }

        public Task SaveHybridPdfWordAsync(string pdfPath, string extractedText, string savePath, bool rtl, int dpi, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                dpi = Math.Max(72, Math.Min(300, dpi));

                using (var source = PdfDocument.Load(pdfPath))
                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, rtl);
                    BuildDocumentSettings(main, rtl);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    var metrics = BuildMetricsFromPdf(source);
                    int total = Math.Max(1, source.PageCount);

                    for (int i = 0; i < source.PageCount; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var pageSize = source.PageSizes[i];
                        int widthPx = Math.Max(1, (int)Math.Round(pageSize.Width / 72.0 * dpi));
                        int heightPx = Math.Max(1, (int)Math.Round(pageSize.Height / 72.0 * dpi));
                        if (widthPx > 4000) widthPx = 4000;
                        if (heightPx > 5200) heightPx = 5200;

                        using (var rendered = source.Render(i, widthPx, heightPx, dpi, dpi, false))
                        {
                            var renderedBitmap = (Bitmap)rendered;
                            using (var bitmap = renderedBitmap.Clone(
                                new Rectangle(0, 0, renderedBitmap.Width, renderedBitmap.Height),
                                PixelFormat.Format32bppArgb))
                            {
                                AppendPageImage(body, main, bitmap, i + 1, metrics);
                            }
                        }

                        if (i < source.PageCount - 1)
                            AppendPageBreak(body);
                        progress?.Report((i + 1) * 70 / total);
                    }

                    if (!string.IsNullOrWhiteSpace(extractedText))
                    {
                        if (source.PageCount > 0)
                            AppendPageBreak(body);

                        AppendBlock(body, new LayoutBlock
                        {
                            Text = "Editable text",
                            Kind = BlockKind.Heading2,
                            Bold = true,
                            FontSizePt = 14,
                            SpacingBefore = 240,
                            SpacingAfter = 120
                        });

                        foreach (var paragraph in SplitTextParagraphs(extractedText))
                            AppendBlock(body, MakePlainTextBlock(paragraph, rtl));
                    }

                    AppendSectionProps(body, metrics, main, new HeaderFooterInfo(), rtl);
                    main.Document.Save();
                    progress?.Report(100);
                }
            }, ct);
        }

        public Task SaveVisualPdfWordAsync(string pdfPath, string savePath, int dpi, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                ct.ThrowIfCancellationRequested();
                dpi = Math.Max(72, Math.Min(300, dpi));

                using (var source = PdfDocument.Load(pdfPath))
                using (var doc = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    BuildStyles(main, false);
                    BuildDocumentSettings(main, false);
                    BuildNumbering(main);

                    var body = main.Document.Body;
                    var metrics = BuildMetricsFromPdf(source);
                    int total = Math.Max(1, source.PageCount);

                    for (int i = 0; i < source.PageCount; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var pageSize = source.PageSizes[i];
                        int widthPx = Math.Max(1, (int)Math.Round(pageSize.Width / 72.0 * dpi));
                        int heightPx = Math.Max(1, (int)Math.Round(pageSize.Height / 72.0 * dpi));
                        if (widthPx > 4000) widthPx = 4000;
                        if (heightPx > 5200) heightPx = 5200;

                        using (var rendered = source.Render(i, widthPx, heightPx, dpi, dpi, false))
                        {
                            var renderedBitmap = (Bitmap)rendered;
                            using (var bitmap = renderedBitmap.Clone(
                                new Rectangle(0, 0, renderedBitmap.Width, renderedBitmap.Height),
                                PixelFormat.Format32bppArgb))
                            {
                                AppendPageImage(body, main, bitmap, i + 1, metrics);
                            }
                        }

                        if (i < source.PageCount - 1)
                            AppendPageBreak(body);
                        progress?.Report((i + 1) * 100 / total);
                    }

                    AppendSectionProps(body, metrics, main, new HeaderFooterInfo(), false);
                    main.Document.Save();
                }
            }, ct);
        }

        private static List<LayoutBlock> ReconstructElementsFromPaddle(
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            ISet<string> repeatedHeaders,
            ISet<string> repeatedFooters,
            HeaderFooterInfo headerFooter,
            bool documentRtl)
        {
            var lines = BuildLines(page);
            var result = new List<LayoutBlock>();
            if (lines.Count == 0) return BuildVisualBlocks(page, metrics, headerFooter, null);

            double medianHeight = Median(lines.Select(l => l.Height).Where(h => h > 0).ToList());
            if (medianHeight <= 0) medianHeight = 12;
            double paragraphGap = Math.Max(medianHeight * 0.75, 8);

            lines = RemoveHeaderFooterLines(lines, page, repeatedHeaders, repeatedFooters);
            if (lines.Count == 0) return BuildVisualBlocks(page, metrics, headerFooter, null);

            var tocBlocks = ExtractTocBlocks(lines, page, metrics, medianHeight, documentRtl, out lines);
            var tableBlocks = ExtractTableBlocks(lines, page, metrics, medianHeight, documentRtl, out lines);
            var visualBlocks = BuildVisualBlocks(page, metrics, headerFooter, tableBlocks);

            int i = 0;
            while (i < lines.Count)
            {
                var line = lines[i];
                string normalized = NormalizeLine(line.Text);
                bool isTop = line.Top <= page.Height * 0.12;
                bool isBottom = line.Bottom >= page.Height * 0.88;
                if ((isTop && repeatedHeaders.Contains(normalized)) ||
                    (isBottom && repeatedFooters.Contains(normalized)) ||
                    ((isTop || isBottom) && IsLikelyPageNumber(normalized)))
                {
                    i++;
                    continue;
                }

                var group = new List<LayoutLine> { line };
                i++;
                while (i < lines.Count)
                {
                    var next = lines[i];
                    string nextNorm = NormalizeLine(next.Text);
                    double gap = next.Top - group[group.Count - 1].Bottom;
                    bool nextEdge = (next.Top <= page.Height * 0.12 && repeatedHeaders.Contains(nextNorm)) ||
                                    (next.Bottom >= page.Height * 0.88 && repeatedFooters.Contains(nextNorm)) ||
                                    ((next.Top <= page.Height * 0.12 || next.Bottom >= page.Height * 0.88) && IsLikelyPageNumber(nextNorm));
                    if (nextEdge) break;
                    if (!AreLineDirectionsCompatible(group[group.Count - 1], next, documentRtl)) break;
                    if (ShouldSplitLayoutLines(group[group.Count - 1], next, page, medianHeight)) break;
                    if (gap > paragraphGap && !LooksLikeContinuation(group[group.Count - 1], next, medianHeight)) break;
                    if (TryParseListMarker(next.Text, out _, out _, out _) && group.Count > 0) break;
                    if (StartsNewParagraph(group[group.Count - 1], next, medianHeight) && group.Count > 0) break;
                    if (LooksLikeHeadingLine(next.Text, medianHeight, next.Height, gap) && group.Count > 0) break;
                    group.Add(next);
                    i++;
                }

                result.Add(MakeBlockFromLines(group, page, metrics, medianHeight, documentRtl));
            }

            result.AddRange(tocBlocks);
            result.AddRange(tableBlocks);
            result.AddRange(visualBlocks);
            return result.OrderBy(b => b.Top).ThenBy(b => b.Left).ToList();
        }

        private static LayoutBlock MakeBlockFromLines(
            IList<LayoutLine> lines,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            double medianHeight,
            bool documentRtl)
        {
            var first = lines[0];
            var lineTexts = lines.Select(l => l.Text.Trim()).Where(t => t.Length > 0).ToList();
            string lineBreakText = string.Join(Environment.NewLine, lineTexts);
            string singleLine = JoinWrappedTextSegments(lineTexts);
            string text = lineBreakText;
            bool rtl = IsDominantRtl(text, documentRtl);
            int numberedHeadingLevel = DetectNumberedHeadingLevel(singleLine, first, lines, page, metrics, medianHeight);
            string marker = "";
            bool numbered = false;
            string itemText = "";
            bool isList = numberedHeadingLevel == 0 && TryParseListMarker(first.Text, out marker, out numbered, out itemText);
            if (isList)
            {
                var rest = new List<string> { itemText };
                rest.AddRange(lines.Skip(1).Select(l => l.Text.Trim()));
                text = JoinWrappedTextSegments(rest.Where(t => t.Length > 0));
            }
            if (!isList)
            {
                marker = "";
                numbered = false;
            }

            bool listingCaption = IsListingCaption(singleLine);
            bool codeBlock = IsCodeBlock(lines, singleLine);
            if (!isList)
                text = codeBlock ? lineBreakText : JoinWrappedTextSegments(lineTexts);
            double height = Median(lines.Select(l => l.Height).ToList());
            double sourceFontSize = Median(lines.Select(l => l.FontSize).Where(s => s > 0).ToList());
            string sourceFont = lines.Select(l => l.FontName).FirstOrDefault(f => !string.IsNullOrWhiteSpace(f));
            string sourceColor = lines.Select(l => l.TextColorHex).FirstOrDefault(c => IsHexColor(c));
            string sourceHighlight = lines.Select(l => l.HighlightHex).FirstOrDefault(c => IsHexColor(c));
            bool sourceBold = lines.Any(l => l.Bold);
            bool sourceItalic = lines.Any(l => l.Italic);
            bool sourceUnderline = lines.Any(l => l.Underline);
            bool heading = !codeBlock && (numberedHeadingLevel > 0 || listingCaption || LooksLikeHeadingLine(singleLine, medianHeight, height, 0));
            // For RTL documents: also treat bold/large centered short lines as headings
            if (!heading && !codeBlock && !isList && rtl)
            {
                bool boldEnough = sourceBold || (sourceFontSize > 0 && sourceFontSize >= medianHeight * 1.18);
                bool shortEnough = singleLine.Length < 120;
                bool centeredBlock = IsCenteredTextBlock(lines, page, metrics, true);
                if (boldEnough && shortEnough && centeredBlock)
                    heading = true;
            }
            bool wideBody = IsLikelyJustifiedParagraph(lines, page, metrics) && !rtl && !isList && !heading && !codeBlock;
            bool shaded = IsShadedOrSpecialBlock(first.SourceType, text, codeBlock);
            double left = lines.Min(l => l.Left);
            double top = lines.Min(l => l.Top);
            double right = lines.Max(l => l.Left + l.Width);
            double bottom = lines.Max(l => l.Bottom);
            var align = DetermineBlockAlignment(lines, page, metrics, rtl, heading, listingCaption, wideBody);

            return new LayoutBlock
            {
                Text = text,
                Kind = codeBlock ? BlockKind.CodeBlock :
                    listingCaption ? BlockKind.ListingCaption :
                    numberedHeadingLevel == 1 ? BlockKind.Heading1 :
                    numberedHeadingLevel == 2 ? BlockKind.Heading2 :
                    numberedHeadingLevel >= 3 ? BlockKind.Heading3 :
                    heading ? (height > medianHeight * 1.45 ? BlockKind.Heading1 : BlockKind.Heading2) :
                    BlockKind.Paragraph,
                IsRtl = rtl,
                Bold = sourceBold || heading || listingCaption,
                Italic = sourceItalic || listingCaption,
                Underline = sourceUnderline,
                FontName = sourceFont,
                FontSizePt = codeBlock && sourceFontSize <= 0 ? 9.5 : sourceFontSize > 0 ? NormalizeFontSize(sourceFontSize, heading, codeBlock) : EstimateFontSize(height, medianHeight, heading),
                Align = align,
                IndentLeft = align == JustificationValues.Center || rtl ? 0 : EstimateLeftIndent(first.Left, metrics),
                IndentRight = align == JustificationValues.Center || !rtl ? 0 : EstimateRightIndent(right, page, metrics),
                HangingTwips = isList ? 360 : 0,
                SpacingBefore = EstimateSpacingBefore(lines, medianHeight, heading, codeBlock),
                SpacingAfter = isList ? 40 : heading || listingCaption ? 160 : codeBlock ? 120 : 80,
                IsListItem = isList,
                IsNumberedList = numbered,
                NumberingId = NumberingIdForMarker(marker, numbered),
                Marker = marker,
                TextColorHex = sourceColor ?? (heading || listingCaption ? "1F4E79" : null),
                HighlightHex = IsMeaningfulFillColor(sourceHighlight) ? sourceHighlight : (shaded ? (codeBlock ? "F3F4F6" : null) : null),
                Left = left,
                Top = top,
                Width = Math.Max(1, right - left),
                Height = Math.Max(1, bottom - top)
            };
        }

        private static List<LayoutLine> BuildLines(PaddleLayoutPage page)
        {
            var blocks = (page.Blocks ?? new List<PaddleLayoutBlock>())
                .Select((b, index) => new { Block = b, Index = index })
                .Where(x => !string.IsNullOrWhiteSpace(x.Block.Text))
                .Select(x => new LayoutLine
                {
                    Text = CleanText(x.Block.Text),
                    Left = x.Block.X,
                    Top = x.Block.Y,
                    Width = Math.Max(1, x.Block.Width),
                    Height = Math.Max(1, x.Block.Height),
                    SourceType = x.Block.Type ?? "text",
                    FontName = x.Block.FontName ?? "",
                    FontSize = x.Block.FontSize,
                    TextColorHex = NormalizeHexColor(x.Block.ColorHex),
                    Bold = x.Block.Bold,
                    Italic = x.Block.Italic,
                    Underline = x.Block.Underline,
                    SourceIndex = x.Index
                })
                .Where(l => !string.IsNullOrWhiteSpace(l.Text))
                .OrderBy(l => l.Top)
                .ThenBy(l => l.Left)
                .ToList();

            ApplyShapeHighlights(blocks, page);
            return OrderLinesForReading(MergeNativeTextSpans(blocks), page);
        }

        private static List<LayoutLine> RemoveHeaderFooterLines(
            List<LayoutLine> lines,
            PaddleLayoutPage page,
            ISet<string> repeatedHeaders,
            ISet<string> repeatedFooters)
        {
            if (lines == null || page == null || page.Height <= 0) return lines ?? new List<LayoutLine>();
            return lines
                .Where(l => !IsDetectedHeaderFooterLine(l, page, repeatedHeaders, repeatedFooters))
                .OrderBy(l => l.Top)
                .ThenBy(l => l.Left)
                .ToList();
        }

        private static bool IsDetectedHeaderFooterLine(
            LayoutLine line,
            PaddleLayoutPage page,
            ISet<string> repeatedHeaders,
            ISet<string> repeatedFooters)
        {
            if (line == null || page == null || page.Height <= 0) return false;
            string normalized = NormalizeLine(line.Text);
            bool top = line.Top <= page.Height * 0.15;
            bool bottom = line.Bottom >= page.Height * 0.84 || line.Top >= page.Height * 0.82;
            if (top && repeatedHeaders != null && repeatedHeaders.Contains(normalized)) return true;
            if (bottom && repeatedFooters != null && repeatedFooters.Contains(normalized)) return true;
            if ((top || bottom) && IsLikelyPageNumber(normalized)) return true;
            return false;
        }

        private static List<LayoutBlock> BuildVisualBlocks(
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            HeaderFooterInfo headerFooter,
            IList<LayoutBlock> tableBlocks)
        {
            var result = new List<LayoutBlock>();
            if (page == null || page.Blocks == null) return result;

            foreach (var source in page.Blocks)
            {
                string type = (source.Type ?? "").Trim().ToLowerInvariant();
                if (type != "image" && type != "separator" && type != "shape") continue;
                if ((type == "separator" || type == "shape") && IsInsideAnyTableBlock(source, tableBlocks))
                    continue;
                bool edgeSeparator = type == "separator" && page.Height > 0 &&
                    (source.Y <= page.Height * 0.15 || source.Y + source.Height >= page.Height * 0.84);
                if (edgeSeparator) continue;

                string fill = NormalizeHexColor(source.FillHex);
                string color = NormalizeHexColor(source.ColorHex);
                if (type == "shape" && !IsMeaningfulFillColor(fill))
                    continue;
                var block = new LayoutBlock
                {
                    Kind = type == "image" ? BlockKind.Image : type == "separator" ? BlockKind.Separator : BlockKind.Shape,
                    ImagePath = source.ImagePath,
                    TextColorHex = color,
                    HighlightHex = fill,
                    Left = source.X,
                    Top = source.Y,
                    Width = Math.Max(1, source.Width),
                    Height = Math.Max(1, source.Height),
                    IndentLeft = EstimateLeftIndent(source.X, metrics),
                    SpacingBefore = 20,
                    SpacingAfter = 40
                };

                if (block.Kind == BlockKind.Image && string.IsNullOrWhiteSpace(block.ImagePath))
                    continue;
                if (block.Kind == BlockKind.Shape && HasTextInsideShape(source, page))
                    continue;
                if (block.Kind == BlockKind.Shape && string.IsNullOrEmpty(block.HighlightHex))
                    continue;

                result.Add(block);
            }

            return result;
        }

        private static bool HasTextInsideShape(PaddleLayoutBlock shape, PaddleLayoutPage page)
        {
            if (shape == null || page == null || page.Blocks == null) return false;
            return page.Blocks.Any(b =>
                !string.IsNullOrWhiteSpace(b.Text) &&
                b.X + b.Width / 2.0 >= shape.X &&
                b.X + b.Width / 2.0 <= shape.X + shape.Width &&
                b.Y + b.Height / 2.0 >= shape.Y &&
                b.Y + b.Height / 2.0 <= shape.Y + shape.Height);
        }

        private static bool IsInsideAnyTableBlock(PaddleLayoutBlock visual, IList<LayoutBlock> tableBlocks)
        {
            if (visual == null || tableBlocks == null || tableBlocks.Count == 0) return false;
            double centerX = visual.X + visual.Width / 2.0;
            double centerY = visual.Y + visual.Height / 2.0;
            foreach (var table in tableBlocks.Where(t => t != null && t.Kind == BlockKind.Table))
            {
                double pad = 4;
                if (centerX >= table.Left - pad && centerX <= table.Left + table.Width + pad &&
                    centerY >= table.Top - pad && centerY <= table.Top + table.Height + pad)
                    return true;
            }
            return false;
        }

        private static bool IsLikelyTextBackgroundShape(PaddleLayoutBlock shape, PaddleLayoutPage page)
        {
            if (shape == null || page == null || page.Width <= 0 || page.Height <= 0) return false;
            if (!IsMeaningfulFillColor(shape.FillHex)) return false;

            double pageArea = Math.Max(1, page.Width * page.Height);
            double shapeArea = Math.Max(1, shape.Width * shape.Height);
            if (shapeArea > pageArea * 0.22) return false;
            if (shape.Width > page.Width * 0.92 && shape.Height > page.Height * 0.18) return false;
            if (shape.Height < 4 || shape.Width < 8) return false;
            return true;
        }

        private static void ApplyShapeHighlights(IList<LayoutLine> lines, PaddleLayoutPage page)
        {
            if (lines == null || page == null || page.Blocks == null) return;
            double medianHeight = Median(lines.Select(l => l.Height).Where(h => h > 0).ToList());
            if (medianHeight <= 0) medianHeight = 12;
            var shapes = page.Blocks
                .Where(b => string.Equals(b.Type, "shape", StringComparison.OrdinalIgnoreCase) &&
                            IsMeaningfulFillColor(b.FillHex) &&
                            IsLikelyTextBackgroundShape(b, page))
                .ToList();
            if (shapes.Count == 0) return;

            foreach (var line in lines)
            {
                foreach (var shape in shapes)
                {
                    double centerX = line.Left + line.Width / 2.0;
                    double centerY = line.Top + line.Height / 2.0;
                    bool inside = centerX >= shape.X && centerX <= shape.X + shape.Width &&
                                  centerY >= shape.Y && centerY <= shape.Y + shape.Height;
                    double overlap = OverlapRatio(line.Left, line.Top, line.Width, line.Height, shape.X, shape.Y, shape.Width, shape.Height);
                    if (!inside && overlap < 0.70)
                        continue;
                    if (!ShouldApplyShapeHighlightToLine(shape, line, lines, medianHeight))
                        continue;
                    if (shape.Height > Math.Max(72, line.Height * 5.5) && overlap < 0.92)
                        continue;

                    line.HighlightHex = NormalizeHexColor(shape.FillHex);
                    break;
                }
            }
        }

        private static bool ShouldApplyShapeHighlightToLine(
            PaddleLayoutBlock shape,
            LayoutLine line,
            IList<LayoutLine> allLines,
            double medianHeight)
        {
            if (shape == null || line == null) return false;
            double verticalOverlap = Math.Max(0, Math.Min(line.Bottom, shape.Y + shape.Height) - Math.Max(line.Top, shape.Y));
            if (verticalOverlap < Math.Min(line.Height, shape.Height) * 0.45)
                return false;

            var inside = allLines == null
                ? new List<LayoutLine>()
                : allLines.Where(l =>
                    l.Left + l.Width / 2.0 >= shape.X &&
                    l.Left + l.Width / 2.0 <= shape.X + shape.Width &&
                    l.Top + l.Height / 2.0 >= shape.Y &&
                    l.Top + l.Height / 2.0 <= shape.Y + shape.Height)
                    .OrderBy(l => l.Top)
                    .ToList();

            int rowCount = CountVisualRows(inside, medianHeight);
            if (rowCount > 1 && shape.Height > Math.Max(medianHeight * 2.8, line.Height * 2.8))
                return false;

            if (shape.Height > Math.Max(48, line.Height * 3.4) && rowCount <= 1)
                return false;

            return true;
        }

        private static int CountVisualRows(IList<LayoutLine> lines, double medianHeight)
        {
            if (lines == null || lines.Count == 0) return 0;
            var centers = new List<double>();
            foreach (var line in lines.OrderBy(l => l.Top))
            {
                double center = line.Top + line.Height / 2.0;
                if (!centers.Any(c => Math.Abs(c - center) <= Math.Max(3, medianHeight * 0.45)))
                    centers.Add(center);
            }
            return centers.Count;
        }

        private static List<LayoutLine> OrderLinesForReading(List<LayoutLine> lines, PaddleLayoutPage page)
        {
            if (lines == null || lines.Count < 12 || page == null || page.Width <= 0)
                return lines == null ? new List<LayoutLine>() : lines.OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();

            double split = page.Width / 2.0;
            var leftColumn = lines.Where(l => l.Left + l.Width / 2.0 < split && l.Left + l.Width < page.Width * 0.62).ToList();
            var rightColumn = lines.Where(l => l.Left + l.Width / 2.0 >= split && l.Left > page.Width * 0.38).ToList();
            if (leftColumn.Count < 4 || rightColumn.Count < 4)
                return lines.OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();

            double leftRight = Percentile(leftColumn.Select(l => l.Left + l.Width).ToList(), 85);
            double rightLeft = Percentile(rightColumn.Select(l => l.Left).ToList(), 15);
            if (rightLeft - leftRight < page.Width * 0.06)
                return lines.OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();

            bool rtl = IsDominantRtl(string.Join(" ", lines.Select(l => l.Text)), false);
            var ordered = new List<LayoutLine>();
            var first = rtl ? rightColumn : leftColumn;
            var second = rtl ? leftColumn : rightColumn;
            ordered.AddRange(first.OrderBy(l => l.Top).ThenBy(l => l.Left));
            ordered.AddRange(second.OrderBy(l => l.Top).ThenBy(l => l.Left));

            var remaining = lines.Except(leftColumn).Except(rightColumn).OrderBy(l => l.Top).ThenBy(l => l.Left);
            ordered.AddRange(remaining);
            return ordered;
        }

        private static List<LayoutBlock> ExtractTocBlocks(
            List<LayoutLine> source,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            double medianHeight,
            bool documentRtl,
            out List<LayoutLine> remaining)
        {
            remaining = source ?? new List<LayoutLine>();
            var result = new List<LayoutBlock>();
            if (source == null || source.Count < 3 || !LooksLikeTocPage(source, page))
                return result;

            var used = new HashSet<LayoutLine>();
            foreach (var line in source.OrderBy(l => l.Top).ThenBy(l => l.Left))
            {
                if (IsTocHeading(line.Text))
                {
                    result.Add(new LayoutBlock
                    {
                        Text = CleanTocHeading(line.Text),
                        Kind = BlockKind.Heading1,
                        Bold = true,
                        FontName = line.FontName,
                        FontSizePt = line.FontSize > 0 ? Math.Max(16, line.FontSize) : 16,
                        TextColorHex = line.TextColorHex ?? "1F4E79",
                        Align = IsCentered(line, page) ? JustificationValues.Center : JustificationValues.Left,
                        SpacingAfter = 240,
                        Left = line.Left,
                        Top = line.Top,
                        Width = line.Width,
                        Height = line.Height
                    });
                    used.Add(line);
                    continue;
                }

                TocEntryParts entry;
                if (!TryParseTocEntry(line.Text, out entry)) continue;
                bool rtl = IsDominantRtl(line.Text, documentRtl);
                result.Add(new LayoutBlock
                {
                    Text = entry.Title,
                    PageNumberText = entry.PageNumber,
                    Kind = BlockKind.TocEntry,
                    IsRtl = rtl,
                    FontName = line.FontName,
                    FontSizePt = line.FontSize > 0 ? NormalizeFontSize(line.FontSize, false, false) : 11,
                    TextColorHex = line.TextColorHex,
                    Align = rtl ? JustificationValues.Right : JustificationValues.Left,
                    IndentLeft = EstimateTocIndent(entry.Title, line, metrics),
                    SpacingAfter = 40,
                    Left = line.Left,
                    Top = line.Top,
                    Width = line.Width,
                    Height = line.Height
                });
                used.Add(line);
            }

            if (result.Count(b => b.Kind == BlockKind.TocEntry) < 3)
            {
                remaining = source;
                return new List<LayoutBlock>();
            }

            remaining = source.Where(l => !used.Contains(l)).OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();
            return result.OrderBy(b => b.Top).ThenBy(b => b.Left).ToList();
        }

        private static bool LooksLikeTocPage(IList<LayoutLine> lines, PaddleLayoutPage page)
        {
            if (lines == null || lines.Count == 0) return false;
            if (lines.Any(l => IsTocHeading(l.Text))) return true;
            int entries = lines.Count(l =>
            {
                TocEntryParts ignored;
                return TryParseTocEntry(l.Text, out ignored);
            });
            return entries >= 5 && entries >= lines.Count * 0.45;
        }

        private static bool IsTocHeading(string text)
        {
            string t = NormalizeLine(text);
            return Regex.IsMatch(t, @"^(table\s+of\s+contents|contents|فهرست|فهرست\s+مطالب)$", RegexOptions.IgnoreCase);
        }

        private static string CleanTocHeading(string text)
        {
            string t = CleanText(text);
            return string.IsNullOrWhiteSpace(t) ? "Table of Contents" : t;
        }

        private static bool TryParseTocEntry(string text, out TocEntryParts entry)
        {
            entry = null;
            string t = CleanText(text);
            if (t.Length < 4 || IsTocHeading(t)) return false;
            var match = Regex.Match(t, @"^(?<title>.+?)\s*(?<leader>(\.{2,}|…{1,}|\u2024{2,}|[-–—]{2,}|\s{3,}))\s*(?<page>\d{1,4}|[ivxlcdmIVXLCDM]{1,8})$");
            if (!match.Success)
                match = Regex.Match(t, @"^(?<title>(\d+(\.\d+)*[\.\)]?\s+|[A-Za-z][\.\)]\s+)?[^\d].{4,}?)\s+(?<page>\d{1,4})$");
            if (!match.Success) return false;

            string title = Regex.Replace(match.Groups["title"].Value.Trim(), @"\s*(\.{2,}|…{1,}|[-–—]{2,})\s*$", "").Trim();
            string page = match.Groups["page"].Value.Trim();
            if (title.Length < 3 || page.Length == 0) return false;
            if (Regex.IsMatch(title, @"[.!?]\s*$") && !Regex.IsMatch(t, @"\.{2,}|…")) return false;

            entry = new TocEntryParts { Title = title, PageNumber = page };
            return true;
        }

        private static int EstimateTocIndent(string title, LayoutLine line, PageLayoutMetrics metrics)
        {
            int baseIndent = EstimateLeftIndent(line == null ? 0 : line.Left, metrics);
            if (Regex.IsMatch(title ?? "", @"^\d+\.\d+")) return baseIndent + 240;
            if (Regex.IsMatch(title ?? "", @"^\d+\.\d+\.\d+")) return baseIndent + 480;
            return baseIndent;
        }

        private static List<LayoutBlock> ExtractTableBlocks(
            List<LayoutLine> source,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            double medianHeight,
            bool documentRtl,
            out List<LayoutLine> remaining)
        {
            remaining = source ?? new List<LayoutLine>();
            var tables = new List<LayoutBlock>();
            if (source == null || source.Count < 4) return tables;

            var rows = GroupLinesIntoRows(source, medianHeight);
            var used = new HashSet<LayoutLine>();
            int i = 0;
            while (i < rows.Count)
            {
                if (!IsTableLikeRow(rows[i], medianHeight))
                {
                    i++;
                    continue;
                }

                var group = new List<List<LayoutLine>>();
                while (i < rows.Count && IsTableLikeRow(rows[i], medianHeight))
                {
                    group.Add(rows[i]);
                    i++;
                }

                if (group.Count < 2 && !group.Any(r => r.Any(IsExplicitTableLine)))
                    continue;

                group = NormalizeTableCandidateRows(group, page, medianHeight);
                if (group.Count < 2 && !group.Any(r => r.Any(IsExplicitTableLine)))
                    continue;
                if (LooksLikeTwoColumnTextGroup(group, page))
                    continue;

                var table = MakeTableBlock(group, page, metrics, medianHeight, documentRtl);
                if (table != null)
                {
                    var captions = FindNearbyTableCaptions(group, source, used, medianHeight, documentRtl);
                    tables.AddRange(captions.Where(c => c.Top <= table.Top));
                    tables.Add(table);
                    tables.AddRange(captions.Where(c => c.Top > table.Top));
                    foreach (var line in group.SelectMany(r => r))
                        used.Add(line);
                    foreach (var caption in captions)
                        foreach (var line in caption.SourceLines ?? new List<LayoutLine>())
                            used.Add(line);
                }
            }

            remaining = source.Where(l => !used.Contains(l)).OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();
            return tables;
        }

        private static List<LayoutBlock> FindNearbyTableCaptions(
            IList<List<LayoutLine>> tableRows,
            IList<LayoutLine> source,
            ISet<LayoutLine> alreadyUsed,
            double medianHeight,
            bool documentRtl)
        {
            var captions = new List<LayoutBlock>();
            if (tableRows == null || source == null) return captions;

            var tableLines = tableRows.SelectMany(r => r).ToList();
            double left = tableLines.Min(l => l.Left);
            double right = tableLines.Max(l => l.Left + l.Width);
            double top = tableLines.Min(l => l.Top);
            double bottom = tableLines.Max(l => l.Bottom);
            double maxDistance = Math.Max(24, medianHeight * 4.0);

            var candidates = source
                .Where(l => (alreadyUsed == null || !alreadyUsed.Contains(l)) && !tableLines.Contains(l) && IsListingCaption(l.Text))
                .Select(l => new
                {
                    Line = l,
                    Distance = l.Bottom <= top ? top - l.Bottom : l.Top >= bottom ? l.Top - bottom : 0,
                    Overlap = Math.Max(0, Math.Min(right, l.Left + l.Width) - Math.Max(left, l.Left))
                })
                .Where(x => x.Distance <= maxDistance && (x.Overlap > 0 || x.Line.Left >= left - 36 && x.Line.Left <= right + 36))
                .OrderBy(x => x.Distance)
                .Take(2)
                .ToList();

            foreach (var candidate in candidates)
                captions.Add(MakeCaptionBlock(candidate.Line, medianHeight, documentRtl));

            return captions;
        }

        private static LayoutBlock MakeCaptionBlock(LayoutLine line, double medianHeight, bool documentRtl)
        {
            bool rtl = IsDominantRtl(line.Text, documentRtl);
            return new LayoutBlock
            {
                Text = line.Text,
                Kind = BlockKind.ListingCaption,
                IsRtl = rtl,
                Bold = true,
                Italic = true,
                FontName = line.FontName,
                FontSizePt = line.FontSize > 0 ? NormalizeFontSize(line.FontSize, false, false) : EstimateFontSize(line.Height, medianHeight, false),
                TextColorHex = line.TextColorHex ?? "1F4E79",
                Align = rtl ? JustificationValues.Right : JustificationValues.Center,
                SpacingBefore = 80,
                SpacingAfter = 80,
                Left = line.Left,
                Top = line.Top,
                Width = line.Width,
                Height = line.Height,
                SourceLines = new List<LayoutLine> { line }
            };
        }

        private static bool LooksLikeTwoColumnTextGroup(IList<List<LayoutLine>> rows, PaddleLayoutPage page)
        {
            if (rows == null || page == null || page.Width <= 0 || rows.Count < 4) return false;
            int twoCellRows = rows.Count(r => r.Count == 2);
            if (twoCellRows < rows.Count * 0.8) return false;

            var cells = rows.Where(r => r.Count == 2).SelectMany(r => r).ToList();
            double averageWidth = cells.Average(c => c.Width);
            double averageTextLength = cells.Average(c => (c.Text ?? "").Trim().Length);
            return averageWidth > page.Width * 0.22 && averageTextLength > 24;
        }

        private static List<List<LayoutLine>> GroupLinesIntoRows(IList<LayoutLine> lines, double medianHeight)
        {
            var rows = new List<List<LayoutLine>>();
            foreach (var line in lines.OrderBy(l => l.Top).ThenBy(l => l.Left))
            {
                double center = line.Top + line.Height / 2.0;
                var row = rows.FirstOrDefault(r =>
                    Math.Abs(center - r.Average(x => x.Top + x.Height / 2.0)) <= Math.Max(3.0, medianHeight * 0.45));
                if (row == null)
                {
                    row = new List<LayoutLine>();
                    rows.Add(row);
                }
                row.Add(line);
            }

            foreach (var row in rows)
                row.Sort((a, b) => a.Left.CompareTo(b.Left));
            return rows.OrderBy(r => r.Min(l => l.Top)).ToList();
        }

        private static bool IsTableLikeRow(IList<LayoutLine> row, double medianHeight)
        {
            if (row == null || row.Count < 2) return false;
            if (row.Any(IsExplicitTableLine)) return true;
            var ordered = row.OrderBy(l => l.Left).ToList();
            int largeGaps = 0;
            for (int i = 1; i < ordered.Count; i++)
            {
                double gap = ordered[i].Left - (ordered[i - 1].Left + ordered[i - 1].Width);
                if (gap > Math.Max(18, medianHeight * 1.4)) largeGaps++;
            }
            return largeGaps >= 1 && ordered.Count >= 2;
        }

        private static bool IsExplicitTableLine(LayoutLine line)
        {
            string t = (line == null ? "" : line.SourceType ?? "").ToLowerInvariant();
            return t.Contains("table") || t.Contains("cell");
        }

        private static List<List<LayoutLine>> NormalizeTableCandidateRows(
            IList<List<LayoutLine>> candidateRows,
            PaddleLayoutPage page,
            double medianHeight)
        {
            var rows = candidateRows == null
                ? new List<List<LayoutLine>>()
                : candidateRows.Where(r => r != null && r.Count >= 2).ToList();
            if (rows.Count == 0) return new List<List<LayoutLine>>();
            if (rows.Any(r => r.Any(IsExplicitTableLine)) && rows.Count <= 2)
                return rows;

            int dominantCount = rows
                .GroupBy(r => Math.Min(8, r.Count))
                .OrderByDescending(g => g.Count())
                .ThenByDescending(g => g.Key)
                .First()
                .Key;
            if (dominantCount < 2) return new List<List<LayoutLine>>();

            var comparable = rows.Where(r => r.Count == dominantCount).ToList();
            if (comparable.Count < 2)
                return rows.Any(r => r.Any(IsExplicitTableLine)) ? rows : new List<List<LayoutLine>>();

            var columnStarts = new List<double>();
            for (int i = 0; i < dominantCount; i++)
            {
                var starts = comparable
                    .Select(r => r.OrderBy(l => l.Left).ElementAt(i).Left)
                    .ToList();
                columnStarts.Add(Median(starts));
            }

            double tolerance = Math.Max(18, medianHeight * 2.4);
            var goodRows = new HashSet<List<LayoutLine>>();
            foreach (var row in rows)
            {
                if (row.Any(IsExplicitTableLine))
                {
                    goodRows.Add(row);
                    continue;
                }

                if (row.Count != dominantCount) continue;
                var ordered = row.OrderBy(l => l.Left).ToList();
                int matchingColumns = 0;
                for (int i = 0; i < dominantCount; i++)
                {
                    if (Math.Abs(ordered[i].Left - columnStarts[i]) <= tolerance)
                        matchingColumns++;
                }

                if (matchingColumns >= dominantCount)
                    goodRows.Add(row);
            }

            var bestRun = new List<List<LayoutLine>>();
            var current = new List<List<LayoutLine>>();
            foreach (var row in rows)
            {
                bool good = goodRows.Contains(row);
                if (good && current.Count > 0)
                {
                    double gap = RowVerticalGap(current[current.Count - 1], row);
                    if (gap > Math.Max(34, medianHeight * 3.2))
                        good = false;
                }

                if (good)
                {
                    current.Add(row);
                    if (current.Count > bestRun.Count)
                        bestRun = new List<List<LayoutLine>>(current);
                }
                else
                {
                    current.Clear();
                }
            }

            if (bestRun.Count >= 2)
                return bestRun;

            return rows.Any(r => r.Any(IsExplicitTableLine)) ? rows : new List<List<LayoutLine>>();
        }

        private static double RowVerticalGap(IList<LayoutLine> previous, IList<LayoutLine> next)
        {
            if (previous == null || next == null || previous.Count == 0 || next.Count == 0) return 0;
            return next.Min(l => l.Top) - previous.Max(l => l.Bottom);
        }

        private static TableRegion DetectTableRegionForRows(
            IList<List<LayoutLine>> rows,
            PaddleLayoutPage page,
            double medianHeight)
        {
            if (rows == null || rows.Count == 0) return null;
            var allLines = rows.SelectMany(r => r).ToList();
            double textLeft = allLines.Min(l => l.Left);
            double textTop = allLines.Min(l => l.Top);
            double textRight = allLines.Max(l => l.Left + l.Width);
            double textBottom = allLines.Max(l => l.Bottom);
            double textWidth = Math.Max(1, textRight - textLeft);
            double padding = Math.Max(6, medianHeight * 0.65);

            var region = new TableRegion
            {
                Left = Math.Max(0, textLeft - padding),
                Top = Math.Max(0, textTop - padding * 0.5),
                Right = textRight + padding,
                Bottom = textBottom + padding * 0.5
            };

            if (page == null || page.Blocks == null)
                return region;

            var separators = page.Blocks
                .Where(b => string.Equals(b.Type, "separator", StringComparison.OrdinalIgnoreCase))
                .Where(b => b.Width >= Math.Max(36, textWidth * 0.58))
                .Where(b => b.Y + b.Height >= textTop - medianHeight * 3.0 && b.Y <= textBottom + medianHeight * 3.0)
                .Where(b => HorizontalOverlap(b.X, b.X + b.Width, textLeft, textRight) >= textWidth * 0.45)
                .OrderBy(b => b.Y)
                .ToList();

            if (separators.Count >= 2)
            {
                region.Left = Math.Max(0, separators.Min(b => b.X));
                region.Right = separators.Max(b => b.X + b.Width);
                region.Top = Math.Max(0, separators.Min(b => b.Y));
                region.Bottom = separators.Max(b => b.Y + Math.Max(1, b.Height));
                region.HasVisualBoundary = true;
                region.RowBoundaries = separators.Select(b => b.Y + b.Height / 2.0).Distinct().OrderBy(y => y).ToList();
                region.BorderColorHex = separators.Select(b => NormalizeHexColor(b.ColorHex)).FirstOrDefault(c => !string.IsNullOrEmpty(c));
            }

            var firstRow = rows.OrderBy(r => r.Min(l => l.Top)).FirstOrDefault();
            var fillShapes = page.Blocks
                .Where(b => string.Equals(b.Type, "shape", StringComparison.OrdinalIgnoreCase) && IsMeaningfulFillColor(b.FillHex))
                .Where(b => b.Width >= Math.Max(36, textWidth * 0.58))
                .Where(b => b.Height <= Math.Max(54, medianHeight * 4.0))
                .Where(b => b.Y + b.Height >= textTop - medianHeight * 1.5 && b.Y <= textBottom + medianHeight * 1.5)
                .Where(b => HorizontalOverlap(b.X, b.X + b.Width, textLeft, textRight) >= textWidth * 0.45)
                .OrderBy(b => b.Y)
                .ToList();

            var headerShape = fillShapes.FirstOrDefault(b => firstRow != null && RowOverlapsBlock(firstRow, b, medianHeight));
            if (headerShape != null)
            {
                region.Left = Math.Max(0, Math.Min(region.Left, headerShape.X));
                region.Right = Math.Max(region.Right, headerShape.X + headerShape.Width);
                region.Top = Math.Min(region.Top, headerShape.Y);
                region.HeaderFillHex = NormalizeHexColor(headerShape.FillHex);
                region.HasVisualBoundary = true;
            }

            if (page.Width > 0)
                region.Right = Math.Min(page.Width, region.Right);
            if (page.Height > 0)
                region.Bottom = Math.Min(page.Height, region.Bottom);
            if (region.Right <= region.Left || region.Bottom <= region.Top)
                return null;
            return region;
        }

        private static bool RowOverlapsBlock(IList<LayoutLine> row, PaddleLayoutBlock block, double medianHeight)
        {
            if (row == null || row.Count == 0 || block == null) return false;
            double rowTop = row.Min(l => l.Top);
            double rowBottom = row.Max(l => l.Bottom);
            double rowCenter = (rowTop + rowBottom) / 2.0;
            if (rowCenter >= block.Y - medianHeight * 0.25 && rowCenter <= block.Y + block.Height + medianHeight * 0.25)
                return true;
            double overlap = Math.Max(0, Math.Min(rowBottom, block.Y + block.Height) - Math.Max(rowTop, block.Y));
            return overlap >= Math.Max(2, Math.Min(rowBottom - rowTop, block.Height) * 0.45);
        }

        private static double HorizontalOverlap(double leftA, double rightA, double leftB, double rightB)
        {
            return Math.Max(0, Math.Min(rightA, rightB) - Math.Max(leftA, leftB));
        }

        private static List<double> EstimateTableRowHeights(
            IList<List<LayoutLine>> rows,
            TableRegion region,
            double medianHeight)
        {
            var heights = new List<double>();
            if (rows == null || rows.Count == 0) return heights;

            var centers = rows
                .Select(r => r.Average(l => l.Top + l.Height / 2.0))
                .ToList();
            for (int i = 0; i < rows.Count; i++)
            {
                double textHeight = rows[i].Max(l => l.Bottom) - rows[i].Min(l => l.Top);
                double top = i == 0
                    ? (region == null ? rows[i].Min(l => l.Top) - medianHeight * 0.35 : region.Top)
                    : (centers[i - 1] + centers[i]) / 2.0;
                double bottom = i == rows.Count - 1
                    ? (region == null ? rows[i].Max(l => l.Bottom) + medianHeight * 0.35 : region.Bottom)
                    : (centers[i] + centers[i + 1]) / 2.0;
                heights.Add(Math.Max(textHeight + medianHeight * 0.55, bottom - top));
            }

            return heights;
        }

        private static string DetectHeaderFillForRow(
            IList<LayoutLine> row,
            TableRegion region,
            PaddleLayoutPage page,
            double medianHeight)
        {
            if (region != null && IsMeaningfulFillColor(region.HeaderFillHex))
                return NormalizeHexColor(region.HeaderFillHex);

            var lineFill = row == null ? null : row
                .Select(l => NormalizeHexColor(l.HighlightHex))
                .FirstOrDefault(c => IsMeaningfulFillColor(c));
            if (IsMeaningfulFillColor(lineFill))
                return lineFill;

            if (row == null || page == null || page.Blocks == null) return null;
            double rowLeft = row.Min(l => l.Left);
            double rowRight = row.Max(l => l.Left + l.Width);
            double rowWidth = Math.Max(1, rowRight - rowLeft);
            var shape = page.Blocks
                .Where(b => string.Equals(b.Type, "shape", StringComparison.OrdinalIgnoreCase) && IsMeaningfulFillColor(b.FillHex))
                .Where(b => RowOverlapsBlock(row, b, medianHeight))
                .Where(b => HorizontalOverlap(b.X, b.X + b.Width, rowLeft, rowRight) >= rowWidth * 0.50)
                .OrderByDescending(b => b.Width)
                .FirstOrDefault();
            return shape == null ? null : NormalizeHexColor(shape.FillHex);
        }

        private static LayoutBlock MakeTableBlock(
            IList<List<LayoutLine>> rows,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            double medianHeight,
            bool documentRtl)
        {
            if (rows == null || rows.Count == 0) return null;
            var region = DetectTableRegionForRows(rows, page, medianHeight);
            if (region != null && region.HasVisualBoundary)
            {
                var boundedRows = rows
                    .Where(r =>
                    {
                        double center = r.Average(l => l.Top + l.Height / 2.0);
                        return center >= region.Top - medianHeight * 0.65 &&
                               center <= region.Bottom + medianHeight * 0.65;
                    })
                    .ToList();
                if (boundedRows.Count >= 2 && boundedRows.Count < rows.Count)
                {
                    rows = boundedRows;
                    region = DetectTableRegionForRows(rows, page, medianHeight);
                }
            }

            double textLeft = rows.SelectMany(r => r).Min(l => l.Left);
            double textTop = rows.SelectMany(r => r).Min(l => l.Top);
            double textRight = rows.SelectMany(r => r).Max(l => l.Left + l.Width);
            double textBottom = rows.SelectMany(r => r).Max(l => l.Bottom);
            double fallbackPadding = Math.Max(6, medianHeight * 0.65);
            double left = region == null ? Math.Max(0, textLeft - fallbackPadding) : region.Left;
            double top = region == null ? Math.Max(0, textTop - fallbackPadding * 0.5) : region.Top;
            double right = region == null ? textRight + fallbackPadding : region.Right;
            double bottom = region == null ? textBottom + fallbackPadding * 0.5 : region.Bottom;
            bool rtl = IsDominantRtl(string.Join(" ", rows.SelectMany(r => r).Select(l => l.Text)), documentRtl);
            var tableAlign = DetermineTableAlignment(left, right, page, metrics, rtl);
            var rowHeights = EstimateTableRowHeights(rows, region, medianHeight);

            var table = new LayoutBlock
            {
                Kind = BlockKind.Table,
                IsRtl = rtl,
                Left = left,
                Top = top,
                Width = Math.Max(1, right - left),
                Height = Math.Max(1, bottom - top),
                Align = tableAlign,
                IndentLeft = tableAlign == JustificationValues.Center ? 0 : EstimateLeftIndent(left, metrics),
                TableWidthTwips = ClampTwips((int)Math.Round(Math.Max(1, right - left) * TwipsPerPoint), 720, metrics == null ? 18000 : metrics.ContentWidthTwips),
                ColumnWidthsTwips = EstimateTableColumnWidthsTwips(rows, left, right, metrics, rtl),
                TableRows = new List<List<LayoutBlock>>()
            };

            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
            {
                bool header = rowIndex == 0 && LooksLikeTableHeader(rows[rowIndex]);
                string headerFill = header ? DetectHeaderFillForRow(rows[rowIndex], region, page, medianHeight) : null;
                var cells = new List<LayoutBlock>();
                var orderedCells = rtl
                    ? rows[rowIndex].OrderByDescending(l => l.Left + l.Width)
                    : rows[rowIndex].OrderBy(l => l.Left);
                foreach (var cellLine in orderedCells)
                {
                    var cell = MakeCellBlock(cellLine, medianHeight, rtl, header, headerFill);
                    if (rowHeights.Count > rowIndex && rowHeights[rowIndex] > 0)
                        cell.Height = rowHeights[rowIndex];
                    cells.Add(cell);
                }
                table.TableRows.Add(cells);
            }

            return table;
        }

        private static LayoutBlock MakeCellBlock(LayoutLine line, double medianHeight, bool rtl, bool header, string headerFill)
        {
            string fill = IsMeaningfulFillColor(headerFill) ? NormalizeHexColor(headerFill) :
                IsMeaningfulFillColor(line.HighlightHex) ? NormalizeHexColor(line.HighlightHex) : null;
            string textColor = line.TextColorHex;
            if (header && IsDarkFill(fill) && !IsLightColor(textColor))
                textColor = "FFFFFF";
            bool cellRtl = IsDominantRtl(line.Text, rtl);

            return new LayoutBlock
            {
                Text = line.Text,
                Kind = BlockKind.Paragraph,
                IsRtl = cellRtl,
                Bold = header || line.Bold,
                Italic = line.Italic,
                Underline = line.Underline,
                FontName = line.FontName,
                FontSizePt = line.FontSize > 0 ? NormalizeFontSize(line.FontSize, header, false) : EstimateFontSize(line.Height, medianHeight, header),
                TextColorHex = textColor,
                HighlightHex = fill,
                Align = cellRtl ? JustificationValues.Right : JustificationValues.Left,
                SpacingAfter = 0,
                Left = line.Left,
                Top = line.Top,
                Width = line.Width,
                Height = line.Height
            };
        }

        private static List<int> EstimateTableColumnWidthsTwips(IList<List<LayoutLine>> rows, double tableLeft, double tableRight, PageLayoutMetrics metrics, bool rtl)
        {
            var usableRows = rows == null ? new List<List<LayoutLine>>() : rows.Where(r => r != null && r.Count > 0).ToList();
            if (usableRows.Count == 0) return new List<int>();

            int columnCount = usableRows.Max(r => r.Count);
            if (columnCount <= 0) return new List<int>();

            double tableWidth = Math.Max(1, tableRight - tableLeft);
            var starts = new List<double>();
            for (int i = 0; i < columnCount; i++)
            {
                var values = usableRows.Where(r => r.Count > i).Select(r => r.OrderBy(l => l.Left).ElementAt(i).Left).ToList();
                starts.Add(values.Count == 0 ? tableLeft + tableWidth * i / columnCount : Median(values));
            }

            var boundaries = new List<double> { tableLeft };
            for (int i = 1; i < columnCount; i++)
                boundaries.Add((starts[i - 1] + starts[i]) / 2.0);
            boundaries.Add(tableRight);

            int tableWidthTwips = ClampTwips((int)Math.Round(tableWidth * TwipsPerPoint), 720, metrics == null ? 18000 : metrics.ContentWidthTwips);
            var widths = new List<int>();
            int assigned = 0;
            for (int i = 0; i < columnCount; i++)
            {
                double colWidth = Math.Max(12, boundaries[i + 1] - boundaries[i]);
                int twips = Math.Max(240, (int)Math.Round(tableWidthTwips * colWidth / tableWidth));
                widths.Add(twips);
                assigned += twips;
            }

            if (widths.Count > 0 && assigned != tableWidthTwips)
                widths[widths.Count - 1] = Math.Max(240, widths[widths.Count - 1] + tableWidthTwips - assigned);
            return widths;
        }

        private static bool LooksLikeTableHeader(IList<LayoutLine> row)
        {
            if (row == null || row.Count == 0) return false;
            if (row.Any(l => l.Bold)) return true;
            int shortCells = row.Count(l => (l.Text ?? "").Trim().Length <= 24);
            return shortCells >= Math.Max(1, row.Count - 1) && row.Any(l => char.IsLetter((l.Text ?? "").FirstOrDefault()));
        }

        private static double OverlapRatio(double ax, double ay, double aw, double ah, double bx, double by, double bw, double bh)
        {
            double x = Math.Max(0, Math.Min(ax + aw, bx + bw) - Math.Max(ax, bx));
            double y = Math.Max(0, Math.Min(ay + ah, by + bh) - Math.Max(ay, by));
            double intersection = x * y;
            double area = Math.Max(1, aw * ah);
            return intersection / area;
        }

        private static PageLayoutMetrics DetectDocumentMetrics(PaddleOcrLayoutResult layout)
        {
            var pages = layout.Pages == null ? new List<PaddleLayoutPage>() : layout.Pages.Where(p => p.Blocks != null && p.Blocks.Count > 0).ToList();
            if (pages.Count == 0) return PageLayoutMetrics.Default();

            double pageWidth = Median(pages.Select(p => p.Width <= 0 ? 612 : p.Width).ToList());
            double pageHeight = Median(pages.Select(p => p.Height <= 0 ? 792 : p.Height).ToList());
            var all = pages.SelectMany(p => p.Blocks)
                .Where(b => !string.IsNullOrWhiteSpace(b.Text) && b.Width > 1 && b.Height > 1)
                .ToList();
            if (all.Count == 0) return PageLayoutMetrics.FromPoints(pageWidth, pageHeight, 72, 72, 72, 72);

            double left = Percentile(all.Select(b => b.X).ToList(), 8);
            double rightEdge = Percentile(all.Select(b => b.X + b.Width).ToList(), 92);
            double top = Percentile(all.Select(b => b.Y).ToList(), 8);
            double bottomEdge = Percentile(all.Select(b => b.Y + b.Height).ToList(), 92);

            double right = Math.Max(36, pageWidth - rightEdge);
            double bottom = Math.Max(36, pageHeight - bottomEdge);
            left = Math.Max(36, left);
            top = Math.Max(36, top);

            return PageLayoutMetrics.FromPoints(pageWidth, pageHeight, left, right, top, bottom);
        }

        private static PageLayoutMetrics BuildMetricsFromPdf(PdfDocument document)
        {
            if (document == null || document.PageCount == 0) return PageLayoutMetrics.Default();
            var size = document.PageSizes[0];
            return PageLayoutMetrics.FromPoints(size.Width, size.Height, 72, 72, 72, 72);
        }

        private static ISet<string> DetectRepeatedEdgeLines(PaddleOcrLayoutResult layout, bool top)
        {
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (layout.Pages == null) return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var page in layout.Pages)
            {
                if (page.Blocks == null || page.Height <= 0) continue;
                var edge = page.Blocks.Where(b =>
                {
                    double y = b.Y + b.Height / 2.0;
                    return top ? y <= page.Height * 0.15 : y >= page.Height * 0.84;
                });
                foreach (var block in edge)
                {
                    string key = NormalizeLine(block.Text);
                    if (key.Length < 2 || IsLikelyPageNumber(key)) continue;
                    counts[key] = counts.ContainsKey(key) ? counts[key] + 1 : 1;
                }
            }

            int pageCount = Math.Max(1, layout.Pages.Count);
            return new HashSet<string>(
                counts.Where(kv => kv.Value >= Math.Max(2, pageCount / 3)).Select(kv => kv.Key),
                StringComparer.OrdinalIgnoreCase);
        }

        private static HeaderFooterInfo DetectHeaderFooterInfo(PaddleOcrLayoutResult layout, ISet<string> headers, ISet<string> footers)
        {
            var info = new HeaderFooterInfo();
            info.HeaderText = BuildRepeatedEdgeText(layout, headers, true);
            info.FooterText = BuildRepeatedEdgeText(layout, footers, false);

            if (layout.Pages != null)
            {
                var headerPageAlignments = new List<JustificationValues>();
                var footerPageAlignments = new List<JustificationValues>();
                var headerTextAlignments = new List<JustificationValues>();
                var footerTextAlignments = new List<JustificationValues>();

                foreach (var page in layout.Pages)
                {
                    if (page.Blocks == null || page.Height <= 0) continue;
                    foreach (var block in page.Blocks)
                    {
                        string text = NormalizeLine(block.Text);
                        double mid = block.Y + block.Height / 2.0;
                        bool top = mid <= page.Height * 0.15;
                        bool bottom = mid >= page.Height * 0.84;
                        if (IsLikelyPageNumber(text))
                        {
                            if (top)
                            {
                                info.HeaderPageNumber = true;
                                headerPageAlignments.Add(DetectHorizontalAlignment(block.X, block.Width, page.Width));
                            }
                            if (bottom)
                            {
                                info.FooterPageNumber = true;
                                footerPageAlignments.Add(DetectHorizontalAlignment(block.X, block.Width, page.Width));
                            }
                        }
                        else if (top && headers != null && headers.Contains(text))
                        {
                            headerTextAlignments.Add(DetectHorizontalAlignment(block.X, block.Width, page.Width));
                        }
                        else if (bottom && footers != null && footers.Contains(text))
                        {
                            footerTextAlignments.Add(DetectHorizontalAlignment(block.X, block.Width, page.Width));
                        }
                    }

                    foreach (var block in page.Blocks)
                    {
                        if (!string.Equals(block.Type, "separator", StringComparison.OrdinalIgnoreCase)) continue;
                        double mid = block.Y + block.Height / 2.0;
                        if (mid <= page.Height * 0.15) info.HeaderSeparatorLine = true;
                        if (mid >= page.Height * 0.84) info.FooterSeparatorLine = true;
                    }
                }

                info.HeaderTextAlign = MostCommonAlignment(headerTextAlignments, JustificationValues.Left);
                info.FooterTextAlign = MostCommonAlignment(footerTextAlignments, JustificationValues.Left);
                info.HeaderPageNumberAlign = MostCommonAlignment(headerPageAlignments, JustificationValues.Center);
                info.FooterPageNumberAlign = MostCommonAlignment(footerPageAlignments, JustificationValues.Right);
            }
            return info;
        }

        private static string BuildRepeatedEdgeText(PaddleOcrLayoutResult layout, ISet<string> repeated, bool top)
        {
            if (layout == null || layout.Pages == null || repeated == null || repeated.Count == 0) return "";

            var candidates = new Dictionary<string, Tuple<string, int, double>>(StringComparer.OrdinalIgnoreCase);
            foreach (var page in layout.Pages)
            {
                if (page.Blocks == null || page.Height <= 0) continue;
                foreach (var block in page.Blocks)
                {
                    if (string.IsNullOrWhiteSpace(block.Text)) continue;
                    string key = NormalizeLine(block.Text);
                    if (!repeated.Contains(key) || IsLikelyPageNumber(key)) continue;
                    double mid = block.Y + block.Height / 2.0;
                    bool inZone = top ? mid <= page.Height * 0.15 : mid >= page.Height * 0.84;
                    if (!inZone) continue;

                    Tuple<string, int, double> current;
                    if (!candidates.TryGetValue(key, out current))
                        candidates[key] = Tuple.Create(CleanText(block.Text), 1, block.Y);
                    else
                        candidates[key] = Tuple.Create(current.Item1, current.Item2 + 1, Math.Min(current.Item3, block.Y));
                }
            }

            return string.Join("   ",
                candidates
                    .OrderByDescending(kv => kv.Value.Item2)
                    .ThenBy(kv => kv.Value.Item3)
                    .Take(2)
                    .Select(kv => kv.Value.Item1));
        }

        private static JustificationValues DetectHorizontalAlignment(double x, double width, double pageWidth)
        {
            if (pageWidth <= 0) return JustificationValues.Left;
            double center = x + width / 2.0;
            if (center < pageWidth * 0.36) return JustificationValues.Left;
            if (center > pageWidth * 0.64) return JustificationValues.Right;
            return JustificationValues.Center;
        }

        private static JustificationValues DetermineBlockAlignment(
            IList<LayoutLine> lines,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            bool rtl,
            bool heading,
            bool listingCaption,
            bool wideBody)
        {
            if (IsCenteredTextBlock(lines, page, metrics, heading || listingCaption))
                return JustificationValues.Center;
            // Check if RTL block looks like a justified (full-width) body paragraph
            bool rtlWideBody = rtl && !heading && !listingCaption && IsLikelyRtlJustifiedParagraph(lines, page, metrics);
            if (rtlWideBody) return JustificationValues.Both;
            if (rtl) return JustificationValues.Right;
            if (wideBody) return JustificationValues.Both;
            return JustificationValues.Left;
        }

        private static bool IsLikelyRtlJustifiedParagraph(IList<LayoutLine> lines, PaddleLayoutPage page, PageLayoutMetrics metrics)
        {
            if (lines == null || lines.Count < 2) return false;
            double contentWidth = metrics != null && metrics.ContentWidthPoints > 0
                ? metrics.ContentWidthPoints
                : page != null && page.Width > 0 ? page.Width * 0.74 : 420;
            // Check that non-last lines are close to full width
            var nonLast = lines.Take(Math.Max(1, lines.Count - 1)).ToList();
            int full = nonLast.Count(l => l.Width >= contentWidth * 0.78);
            return full >= Math.Max(1, nonLast.Count - 1);
        }

        private static bool IsCenteredTextBlock(
            IList<LayoutLine> lines,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            bool displayLine)
        {
            if (lines == null || lines.Count == 0 || page == null || page.Width <= 0) return false;
            double pageCenter = page.Width / 2.0;
            // Use a slightly wider tolerance for RTL documents; official letterheads and
            // stamps are often offset slightly from perfect center.
            bool hasRtl = lines.Any(l => ContainsArabicScript(l.Text));
            double tolerance = page.Width * (hasRtl ? 0.10 : 0.075);
            var centers = lines.Select(l => l.Left + l.Width / 2.0).ToList();
            if (centers.Any(c => Math.Abs(c - pageCenter) > tolerance)) return false;

            if (lines.Count == 1)
                return displayLine || lines[0].Width < page.Width * 0.78;

            double leftSpread = lines.Max(l => l.Left) - lines.Min(l => l.Left);
            double rightSpread = lines.Max(l => l.Left + l.Width) - lines.Min(l => l.Left + l.Width);
            double contentWidth = metrics == null || metrics.ContentWidthPoints <= 0 ? page.Width * 0.76 : metrics.ContentWidthPoints;
            double maxWidth = lines.Max(l => l.Width);

            if (leftSpread > Math.Max(8, page.Width * 0.025) || rightSpread > Math.Max(8, page.Width * 0.025))
                return true;
            return displayLine && maxWidth < contentWidth * 0.94;
        }

        private static JustificationValues DetermineTableAlignment(
            double left,
            double right,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            bool rtl)
        {
            if (page != null && page.Width > 0)
            {
                double center = (left + right) / 2.0;
                double tableWidth = Math.Max(1, right - left);
                if (Math.Abs(center - page.Width / 2.0) <= page.Width * 0.06 && tableWidth < page.Width * 0.92)
                    return JustificationValues.Center;
            }
            if (rtl) return JustificationValues.Right;
            return JustificationValues.Left;
        }

        private static JustificationValues MostCommonAlignment(IList<JustificationValues> values, JustificationValues fallback)
        {
            if (values == null || values.Count == 0) return fallback;
            return values
                .GroupBy(v => v)
                .OrderByDescending(g => g.Count())
                .ThenBy(g => g.Key == fallback ? 0 : 1)
                .First()
                .Key;
        }

        private static void AppendBlock(Body body, LayoutBlock blk)
        {
            if (string.IsNullOrWhiteSpace(blk.Text)) return;

            var p = new Paragraph();
            var pPr = new ParagraphProperties();
            if (blk.Kind == BlockKind.Heading1) pPr.Append(new ParagraphStyleId { Val = "Heading1" });
            else if (blk.Kind == BlockKind.Heading2) pPr.Append(new ParagraphStyleId { Val = "Heading2" });
            else if (blk.Kind == BlockKind.Heading3) pPr.Append(new ParagraphStyleId { Val = "Heading3" });
            else if (blk.Kind == BlockKind.ListingCaption) pPr.Append(new ParagraphStyleId { Val = "ListingCaption" });
            else if (blk.Kind == BlockKind.CodeBlock) pPr.Append(new ParagraphStyleId { Val = "CodeBlock" });
            else if (blk.IsListItem) pPr.Append(new ParagraphStyleId { Val = "ListParagraph" });
            if (blk.Kind == BlockKind.Heading1 || blk.Kind == BlockKind.Heading2 || blk.Kind == BlockKind.Heading3 || blk.Kind == BlockKind.ListingCaption)
                pPr.Append(new KeepNext(), new KeepLines());

            if (blk.IsListItem)
            {
                pPr.Append(new NumberingProperties(
                    new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = blk.NumberingId <= 0 ? (blk.IsNumberedList ? 2 : 1) : blk.NumberingId }));
            }

            if (!string.IsNullOrEmpty(blk.HighlightHex))
                pPr.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = blk.HighlightHex });
            if (blk.IsRtl) pPr.Append(new BiDi());
            pPr.Append(new SpacingBetweenLines
            {
                Before = Math.Max(0, blk.SpacingBefore).ToString(),
                After = Math.Max(0, blk.SpacingAfter).ToString(),
                Line = blk.Kind == BlockKind.CodeBlock ? "240" : "276",
                LineRule = LineSpacingRuleValues.Auto
            });

            int left = Math.Max(0, blk.IndentLeft);
            int right = Math.Max(0, blk.IndentRight);
            int hanging = Math.Max(0, blk.HangingTwips);
            if (left > 0 || right > 0 || hanging > 0)
            {
                var indentation = new Indentation { Hanging = hanging > 0 ? hanging.ToString() : null };
                if (blk.IsRtl)
                    indentation.Right = right.ToString();
                else
                    indentation.Left = left.ToString();
                pPr.Append(indentation);
            }

            pPr.Append(new Justification { Val = blk.Align });
            // Add paragraph mark run properties for RTL; Word uses these to set the base paragraph direction.
            if (blk.IsRtl)
                pPr.Append(new ParagraphMarkRunProperties(new RightToLeftText()));

            p.Append(pPr);

            AppendTextRuns(p, blk);
            body.Append(p);
        }

        private static void AppendLayoutBlock(Body body, MainDocumentPart main, LayoutBlock block, PageLayoutMetrics metrics)
        {
            if (block == null) return;
            if (block.Kind == BlockKind.Table)
                AppendTable(body, block);
            else if (block.Kind == BlockKind.TocEntry)
                AppendTocEntry(body, block, metrics);
            else if (block.Kind == BlockKind.Image)
                AppendImageBlock(body, main, block, metrics);
            else if (block.Kind == BlockKind.Separator)
                AppendSeparator(body, block);
            else if (block.Kind == BlockKind.Shape)
                AppendShapeBlock(body, block);
            else
                AppendBlock(body, block);
        }

        private static void AppendPageBreak(Body body)
        {
            body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
        }

        private static void AppendTocEntry(Body body, LayoutBlock block, PageLayoutMetrics metrics)
        {
            if (block == null || string.IsNullOrWhiteSpace(block.Text)) return;

            int tabPosition = Math.Max(1440, metrics == null ? 9000 : metrics.ContentWidthTwips);
            var pPr = new ParagraphProperties(
                new ParagraphStyleId { Val = "TOCEntry" },
                new Tabs(new TabStop
                {
                    Val = block.IsRtl ? TabStopValues.Left : TabStopValues.Right,
                    Leader = TabStopLeaderCharValues.Dot,
                    Position = tabPosition
                }));
            if (block.IsRtl) pPr.Append(new BiDi());
            pPr.Append(new SpacingBetweenLines
                {
                    Before = Math.Max(0, block.SpacingBefore).ToString(),
                    After = Math.Max(0, block.SpacingAfter).ToString(),
                    Line = "240",
                    LineRule = LineSpacingRuleValues.Auto
                });
            if (block.IndentLeft > 0) pPr.Append(new Indentation { Left = block.IndentLeft.ToString() });
            pPr.Append(new Justification { Val = block.IsRtl ? JustificationValues.Right : JustificationValues.Left });
            if (block.IsRtl) pPr.Append(new ParagraphMarkRunProperties(new RightToLeftText()));

            var p = new Paragraph(pPr);
            AppendTextRuns(p, block);
            p.Append(new Run(new TabChar()));
            var pageBlock = CloneBlockForText(block, block.PageNumberText);
            pageBlock.IsRtl = IsDominantRtl(block.PageNumberText, false);
            AppendTextRuns(p, pageBlock);
            body.Append(p);
        }

        private static RunProperties BuildRunProperties(LayoutBlock blk)
        {
            return BuildRunProperties(blk, blk != null && blk.IsRtl);
        }

        private static RunProperties BuildRunProperties(LayoutBlock blk, bool runRtl)
        {
            var rPr = new RunProperties();
            string font;
            if (blk.Kind == BlockKind.CodeBlock)
                font = "Consolas";
            else if (runRtl)
                font = ResolveRtlFont(blk.FontName);
            else
                font = MapWordFont(blk.FontName, blk.Kind);

            rPr.Append(new RunFonts
            {
                Ascii = runRtl ? "Tahoma" : font,   // Ascii for any LTR chars in an RTL run
                HighAnsi = runRtl ? "Tahoma" : font,
                ComplexScript = font                 // ComplexScript is what Word uses for Arabic/Persian
            });

            if (blk.Bold) rPr.Append(new Bold(), new BoldComplexScript());
            if (blk.Italic) rPr.Append(new Italic(), new ItalicComplexScript());
            string color = NormalizeHexColor(blk.TextColorHex);
            if (!string.IsNullOrEmpty(color))
                rPr.Append(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color });
            int halfPoints = Math.Max(16, (int)Math.Round(blk.FontSizePt * 2));
            rPr.Append(new FontSize { Val = halfPoints.ToString() });
            rPr.Append(new FontSizeComplexScript { Val = halfPoints.ToString() });
            if (blk.Underline) rPr.Append(new Underline { Val = UnderlineValues.Single });
            if (runRtl) rPr.Append(new RightToLeftText());
            // Set language for RTL runs so Word uses the Persian/Arabic text shaping engine.
            if (runRtl)
                rPr.Append(new Languages { Bidi = "fa-IR" });
            return rPr;
        }

        private static readonly HashSet<string> KnownPersianFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Tahoma", "Arial", "Calibri", "Times New Roman", "Segoe UI",
            "B Nazanin", "B Mitra", "B Titr", "B Yekan", "B Koodak", "B Traffic",
            "Naskh", "Traditional Arabic", "Arabic Typesetting", "Simplified Arabic",
            "Scheherazade", "Amiri", "Lateef", "Harmattan", "Reem Kufi",
            "PDMS Saleem", "Jameel Noori Nastaleeq", "Nafees Web Naskh"
        };

        private static string ResolveRtlFont(string sourceFont)
        {
            if (string.IsNullOrWhiteSpace(sourceFont)) return "Tahoma";
            // If the source font is already suitable for Arabic/Persian, use it
            if (KnownPersianFonts.Contains(sourceFont.Trim())) return sourceFont.Trim();
            // If it looks like a Persian font by name pattern
            string lower = sourceFont.ToLowerInvariant();
            if (lower.StartsWith("b ") || lower.Contains("naskh") || lower.Contains("arabic") ||
                lower.Contains("persian") || lower.Contains("farsi") || lower.Contains("dari"))
                return sourceFont.Trim();
            // Otherwise fall back to a reliable RTL font
            return "Tahoma";
        }

        private static LayoutBlock CloneBlockForText(LayoutBlock source, string text)
        {
            return new LayoutBlock
            {
                Text = text,
                Kind = source.Kind,
                IsRtl = source.IsRtl,
                Bold = source.Bold,
                Italic = source.Italic,
                Underline = source.Underline,
                FontName = source.FontName,
                FontSizePt = source.FontSizePt,
                TextColorHex = source.TextColorHex,
                IndentRight = source.IndentRight
            };
        }

        private static void AppendTable(Body body, LayoutBlock block)
        {
            var table = new Table();
            int tableWidth = block != null && block.TableWidthTwips > 0 ? block.TableWidthTwips : 0;
            int indent = block == null || block.Align == JustificationValues.Center ? 0 : block.IndentLeft;
            var tableProps = new TableProperties(
                new TableStyle { Val = "TableGrid" },
                new TableWidth { Width = tableWidth > 0 ? tableWidth.ToString() : "0", Type = tableWidth > 0 ? TableWidthUnitValues.Dxa : TableWidthUnitValues.Auto },
                new TableIndentation { Width = indent, Type = TableWidthUnitValues.Dxa },
                new TableLayout { Type = TableLayoutValues.Fixed },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                    new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                    new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                    new RightBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "D9D9D9" },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "D9D9D9" }));
            if (block != null && block.Align == JustificationValues.Center)
                tableProps.Append(new TableJustification { Val = TableRowAlignmentValues.Center });
            else if (block != null && (block.Align == JustificationValues.Right || block.IsRtl))
                tableProps.Append(new TableJustification { Val = TableRowAlignmentValues.Right });
            if (block != null && block.IsRtl)
                tableProps.Append(new BiDiVisual());
            table.Append(tableProps);

            if (block != null && block.ColumnWidthsTwips != null && block.ColumnWidthsTwips.Count > 0)
                table.Append(new TableGrid(block.ColumnWidthsTwips.Select(w => new GridColumn { Width = Math.Max(240, w).ToString() })));

            if (block != null && block.TableRows != null && block.TableRows.Count > 0)
            {
                foreach (var sourceRow in block.TableRows)
                {
                    var row = new TableRow();
                    int rowHeight = sourceRow.Count == 0 ? 0 : Math.Max(180, (int)Math.Round(sourceRow.Max(c => c.Height) * TwipsPerPoint * 1.15));
                    if (rowHeight > 0)
                        row.Append(new TableRowProperties(new TableRowHeight { Val = (UInt32Value)(uint)rowHeight, HeightType = HeightRuleValues.AtLeast }));
                    for (int cellIndex = 0; cellIndex < sourceRow.Count; cellIndex++)
                    {
                        var cellBlock = sourceRow[cellIndex];
                        var cell = new TableCell();
                        int cellWidth = block.ColumnWidthsTwips != null && block.ColumnWidthsTwips.Count > cellIndex
                            ? block.ColumnWidthsTwips[cellIndex]
                            : 0;
                        var cellProps = new TableCellProperties(
                            new TableCellWidth { Width = cellWidth > 0 ? cellWidth.ToString() : null, Type = cellWidth > 0 ? TableWidthUnitValues.Dxa : TableWidthUnitValues.Auto },
                            new TableCellMargin(
                                new TopMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                                new BottomMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                                new LeftMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                                new RightMargin { Width = "80", Type = TableWidthUnitValues.Dxa }));
                        if (!string.IsNullOrEmpty(cellBlock.HighlightHex))
                            cellProps.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = cellBlock.HighlightHex });
                        cell.Append(cellProps);
                        cell.Append(BuildCellParagraph(cellBlock));
                        row.Append(cell);
                    }
                    table.Append(row);
                }
            }
            else if (block != null)
            {
                var row = new TableRow();
                foreach (var cellText in Regex.Split(block.Text ?? "", @"\s{2,}|\t").Where(s => s.Trim().Length > 0))
                {
                    var cell = new TableCell();
                    cell.Append(new TableCellProperties(new TableCellWidth { Type = TableWidthUnitValues.Auto }));
                    cell.Append(BuildCellParagraph(cellText.Trim(), block.IsRtl));
                    row.Append(cell);
                }
                table.Append(row);
            }
            body.Append(table);
        }

        private static Paragraph BuildCellParagraph(LayoutBlock block)
        {
            var p = new Paragraph();
            var pPr = new ParagraphProperties();
            if (block.IsRtl) pPr.Append(new BiDi());
            pPr.Append(new Justification { Val = block.Align });
            if (block.IsRtl) pPr.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            p.Append(pPr);
            AppendTextRuns(p, block);
            return p;
        }

        private static Paragraph BuildCellParagraph(string text, bool rtl)
        {
            var p = new Paragraph();
            var block = MakePlainTextBlock(text, rtl);
            var pPr = new ParagraphProperties();
            if (block.IsRtl) pPr.Append(new BiDi());
            pPr.Append(new Justification { Val = block.Align });
            if (block.IsRtl) pPr.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            p.Append(pPr);
            AppendTextRuns(p, block);
            return p;
        }

        private static void AppendPageImage(Body body, MainDocumentPart main, Bitmap bmp, int id, PageLayoutMetrics metrics)
        {
            if (bmp == null) return;
            ImagePart part = main.AddImagePart(ImagePartType.Png);
            using (var ms = new MemoryStream())
            {
                using (var flattened = FlattenOnWhite(bmp))
                    flattened.Save(ms, ImageFormat.Png);
                ms.Position = 0;
                part.FeedData(ms);
            }

            double widthInches = metrics == null
                ? 7.0
                : metrics.ContentWidthTwips / 1440.0;
            widthInches = Math.Max(1.0, Math.Min(13.0, widthInches));
            long widthEmu = (long)(widthInches * EmusPerInch);
            long heightEmu = (long)(widthEmu * (double)bmp.Height / Math.Max(1, bmp.Width));
            string relId = main.GetIdOfPart(part);
            var drawing = new Drawing(
                new DW.Inline(
                    new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                    new DW.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
                    new DW.DocProperties { Id = (UInt32Value)(uint)id, Name = "PDF page " + id },
                    new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                    new A.Graphic(new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = (UInt32Value)0U, Name = "page.png" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
                { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });

            body.Append(new Paragraph(new Run(drawing)));
        }

        private static Bitmap FlattenOnWhite(Bitmap source)
        {
            var flattened = new Bitmap(source.Width, source.Height, PixelFormat.Format24bppRgb);
            using (var g = Graphics.FromImage(flattened))
            {
                g.Clear(System.Drawing.Color.White);
                g.DrawImage(source, 0, 0, source.Width, source.Height);
            }
            return flattened;
        }

        private static void AppendImageBlock(Body body, MainDocumentPart main, LayoutBlock block, PageLayoutMetrics metrics)
        {
            if (block == null || string.IsNullOrWhiteSpace(block.ImagePath) || !File.Exists(block.ImagePath)) return;

            ImagePartType partType = ImagePartType.Png;
            string ext = Path.GetExtension(block.ImagePath).ToLowerInvariant();
            if (ext == ".jpg" || ext == ".jpeg") partType = ImagePartType.Jpeg;

            ImagePart part = main.AddImagePart(partType);
            using (var fs = File.OpenRead(block.ImagePath))
                part.FeedData(fs);

            double widthPoints = block.Width > 0 ? block.Width : metrics.ContentWidthPoints;
            double maxWidthPoints = Math.Max(72, metrics.ContentWidthPoints);
            widthPoints = Math.Max(24, Math.Min(maxWidthPoints, widthPoints));
            double heightPoints = block.Height > 0 ? block.Height * (widthPoints / Math.Max(1, block.Width)) : widthPoints * 0.65;
            long widthEmu = (long)Math.Round(widthPoints * 12700);
            long heightEmu = (long)Math.Round(Math.Max(12, heightPoints) * 12700);
            string relId = main.GetIdOfPart(part);
            uint docId = (uint)Math.Max(1, Math.Min(int.MaxValue, (int)Math.Round(block.Top + block.Left + 1)));

            var pPr = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = Math.Max(0, block.SpacingBefore).ToString(),
                    After = Math.Max(0, block.SpacingAfter).ToString()
                });
            int indent = Math.Max(0, block.IndentLeft);
            if (indent > 0) pPr.Append(new Indentation { Left = indent.ToString() });

            var drawing = new Drawing(
                new DW.Inline(
                    new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                    new DW.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
                    new DW.DocProperties { Id = (UInt32Value)docId, Name = "PDF image" },
                    new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                    new A.Graphic(new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = (UInt32Value)0U, Name = Path.GetFileName(block.ImagePath) },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
                { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });

            body.Append(new Paragraph(pPr, new Run(drawing)));
        }

        private static void AppendSeparator(Body body, LayoutBlock block)
        {
            string color = NormalizeHexColor(block == null ? null : block.TextColorHex) ?? "808080";
            var pPr = new ParagraphProperties(
                new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = 6, Color = color }),
                new SpacingBetweenLines
                {
                    Before = Math.Max(0, block == null ? 0 : block.SpacingBefore).ToString(),
                    After = Math.Max(0, block == null ? 0 : block.SpacingAfter).ToString()
                });
            if (block != null && block.IndentLeft > 0)
                pPr.Append(new Indentation { Left = block.IndentLeft.ToString() });
            body.Append(new Paragraph(pPr));
        }

        private static void AppendShapeBlock(Body body, LayoutBlock block)
        {
            if (block == null || string.IsNullOrEmpty(block.HighlightHex)) return;
            var pPr = new ParagraphProperties(
                new Shading { Val = ShadingPatternValues.Clear, Fill = block.HighlightHex },
                new SpacingBetweenLines
                {
                    Before = Math.Max(0, block.SpacingBefore).ToString(),
                    After = Math.Max(0, Math.Max(block.SpacingAfter, (int)Math.Round(block.Height * TwipsPerPoint * 0.35))).ToString()
                });
            if (block.IndentLeft > 0)
                pPr.Append(new Indentation { Left = block.IndentLeft.ToString() });
            body.Append(new Paragraph(pPr, new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve })));
        }

        private static void BuildStyles(MainDocumentPart main, bool rtl)
        {
            var styles = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
            styles.Styles = new Styles();

            // Document-wide run defaults are critical for Persian/Arabic: set ComplexScript font
            // and language so Word uses the correct shaping engine for all paragraphs.
            var docDefaults = new DocDefaults();
            var rPrDefault = new RunPropertiesDefault(new RunPropertiesBaseStyle(
                new RunFonts
                {
                    Ascii = "Calibri",
                    HighAnsi = "Calibri",
                    ComplexScript = rtl ? "Tahoma" : "Calibri"
                },
                new FontSize { Val = "22" },
                new FontSizeComplexScript { Val = "22" },
                new Languages
                {
                    Val = "en-US",
                    Bidi = rtl ? "fa-IR" : "en-US"    // fa-IR = Farsi; tells Word to use Persian shaping
                }));
            docDefaults.Append(rPrDefault);
            if (rtl)
            {
                // Paragraph-level defaults for RTL documents: bidi paragraph direction
                var pPrDefault = new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(new BiDi()));
                docDefaults.Append(pPrDefault);
            }
            styles.Styles.Append(docDefaults);

            styles.Styles.Append(MakeParagraphStyle("Normal", "Normal", 22, false, null, null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("Heading1", "Heading 1", 32, true, "1F4E79", null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("Heading2", "Heading 2", 26, true, "1F4E79", null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("Heading3", "Heading 3", 24, true, "0F3460", null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("ListingCaption", "Caption", 21, true, "1F4E79", null, true, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("CodeBlock", "Code Block", 19, false, "1F2937", "F3F4F6", rtl: false));
            styles.Styles.Append(MakeParagraphStyle("TOCEntry", "TOC Entry", 22, false, null, null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("ListParagraph", "List Paragraph", 22, false, null, null, rtl: rtl));
            styles.Styles.Append(MakeParagraphStyle("Footer", "Footer", 18, false, "404040", null, rtl: rtl));
            styles.Styles.Save();
        }

        private static void BuildDocumentSettings(MainDocumentPart main, bool rtl)
        {
            if (!rtl) return;
            var settingsPart = main.DocumentSettingsPart ?? main.AddNewPart<DocumentSettingsPart>();
            settingsPart.Settings = new Settings(
                new EvenAndOddHeaders(),
                new Compatibility(new CompatibilitySetting
                {
                    Name = CompatSettingNameValues.CompatibilityMode,
                    Uri = "http://schemas.microsoft.com/office/word",
                    Val = "15"
                }));
            settingsPart.Settings.Save();
        }

        private static Style MakeParagraphStyle(string id, string name, int fontHalfPoints, bool bold, string color, string fill, bool italic = false, bool rtl = false)
        {
            var style = new Style { Type = StyleValues.Paragraph, StyleId = id };
            style.Append(new StyleName { Val = name });
            var pPr = new StyleParagraphProperties();
            if (!string.IsNullOrEmpty(fill))
                pPr.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = fill });
            if (rtl && id != "CodeBlock")
                pPr.Append(new BiDi());
            pPr.Append(new SpacingBetweenLines { Before = "80", After = "80" });
            if (rtl && id != "CodeBlock")
                pPr.Append(new Justification { Val = JustificationValues.Right });
            style.Append(pPr);
            string complexFont = id == "CodeBlock" ? "Consolas" : rtl ? "Tahoma" : "Calibri";
            var rPr = new StyleRunProperties();
            rPr.Append(new RunFonts
                {
                    Ascii = id == "CodeBlock" ? "Consolas" : "Calibri",
                    HighAnsi = id == "CodeBlock" ? "Consolas" : "Calibri",
                    ComplexScript = complexFont
                });
            if (bold) rPr.Append(new Bold(), new BoldComplexScript());
            if (italic) rPr.Append(new Italic(), new ItalicComplexScript());
            if (!string.IsNullOrEmpty(color)) rPr.Append(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color });
            rPr.Append(new FontSize { Val = fontHalfPoints.ToString() });
            rPr.Append(new FontSizeComplexScript { Val = fontHalfPoints.ToString() });
            if (rtl && id != "CodeBlock")
                rPr.Append(new Languages { Bidi = "fa-IR" });
            style.Append(rPr);
            return style;
        }

        private static void BuildNumbering(MainDocumentPart main)
        {
            var part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
            var numbering = new Numbering();

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "\u2022" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 1 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Decimal },
                    new LevelText { Val = "%1." },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 2 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "-" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 3 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "\u25A0" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 4 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "\u25CB" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 5 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Decimal },
                    new LevelText { Val = "%1)" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 6 });

            numbering.Append(new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Decimal },
                    new LevelText { Val = "(%1)" },
                    new ParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 7 });

            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 1 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 2 }) { NumberID = 2 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 3 }) { NumberID = 3 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 4 }) { NumberID = 4 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 5 }) { NumberID = 5 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 6 }) { NumberID = 6 });
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 7 }) { NumberID = 7 });
            part.Numbering = numbering;
            part.Numbering.Save();
        }

        private static void AppendSectionProps(Body body, PageLayoutMetrics metrics, MainDocumentPart main, HeaderFooterInfo info, bool rtl = false)
        {
            var section = new SectionProperties();
            if (info != null && (!string.IsNullOrWhiteSpace(info.HeaderText) || info.HeaderPageNumber))
            {
                var headerPart = main.AddNewPart<HeaderPart>();
                headerPart.Header = BuildHeaderFooterContainer(
                    new Header(),
                    info.HeaderText,
                    info.HeaderPageNumber,
                    info.HeaderTextAlign,
                    info.HeaderPageNumberAlign,
                    false,
                    info.HeaderSeparatorLine);
                headerPart.Header.Save();
                section.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) });
            }

            if (info != null && (!string.IsNullOrWhiteSpace(info.FooterText) || info.FooterPageNumber))
            {
                var footerPart = main.AddNewPart<FooterPart>();
                footerPart.Footer = BuildHeaderFooterContainer(
                    new Footer(),
                    info.FooterText,
                    info.FooterPageNumber,
                    info.FooterTextAlign,
                    info.FooterPageNumberAlign,
                    info.FooterSeparatorLine,
                    false);
                footerPart.Footer.Save();
                section.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
            }

            section.Append(new PageSize { Width = (UInt32Value)(uint)metrics.PageWidthTwips, Height = (UInt32Value)(uint)metrics.PageHeightTwips });
            section.Append(new PageMargin
            {
                Top = metrics.TopMarginTwips,
                Right = (UInt32Value)(uint)metrics.RightMarginTwips,
                Bottom = metrics.BottomMarginTwips,
                Left = (UInt32Value)(uint)metrics.LeftMarginTwips,
                Header = 360,
                Footer = 360,
                Gutter = 0
            });
            if (rtl)
                section.Append(new BiDi());
            body.Append(section);
        }

        private static T BuildHeaderFooterContainer<T>(
            T container,
            string text,
            bool includePageNumber,
            JustificationValues textAlign,
            JustificationValues pageNumberAlign,
            bool topBorder,
            bool bottomBorder)
            where T : OpenXmlCompositeElement
        {
            var tableProps = new TableProperties(
                new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                new TableBorders(
                    new TopBorder { Val = topBorder ? BorderValues.Single : BorderValues.None, Size = 6, Color = "808080" },
                    new BottomBorder { Val = bottomBorder ? BorderValues.Single : BorderValues.None, Size = 6, Color = "808080" },
                    new LeftBorder { Val = BorderValues.None },
                    new RightBorder { Val = BorderValues.None },
                    new InsideHorizontalBorder { Val = BorderValues.None },
                    new InsideVerticalBorder { Val = BorderValues.None }));

            var cells = new Dictionary<JustificationValues, TableCell>
            {
                { JustificationValues.Left, BuildHeaderFooterCell(JustificationValues.Left) },
                { JustificationValues.Center, BuildHeaderFooterCell(JustificationValues.Center) },
                { JustificationValues.Right, BuildHeaderFooterCell(JustificationValues.Right) }
            };

            if (!string.IsNullOrWhiteSpace(text))
                AppendHeaderFooterText(cells[NormalizeHeaderFooterAlign(textAlign)], text);
            if (includePageNumber)
                AppendHeaderFooterPageNumber(cells[NormalizeHeaderFooterAlign(pageNumberAlign)]);

            var row = new TableRow(cells[JustificationValues.Left], cells[JustificationValues.Center], cells[JustificationValues.Right]);
            container.Append(new Table(tableProps, row));
            return container;
        }

        private static JustificationValues NormalizeHeaderFooterAlign(JustificationValues align)
        {
            if (align == JustificationValues.Center || align == JustificationValues.Right) return align;
            return JustificationValues.Left;
        }

        private static TableCell BuildHeaderFooterCell(JustificationValues align)
        {
            return new TableCell(
                new TableCellProperties(new TableCellWidth { Width = "1666", Type = TableWidthUnitValues.Pct }),
                new Paragraph(
                    new ParagraphProperties(
                        new SpacingBetweenLines { Before = "0", After = "0" },
                        new Justification { Val = align })));
        }

        private static void AppendHeaderFooterText(TableCell cell, string text)
        {
            var paragraph = cell.Elements<Paragraph>().FirstOrDefault();
            if (paragraph == null) return;
            bool rtl = IsDominantRtl(text, false);
            var pPr = paragraph.GetFirstChild<ParagraphProperties>() ?? paragraph.PrependChild(new ParagraphProperties());
            if (rtl && !pPr.Elements<BiDi>().Any())
            {
                var spacing = pPr.Elements<SpacingBetweenLines>().FirstOrDefault();
                var justification = pPr.Elements<Justification>().FirstOrDefault();
                if (spacing != null)
                    pPr.InsertBefore(new BiDi(), spacing);
                else if (justification != null)
                    pPr.InsertBefore(new BiDi(), justification);
                else
                    pPr.Append(new BiDi());
            }
            var block = new LayoutBlock
            {
                Text = text,
                IsRtl = rtl,
                FontSizePt = 9,
                Align = rtl ? JustificationValues.Right : JustificationValues.Left
            };
            AppendTextRuns(paragraph, block);
        }

        private static void AppendHeaderFooterPageNumber(TableCell cell)
        {
            var paragraph = cell.Elements<Paragraph>().FirstOrDefault();
            if (paragraph == null) return;
            if (paragraph.Elements<Run>().Any())
                paragraph.Append(new Run(new Text("  ") { Space = SpaceProcessingModeValues.Preserve }));
            paragraph.Append(new SimpleField(new Run(new Text(""))) { Instruction = "PAGE" });
        }

        private static void AppendTextWithLineBreaks(Run run, string text)
        {
            var parts = (text ?? "").Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < parts.Length; i++)
            {
                if (i > 0) run.Append(new Break());
                run.Append(new Text(RemoveInvalidXmlChars(parts[i])) { Space = SpaceProcessingModeValues.Preserve });
            }
        }

        private static void AppendTextRuns(Paragraph paragraph, LayoutBlock block)
        {
            if (paragraph == null || block == null) return;
            var lines = (block.Text ?? "").Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                if (i > 0)
                    paragraph.Append(new Run(new Break()));

                var segments = SplitBidiRuns(lines[i], block.IsRtl);
                if (segments.Count == 0)
                {
                    paragraph.Append(new Run(BuildRunProperties(block, block.IsRtl), new Text("") { Space = SpaceProcessingModeValues.Preserve }));
                    continue;
                }

                foreach (var segment in segments)
                {
                    var run = new Run(BuildRunProperties(block, segment.IsRtl));
                    run.Append(new Text(RemoveInvalidXmlChars(segment.Text)) { Space = SpaceProcessingModeValues.Preserve });
                    paragraph.Append(run);
                }
            }
        }

        private static List<BidiTextRun> SplitBidiRuns(string text, bool paragraphRtl)
        {
            var result = new List<BidiTextRun>();
            if (string.IsNullOrEmpty(text)) return result;

            // If the whole paragraph is strongly RTL, treat as a single run.
            if (paragraphRtl && IsDominantRtl(text, true))
            {
                result.Add(new BidiTextRun { Text = text, IsRtl = true });
                return result;
            }

            // Otherwise fall back to the original splitting logic without reordering characters.
            // Assign a strong direction to each character, then merge runs of the same direction.
            // Neutral characters (spaces, punctuation, digits) inherit the surrounding strong direction,
            // which prevents excessive fragmentation like ["RTL "][" "]["LTR"].
            int len = text.Length;
            var dirs = new bool[len];   // true = RTL
            bool lastStrong = paragraphRtl;

            // Forward pass: assign strong directions
            for (int i = 0; i < len; i++)
            {
                var d = GetCharacterDirection(text[i]);
                if (d == TextDirection.Rtl) { dirs[i] = true; lastStrong = true; }
                else if (d == TextDirection.Ltr) { dirs[i] = false; lastStrong = false; }
                else dirs[i] = lastStrong;   // neutral inherits preceding strong
            }

            // Backward pass: neutrals at the end of a run inherit the following strong direction
            lastStrong = paragraphRtl;
            for (int i = len - 1; i >= 0; i--)
            {
                var d = GetCharacterDirection(text[i]);
                if (d == TextDirection.Rtl) lastStrong = true;
                else if (d == TextDirection.Ltr) lastStrong = false;
                else if (i + 1 < len && GetCharacterDirection(text[i + 1]) == TextDirection.Neutral)
                    dirs[i] = lastStrong;   // propagate from right only if next is also neutral
            }

            // Merge consecutive characters with the same direction into runs
            int start = 0;
            while (start < len)
            {
                bool runRtl = dirs[start];
                int end = start + 1;
                while (end < len && dirs[end] == runRtl) end++;
                result.Add(new BidiTextRun { Text = text.Substring(start, end - start), IsRtl = runRtl });
                start = end;
            }

            // Merge very short (1-2 char) neutral fragments into adjacent runs to reduce clutter
            for (int i = result.Count - 2; i >= 0; i--)
            {
                if (result[i].Text.Length <= 2 && result[i].IsRtl != result[i + 1].IsRtl &&
                    result[i].Text.All(c => GetCharacterDirection(c) == TextDirection.Neutral))
                {
                    result[i] = new BidiTextRun { Text = result[i].Text + result[i + 1].Text, IsRtl = result[i + 1].IsRtl };
                    result.RemoveAt(i + 1);
                }
            }

            return result;
        }

        private static IEnumerable<string> SplitTextPages(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) yield break;
            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            var matches = Regex.Matches(normalized, @"(?im)^\s*-{3,}\s*Page\s+\d+\s*-{3,}\s*$");
            if (matches.Count == 0)
            {
                yield return normalized;
                yield break;
            }

            for (int i = 0; i < matches.Count; i++)
            {
                int start = matches[i].Index + matches[i].Length;
                int end = (i + 1 < matches.Count) ? matches[i + 1].Index : normalized.Length;
                string page = normalized.Substring(start, Math.Max(0, end - start)).Trim();
                yield return page;
            }
        }

        private static IEnumerable<string> SplitTextParagraphs(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) yield break;

            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            // Remove OCR/direct-extraction page marker lines, but do not drop the text that follows them.
            normalized = Regex.Replace(normalized, @"(?im)^\s*-{3,}\s*Page\s+\d+\s*-{3,}\s*$", "");
            normalized = Regex.Replace(normalized, @"(?im)^\s*-{3,}\s*Page\s+\d+\s*:\s*OCR failed\s*-{3,}\s*$", "");

            foreach (var raw in Regex.Split(normalized, @"\n\s*\n"))
            {
                string cleaned = raw.Trim();
                if (cleaned.Length == 0) continue;
                yield return cleaned;
            }
        }

        private static LayoutBlock MakePlainTextBlock(string text, bool documentRtl)
        {
            bool rtl = IsDominantRtl(text, documentRtl);
            int numberedHeadingLevel = DetectPlainNumberedHeadingLevel(text);
            string marker = "";
            bool numbered = false;
            string itemText = "";
            bool isList = numberedHeadingLevel == 0 && TryParseListMarker(text, out _, out numbered, out itemText);
            if (numberedHeadingLevel == 0)
                TryParseListMarker(text, out marker, out _, out _);
            else
                numbered = false;
            bool code = IsCodeText(text);
            bool heading = !code && (numberedHeadingLevel > 0 || LooksLikeHeadingLine(text, 11, isList ? 11 : 14, 0));
            return new LayoutBlock
            {
                Text = isList ? itemText : text,
                Kind = code ? BlockKind.CodeBlock :
                    numberedHeadingLevel == 1 ? BlockKind.Heading1 :
                    numberedHeadingLevel == 2 ? BlockKind.Heading2 :
                    numberedHeadingLevel >= 3 ? BlockKind.Heading3 :
                    heading ? BlockKind.Heading2 : BlockKind.Paragraph,
                IsRtl = rtl,
                Bold = heading,
                FontName = code ? "Consolas" : null,
                FontSizePt = code ? 9.5 : heading ? 13 : 11,
                Align = rtl ? JustificationValues.Right : JustificationValues.Left,
                IsListItem = isList,
                IsNumberedList = numbered,
                NumberingId = NumberingIdForMarker(marker, numbered),
                HangingTwips = isList ? 360 : 0,
                HighlightHex = code ? "F3F4F6" : null,
                SpacingAfter = code ? 80 : 100
            };
        }

        private static int DetectPlainNumberedHeadingLevel(string text)
        {
            string t = (text ?? "").Trim();
            if (t.Length < 4 || t.Length > 115 || t.Contains("\n")) return 0;
            if (Regex.IsMatch(t, @"[.!?]\s*$")) return 0;
            var match = Regex.Match(t, @"^(?<num>\d+(\.\d+){0,3})\.?\s+(?<title>\S.+)$");
            if (!match.Success || !match.Groups["title"].Value.Any(char.IsLetter)) return 0;
            int depth = match.Groups["num"].Value.Count(c => c == '.') + 1;
            if (depth <= 1) return 1;
            if (depth == 2) return 2;
            return 3;
        }

        private static bool TryParseListMarker(string text, out string marker, out bool numbered, out string itemText)
        {
            marker = "";
            numbered = false;
            itemText = text == null ? "" : text.Trim();
            if (string.IsNullOrWhiteSpace(itemText)) return false;

            var bullet = Regex.Match(itemText, @"^([\u2022\u25CF\u25CB\u25A0\u25AA\u00B7\*>])\s*(.+)$");
            if (!bullet.Success)
                bullet = Regex.Match(itemText, @"^(o)\s+(.+)$", RegexOptions.IgnoreCase);
            if (!bullet.Success)
                bullet = Regex.Match(itemText, @"^([\u2013\u2014\-])\s+(.+)$");
            if (bullet.Success)
            {
                marker = bullet.Groups[1].Value;
                itemText = bullet.Groups[2].Value.Trim();
                return true;
            }

            // Fixed: group 3 is the actual item text (group 2 is the (\.\d+)* inner capture)
            var numeric = Regex.Match(itemText, @"^(\(?\d+(\.\d+)*[\.\)]|[A-Za-z][\.\)]|[ivxlcdmIVXLCDM]+[\.\)])\s+(.+)$");
            if (numeric.Success)
            {
                marker = numeric.Groups[1].Value;
                numbered = true;
                itemText = numeric.Groups[3].Value.Trim();  // group 3, not group 2
                return true;
            }
            return false;
        }

        private static int NumberingIdForMarker(string marker, bool numbered)
        {
            string m = (marker ?? "").Trim();
            if (numbered)
            {
                if (m.StartsWith("(") && m.EndsWith(")")) return 7;
                if (m.EndsWith(")")) return 6;
                return 2;
            }

            if (m == "-" || m == "\u2013" || m == "\u2014") return 3;
            if (m == "\u25A0" || m == "\u25AA") return 4;
            if (m == "\u25CB" || string.Equals(m, "o", StringComparison.OrdinalIgnoreCase)) return 5;
            return 1;
        }

        private static string JoinWrappedTextSegments(IEnumerable<string> segments)
        {
            if (segments == null) return "";
            var sb = new StringBuilder();
            foreach (var raw in segments)
            {
                string part = CleanText(raw);
                if (part.Length == 0) continue;
                if (sb.Length > 0)
                {
                    char last = sb[sb.Length - 1];
                    bool partIsRtl = ContainsArabicScript(part);
                    bool prevIsRtl = sb.Length > 0 && ContainsArabicScript(sb.ToString());
                    // Only apply hyphen-joining for LTR English text
                    if (!partIsRtl && !prevIsRtl && last == '-' && part.Length > 0 && char.IsLower(part[0]))
                        sb.Length -= 1;
                    else if (!char.IsWhiteSpace(last))
                        sb.Append(' ');
                }
                sb.Append(part);
            }
            return sb.ToString().Trim();
        }

        private static bool ShouldSplitLayoutLines(LayoutLine previous, LayoutLine next, PaddleLayoutPage page, double medianHeight)
        {
            if (previous == null || next == null) return false;
            double gap = next.Top - previous.Bottom;
            if (gap < Math.Max(2, medianHeight * 0.22)) return false;
            if (LooksLikeWrappedParagraphContinuation(previous, next, page, medianHeight)) return false;

            bool previousCentered = IsCentered(previous, page);
            bool nextCentered = IsCentered(next, page);
            bool displayZone = page != null && page.Height > 0 && previous.Top <= page.Height * 0.45;
            double previousSize = EffectiveLineSize(previous);
            double nextSize = EffectiveLineSize(next);
            double sizeRatio = Math.Max(previousSize, nextSize) / Math.Max(1, Math.Min(previousSize, nextSize));

            if (displayZone && previousCentered && nextCentered)
            {
                if (sizeRatio >= 1.14 || previous.Bold != next.Bold)
                    return true;
                if (gap > medianHeight * 0.55 && (IsShortStandaloneLine(previous.Text) || IsShortStandaloneLine(next.Text)))
                    return true;
            }

            if (previousCentered && nextCentered && gap > medianHeight * 1.05 && !EndsLikeWrappedLine(previous.Text))
                return true;

            // Split RTL body lines that have significantly different right edges (different indents)
            // These are separate paragraphs, not wrapped continuation lines.
            bool prevRtl = ContainsArabicScript(previous.Text);
            bool nextRtl = ContainsArabicScript(next.Text);
            if (prevRtl && nextRtl && !previousCentered && !nextCentered && gap > medianHeight * 0.8)
            {
                double prevRight = previous.Left + previous.Width;
                double nextRight = next.Left + next.Width;
                double rightEdgeDiff = Math.Abs(prevRight - nextRight);
                if (rightEdgeDiff > Math.Max(20, medianHeight * 2.0)) return true;
            }

            return false;
        }

        private static bool LooksLikeWrappedParagraphContinuation(LayoutLine previous, LayoutLine next, PaddleLayoutPage page, double medianHeight)
        {
            if (previous == null || next == null) return false;
            double gap = next.Top - previous.Bottom;
            if (gap > Math.Max(24, medianHeight * 1.65)) return false;
            if (Math.Abs(EffectiveLineSize(previous) - EffectiveLineSize(next)) > Math.Max(2.5, medianHeight * 0.22)) return false;

            bool sameLeft = Math.Abs(previous.Left - next.Left) <= Math.Max(12, medianHeight * 1.25);
            bool sameRight = Math.Abs(previous.Left + previous.Width - (next.Left + next.Width)) <= Math.Max(12, medianHeight * 1.25);
            bool sameTextEdge = sameLeft || sameRight;
            bool centeredPair = IsCentered(previous, page) && IsCentered(next, page);
            bool continuationText = StartsLikeContinuation(next.Text) || EndsLikeWrappedLine(previous.Text);
            if (continuationText && (sameTextEdge || centeredPair))
                return true;

            if (sameTextEdge && gap < medianHeight * 1.0 && !LooksLikeHeadingLine(next.Text, medianHeight, next.Height, gap))
                return true;

            return false;
        }

        private static bool StartsLikeContinuation(string text)
        {
            string t = (text ?? "").Trim();
            if (t.Length == 0) return false;
            char first = t[0];
            return char.IsLower(first) || ",;:)]}".IndexOf(first) >= 0;
        }

        private static bool EndsLikeWrappedLine(string text)
        {
            string t = (text ?? "").Trim();
            if (t.Length == 0) return false;
            char last = t[t.Length - 1];
            // LTR continuation punctuation
            if (last == ',' || last == ';' || last == ':' || last == '-' || last == '\u2010' || last == '\u2011' || last == '\u2013') return true;
            // RTL/Arabic continuation punctuation (comma, semicolon)
            if (last == '\u060C' || last == '\u061B') return true;
            // Do not use Arabic letter presence alone; that would match every RTL line
            // and cause aggressive over-merging. Rely on gap/alignment checks instead.
            return false;
        }

        private static bool IsShortStandaloneLine(string text)
        {
            string t = (text ?? "").Trim();
            if (t.Length == 0 || t.Length > 95) return false;
            if (EndsLikeWrappedLine(t)) return false;
            int words = Regex.Matches(t, @"\S+").Count;
            return words <= 10 || !Regex.IsMatch(t, @"[.!?]\s*$");
        }

        private static double EffectiveLineSize(LayoutLine line)
        {
            if (line == null) return 0;
            return line.FontSize > 0 ? line.FontSize : line.Height;
        }

        private static bool StartsNewParagraph(LayoutLine previous, LayoutLine next, double medianHeight)
        {
            if (previous == null || next == null) return false;
            double gap = next.Top - previous.Bottom;
            double leftShift = next.Left - previous.Left;
            double rightShift = (next.Left + next.Width) - (previous.Left + previous.Width);
            if (gap < Math.Max(2, medianHeight * 0.35)) return false;
            bool rtlPair = IsDominantRtl(previous.Text + " " + next.Text, false);
            double edgeShift = rtlPair ? rightShift : leftShift;
            if (Math.Abs(edgeShift) > Math.Max(14, medianHeight * 1.6) && gap > medianHeight * 0.55) return true;
            // IsUpper check only applies to LTR scripts (Arabic/Persian have no case distinction)
            if (!rtlPair && gap > medianHeight * 1.15 && char.IsUpper((next.Text ?? "").Trim().FirstOrDefault())) return true;
            return false;
        }

        private static bool LooksLikeContinuation(LayoutLine previous, LayoutLine next, double medianHeight)
        {
            if (previous == null || next == null) return false;
            double gap = next.Top - previous.Bottom;
            if (gap < medianHeight * 1.2) return true;
            double leftShift = Math.Abs(next.Left - previous.Left);
            double rightShift = Math.Abs(next.Left + next.Width - (previous.Left + previous.Width));
            if (Math.Min(leftShift, rightShift) < medianHeight * 1.5 && gap < medianHeight * 1.8) return true;
            return false;
        }

        private static bool LooksLikeHeadingLine(string text, double medianHeight, double actualHeight, double spacingBefore)
        {
            string t = (text ?? "").Trim();
            if (t.Length < 2 || t.Length > 160) return false;
            if (IsCodeText(t)) return false;
            // Numbered heading pattern (LTR: "1.2 Title")
            if (Regex.IsMatch(t, @"^\d+(\.\d+){0,3}\.?\s+\S") && t.Length < 110 && !Regex.IsMatch(t, @"[.!?]\s*$")) return true;
            if (Regex.IsMatch(t, @"^(chapter|section|summary|listing|appendix|part)\b", RegexOptions.IgnoreCase)) return true;
            // Font size is the most reliable heading signal
            if (actualHeight > medianHeight * 1.25 && t.Length < 120) return true;
            if (spacingBefore > medianHeight * 1.4 && t.Length < 120 && !t.EndsWith(".")) return true;
            // LTR uppercase heading detection should not apply to RTL text (no case distinction).
            bool hasRtl = ContainsArabicScript(t);
            if (!hasRtl)
            {
                int letters = t.Count(char.IsLetter);
                int upper = t.Count(char.IsUpper);
                if (letters > 3 && upper > letters * 0.7 && t.Length < 80) return true;
            }
            return false;
        }

        private static int DetectNumberedHeadingLevel(
            string text,
            LayoutLine first,
            IList<LayoutLine> lines,
            PaddleLayoutPage page,
            PageLayoutMetrics metrics,
            double medianHeight)
        {
            string t = (text ?? "").Trim();
            if (lines == null || lines.Count != 1) return 0;
            if (t.Length < 4 || t.Length > 115) return 0;
            if (Regex.IsMatch(t, @"[.!?]\s*$")) return 0;

            var match = Regex.Match(t, @"^(?<num>\d+(\.\d+){0,3})\.?\s+(?<title>\S.+)$");
            if (!match.Success) return 0;

            string title = match.Groups["title"].Value.Trim();
            if (title.Length < 3 || !title.Any(char.IsLetter)) return 0;
            if (IsCodeText(title)) return 0;

            double leftMargin = metrics == null ? 72 : metrics.LeftMarginPoints;
            bool startsAtBodyMargin = first == null || first.Left <= leftMargin + 24;
            bool biggerThanBody = first != null && first.Height > medianHeight * 1.08;
            bool explicitStyle = first != null && (first.Bold || first.FontSize > 0 && first.FontSize >= 12.5);
            bool nearTopOfContent = page != null && first != null && first.Top <= page.Height * 0.24;
            if (!startsAtBodyMargin && !explicitStyle) return 0;
            if (!biggerThanBody && !explicitStyle && !nearTopOfContent) return 0;

            int depth = match.Groups["num"].Value.Count(c => c == '.') + 1;
            if (depth <= 1) return 1;
            if (depth == 2) return 2;
            return 3;
        }

        private static bool IsListingCaption(string text)
        {
            return Regex.IsMatch(text ?? "", @"^(Listing|Table|Figure|Fig\.)\s+\d+(\.\d+)*\s*[:.\-]?\s+", RegexOptions.IgnoreCase);
        }

        private static bool IsCodeBlock(IList<LayoutLine> lines, string text)
        {
            if (lines == null || lines.Count == 0) return false;
            string t = text ?? "";
            if (IsCodeText(t) && (lines.Count > 1 || t.Length < 140)) return true;
            int codeish = lines.Count(l => IsCodeText(l.Text) || Regex.IsMatch(l.Text ?? "", @"^\s{2,}\S"));
            return lines.Count >= 2 && codeish >= Math.Max(2, lines.Count / 2);
        }

        private static bool IsCodeText(string text)
        {
            string t = text ?? "";
            if (Regex.IsMatch(t, @"\b(public|private|protected|class|void|int|string|float|bool|using|namespace|return|if|else|for|while|new)\b")) return true;
            int symbols = t.Count(c => "{}[]();=<>".IndexOf(c) >= 0);
            return symbols >= 3;
        }

        private static bool LinesHaveSimilarWidth(IList<LayoutLine> lines)
        {
            if (lines == null || lines.Count < 2) return false;
            var widths = lines.Select(l => l.Width).Where(w => w > 0).ToList();
            if (widths.Count < 2) return false;
            double max = widths.Max();
            double min = widths.Min();
            return min / Math.Max(1, max) > 0.72;
        }

        private static bool IsLikelyJustifiedParagraph(IList<LayoutLine> lines, PaddleLayoutPage page, PageLayoutMetrics metrics)
        {
            if (lines == null || lines.Count < 2) return false;
            if (LinesHaveSimilarWidth(lines)) return true;

            double contentWidth = metrics != null && metrics.ContentWidthPoints > 0
                ? metrics.ContentWidthPoints
                : page != null && page.Width > 0 ? page.Width * 0.74 : 420;
            var nonLast = lines.Take(Math.Max(1, lines.Count - 1)).ToList();
            int full = nonLast.Count(l => l.Width >= contentWidth * 0.82);
            if (full >= Math.Max(1, nonLast.Count - 1)) return true;

            double rightEdge = Median(lines.Take(Math.Max(1, lines.Count - 1)).Select(l => l.Left + l.Width).ToList());
            return page != null && page.Width > 0 && rightEdge > page.Width * 0.78;
        }

        private static bool IsCentered(LayoutLine line, PaddleLayoutPage page)
        {
            if (page == null || page.Width <= 0) return false;
            double center = line.Left + line.Width / 2.0;
            return Math.Abs(center - page.Width / 2.0) < page.Width * 0.08;
        }

        private static bool IsShadedOrSpecialBlock(string type, string text, bool code)
        {
            if (code) return true;
            string t = (type ?? "").ToLowerInvariant();
            return t.Contains("highlight");
        }

        private static string DetectHighlightHex(string type)
        {
            string t = (type ?? "").ToLowerInvariant();
            if (t.Contains("highlight")) return "FFF2CC";
            return null;
        }

        private static bool IsMeaningfulFillColor(string color)
        {
            string hex = NormalizeHexColor(color);
            if (string.IsNullOrEmpty(hex)) return false;
            int r = Convert.ToInt32(hex.Substring(0, 2), 16);
            int g = Convert.ToInt32(hex.Substring(2, 2), 16);
            int b = Convert.ToInt32(hex.Substring(4, 2), 16);
            if (r >= 246 && g >= 246 && b >= 246) return false;
            return true;
        }

        private static bool IsDarkFill(string color)
        {
            string hex = NormalizeHexColor(color);
            if (string.IsNullOrEmpty(hex)) return false;
            int r = Convert.ToInt32(hex.Substring(0, 2), 16);
            int g = Convert.ToInt32(hex.Substring(2, 2), 16);
            int b = Convert.ToInt32(hex.Substring(4, 2), 16);
            return (r * 0.299 + g * 0.587 + b * 0.114) < 112;
        }

        private static bool IsLightColor(string color)
        {
            string hex = NormalizeHexColor(color);
            if (string.IsNullOrEmpty(hex)) return false;
            int r = Convert.ToInt32(hex.Substring(0, 2), 16);
            int g = Convert.ToInt32(hex.Substring(2, 2), 16);
            int b = Convert.ToInt32(hex.Substring(4, 2), 16);
            return (r * 0.299 + g * 0.587 + b * 0.114) >= 170;
        }

        private static int EstimateLeftIndent(double left, PageLayoutMetrics metrics)
        {
            double extra = Math.Max(0, left - metrics.LeftMarginPoints);
            if (extra < 12) return 0;
            return ClampTwips((int)Math.Round(extra * TwipsPerPoint), 0, 1440);
        }

        private static int EstimateRightIndent(double right, PaddleLayoutPage page, PageLayoutMetrics metrics)
        {
            if (page == null || page.Width <= 0 || metrics == null) return 0;
            double distanceFromRight = Math.Max(0, page.Width - right);
            double extra = Math.Max(0, distanceFromRight - metrics.RightMarginPoints);
            if (extra < 12) return 0;
            return ClampTwips((int)Math.Round(extra * TwipsPerPoint), 0, 1440);
        }

        private static int EstimateSpacingBefore(IList<LayoutLine> lines, double medianHeight, bool heading, bool code)
        {
            if (heading) return 220;
            if (code) return 140;
            // Give extra spacing before centered RTL blocks (official document titles/headers)
            if (lines != null && lines.Count >= 1 && lines.All(l => ContainsArabicScript(l.Text)))
                return lines.Count > 1 ? 60 : 100;
            return lines != null && lines.Count > 1 ? 40 : 80;
        }

        private static double EstimateFontSize(double lineHeight, double medianHeight, bool heading)
        {
            if (lineHeight <= 0) return heading ? 13 : 11;
            double baseSize = Math.Max(8.5, Math.Min(22, lineHeight * 0.78));
            if (heading) baseSize = Math.Max(baseSize + 1.5, 13);
            if (medianHeight > 0 && lineHeight > medianHeight * 1.5) baseSize += 1.5;
            return Math.Min(24, baseSize);
        }

        private static double NormalizeFontSize(double size, bool heading, bool codeBlock)
        {
            if (size <= 0) return codeBlock ? 9.5 : heading ? 13 : 11;
            double normalized = Math.Max(7.5, Math.Min(30, size));
            if (heading) normalized = Math.Max(normalized, 13);
            return normalized;
        }

        private static List<LayoutLine> MergeNativeTextSpans(List<LayoutLine> lines)
        {
            if (lines == null || lines.Count == 0) return new List<LayoutLine>();
            var result = new List<LayoutLine>();
            int i = 0;
            while (i < lines.Count)
            {
                var current = lines[i];
                if (!string.Equals(current.SourceType, "native_text", StringComparison.OrdinalIgnoreCase))
                {
                    result.Add(current);
                    i++;
                    continue;
                }

                // Since Python now outputs one logical line per block, we use a tighter
                // baseline tolerance to avoid incorrectly merging nearby parallel columns.
                var group = new List<LayoutLine> { current };
                i++;
                while (i < lines.Count && string.Equals(lines[i].SourceType, "native_text", StringComparison.OrdinalIgnoreCase))
                {
                    var next = lines[i];
                    // Use a narrow tolerance: spans must share nearly the same top edge.
                    double baselineTolerance = Math.Max(1.5, Math.Min(current.Height, next.Height) * 0.30);
                    if (Math.Abs(next.Top - current.Top) > baselineTolerance) break;
                    // Only merge if they horizontally overlap or are adjacent (not a separate column far away).
                    double prevRight = current.Left + current.Width;
                    double gap = next.Left >= prevRight ? next.Left - prevRight : current.Left - (next.Left + next.Width);
                    if (gap > Math.Max(current.Height, next.Height) * 8.0) break;
                    group.Add(next);
                    i++;
                }

                result.AddRange(MergeLineGroup(group));
            }
            return result.OrderBy(l => l.Top).ThenBy(l => l.Left).ToList();
        }

        private static List<LayoutLine> MergeLineGroup(IList<LayoutLine> group)
        {
            if (group == null || group.Count == 0) return new List<LayoutLine>();
            bool groupRtl = IsDominantRtl(string.Join(" ", group.Select(l => l.Text)), false);

            // Trust OCR source order (SourceIndex); the Python script now delivers native_text
            // spans already in correct logical Unicode order. Do NOT re-sort by x-position
            // because RTL text must stay in Unicode logical order.
            var ordered = group.OrderBy(l => l.SourceIndex).ToList();

            // Split into chunks only where there is a large horizontal gap (multi-column lines).
            var chunks = new List<List<LayoutLine>>();
            var current = new List<LayoutLine> { ordered[0] };
            for (int idx = 1; idx < ordered.Count; idx++)
            {
                var prev = ordered[idx - 1];
                var next = ordered[idx];
                double gap = HorizontalGapBetween(prev, next);
                if (gap > Math.Max(36, next.Height * 3.0))
                {
                    chunks.Add(current);
                    current = new List<LayoutLine>();
                }
                current.Add(next);
            }
            if (current.Count > 0) chunks.Add(current);

            var result = new List<LayoutLine>();
            foreach (var chunk in chunks)
            {
                var text = new StringBuilder();
                LayoutLine previousPart = null;
                foreach (var part in chunk) // already in source/logical order
                {
                    double gap = previousPart == null ? 0 : HorizontalGapBetween(previousPart, part);
                    if (text.Length > 0 && !char.IsWhiteSpace(text[text.Length - 1]) && !StartsWithWhiteSpace(part.Text) && gap > Math.Max(1.5, part.Height * 0.12))
                        text.Append(' ');
                    text.Append(part.Text);
                    previousPart = part;
                }

                double left = chunk.Min(l => l.Left);
                double top = chunk.Min(l => l.Top);
                double chunkRight = chunk.Max(l => l.Left + l.Width);
                double bottom = chunk.Max(l => l.Bottom);
                result.Add(new LayoutLine
                {
                    Text = CleanText(text.ToString()),
                    Left = left,
                    Top = top,
                    Width = Math.Max(1, chunkRight - left),
                    Height = Math.Max(1, bottom - top),
                    SourceType = "native_text",
                    FontName = chunk.Select(l => l.FontName).FirstOrDefault(f => !string.IsNullOrWhiteSpace(f)),
                    FontSize = Median(chunk.Select(l => l.FontSize).Where(s => s > 0).ToList()),
                    TextColorHex = chunk.Select(l => l.TextColorHex).FirstOrDefault(c => IsHexColor(c)),
                    HighlightHex = chunk.Select(l => l.HighlightHex).FirstOrDefault(c => IsHexColor(c)),
                    Bold = chunk.Any(l => l.Bold),
                    Italic = chunk.Any(l => l.Italic),
                    Underline = chunk.Any(l => l.Underline),
                    SourceIndex = chunk.Min(l => l.SourceIndex)
                });
            }
            return result;
        }

        private static double HorizontalGapBetween(LayoutLine first, LayoutLine second)
        {
            if (first == null || second == null) return 0;
            double firstRight = first.Left + first.Width;
            double secondRight = second.Left + second.Width;
            if (second.Left >= firstRight) return second.Left - firstRight;
            if (first.Left >= secondRight) return first.Left - secondRight;
            return 0;
        }

        private static bool StartsWithWhiteSpace(string text)
        {
            return !string.IsNullOrEmpty(text) && char.IsWhiteSpace(text[0]);
        }

        private static string MapWordFont(string sourceFont, BlockKind kind)
        {
            if (kind == BlockKind.CodeBlock) return "Consolas";
            string font = (sourceFont ?? "").Trim();
            if (font.Length == 0) return "Calibri";
            string lower = font.ToLowerInvariant();
            if (lower.Contains("courier") || lower.Contains("mono") || lower.Contains("consolas")) return "Consolas";
            if (lower.Contains("times")) return "Times New Roman";
            if (lower.Contains("arial") || lower.Contains("helvetica")) return "Arial";
            if (lower.Contains("calibri")) return "Calibri";
            if (lower.Contains("tahoma")) return "Tahoma";
            return font.Replace("+", "");
        }

        private static string NormalizeHexColor(string color)
        {
            if (string.IsNullOrWhiteSpace(color)) return null;
            string cleaned = color.Trim().TrimStart('#').ToUpperInvariant();
            return IsHexColor(cleaned) ? cleaned : null;
        }

        private static bool IsHexColor(string color)
        {
            return !string.IsNullOrWhiteSpace(color) && Regex.IsMatch(color.Trim().TrimStart('#'), "^[0-9A-Fa-f]{6}$");
        }

        private static bool ContainsArabicScript(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.Any(IsRtlScriptChar);
        }

        private static bool IsDominantRtl(string text, bool fallbackRtl)
        {
            var direction = GetDominantTextDirection(text);
            if (direction == TextDirection.Neutral) return fallbackRtl;
            return direction == TextDirection.Rtl;
        }

        private static TextDirection GetDominantTextDirection(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return TextDirection.Neutral;
            int rtl = 0;
            int ltr = 0;
            foreach (char c in text)
            {
                if (IsRtlScriptChar(c))
                    rtl++;
                else if (IsLtrScriptChar(c))
                    ltr++;
            }

            if (rtl == 0 && ltr == 0) return TextDirection.Neutral;
            if (rtl == 0) return TextDirection.Ltr;
            if (ltr == 0) return TextDirection.Rtl;
            if (ltr > rtl * 2.2) return TextDirection.Ltr;
            return TextDirection.Rtl;
        }

        private static TextDirection GetCharacterDirection(char c)
        {
            if (IsRtlScriptChar(c)) return TextDirection.Rtl;
            if (IsLtrScriptChar(c) || char.IsDigit(c)) return TextDirection.Ltr;
            return TextDirection.Neutral;
        }

        private static bool IsRtlScriptChar(char c)
        {
            return (c >= '\u0590' && c <= '\u05FF') ||
                   (c >= '\u0600' && c <= '\u06FF') ||
                   (c >= '\u0750' && c <= '\u077F') ||
                   (c >= '\u08A0' && c <= '\u08FF') ||
                   (c >= '\uFB50' && c <= '\uFDFF') ||
                   (c >= '\uFE70' && c <= '\uFEFF');
        }

        private static bool IsLtrScriptChar(char c)
        {
            if (!char.IsLetter(c)) return false;
            return !IsRtlScriptChar(c);
        }

        private static bool AreLineDirectionsCompatible(LayoutLine previous, LayoutLine next, bool documentRtl)
        {
            if (previous == null || next == null) return true;
            var previousDirection = GetDominantTextDirection(previous.Text);
            var nextDirection = GetDominantTextDirection(next.Text);
            if (previousDirection == TextDirection.Neutral || nextDirection == TextDirection.Neutral) return true;
            if (previousDirection == nextDirection) return true;
            // In RTL documents, a line of Latin text (URLs, numbers, acronyms, contact info)
            // is commonly embedded inside or between RTL paragraphs; treat as compatible.
            if (documentRtl) return true;
            if (EndsLikeWrappedLine(previous.Text) || StartsLikeContinuation(next.Text)) return true;
            // If either line is mixed (contains both scripts), treat as compatible.
            bool eitherMixed = (ContainsArabicScript(previous.Text) && Regex.IsMatch(previous.Text ?? "", @"[A-Za-z0-9]")) ||
                               (ContainsArabicScript(next.Text) && Regex.IsMatch(next.Text ?? "", @"[A-Za-z0-9]"));
            return eitherMixed;
        }

        private static bool IsLikelyPageNumber(string text)
        {
            string t = (text ?? "").Trim();
            return Regex.IsMatch(t, @"^\d{1,4}$") ||
                   Regex.IsMatch(t, @"^page\s+\d{1,4}$", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(t, @"^(page\s*)?\d{1,4}\s*(of|/)\s*\d{1,4}$", RegexOptions.IgnoreCase);
        }

        private static string CleanText(string text)
        {
            string safe = RemoveInvalidXmlChars(text ?? "").Replace('\u00A0', ' ');
            string cleaned = Regex.Replace(safe, @"[ \t]+", " ").Trim();
            cleaned = NormalizeArabicPersianGlyphs(cleaned);
            return cleaned;
        }

        // PDF fonts frequently encode Arabic/Persian/Pashto text using "presentation form"
        // glyph codepoints (Unicode blocks U+FB50-U+FDFF and U+FE70-U+FEFF) instead of the
        // plain logical letters (U+0600-U+06FF). Those presentation-form codepoints are
        // shaping-context glyphs (isolated/initial/medial/final forms) meant for rendering,
        // not for storage or text processing. Left as-is, Word treats each one as a separate
        // unrelated character, so letters inside a word never join up visually, and every
        // later step that matches against plain Persian/Dari words (heading detection,
        // known-word scoring, etc.) silently fails because the presentation-form spelling of
        // a word is not the same string as its plain spelling. Normalizing with Unicode NFKC
        // maps every presentation form back to its plain logical letter while preserving
        // logical (not visual) order, and a few additional replacements normalize Arabic-style
        // letters to their Persian/Dari equivalents (used throughout this textbook) and strip
        // kashida/tatweel elongation marks that some PDF fonts insert purely for justification.
        private static string NormalizeArabicPersianGlyphs(string text)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";
            string normalized = text.Normalize(NormalizationForm.FormKC);
            normalized = normalized.Replace("\u0640", ""); // tatweel/kashida (justification filler)
            normalized = normalized
                .Replace('\u064A', '\u06CC')  // Arabic yeh -> Persian/Dari yeh
                .Replace('\u0649', '\u06CC')  // Alef maksura -> Persian/Dari yeh
                .Replace('\u0643', '\u06A9'); // Arabic kaf -> Persian/Dari keheh
            // Zero-width joiners left over from glyph substitution fonts add invisible breaks
            // inside words; remove them so Word's text layout re-joins the letters normally.
            normalized = normalized.Replace("\u200D", "");
            return normalized;
        }

        private static int CountRtlWords(string text)
        {
            return Regex.Matches(NormalizeRtlForScoring(text), @"[\u0590-\u08FF\uFB50-\uFEFF]{2,}").Count;
        }

        private static int ScoreLogicalRtlText(string text)
        {
            string normalized = NormalizeRtlForScoring(text);
            int score = 0;
            foreach (Match match in Regex.Matches(normalized, @"[\u0590-\u08FF\uFB50-\uFEFF]{2,}"))
            {
                string word = match.Value;
                if (RtlCommonWords.Contains(word))
                    score += word.Length <= 2 ? 2 : 5;
                if (word.Contains("الله"))
                    score += 4;
                if (word.Length >= 4 && word.StartsWith("ال", StringComparison.Ordinal))
                    score += 3;
                if (word.Length >= 4 && (word.StartsWith("می", StringComparison.Ordinal) || word.StartsWith("نمی", StringComparison.Ordinal)))
                    score += 3;
                if (word.Length >= 4 && (word.EndsWith("ها", StringComparison.Ordinal) ||
                                         word.EndsWith("های", StringComparison.Ordinal) ||
                                         word.EndsWith("است", StringComparison.Ordinal) ||
                                         word.EndsWith("شد", StringComparison.Ordinal) ||
                                         word.EndsWith("شود", StringComparison.Ordinal) ||
                                         word.EndsWith("کرد", StringComparison.Ordinal) ||
                                         word.EndsWith("اند", StringComparison.Ordinal)))
                    score += 2;
            }
            return score;
        }

        private static string NormalizeRtlForScoring(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string s = text.Normalize(NormalizationForm.FormKC)
                .Replace('\u064A', '\u06CC')
                .Replace('\u0649', '\u06CC')
                .Replace('\u0643', '\u06A9')
                .Replace('\u0629', '\u0647')
                .Replace('\u06C0', '\u0647')
                .Replace("\u200C", "");
            s = Regex.Replace(s, @"[\u064B-\u065F\u0670\u0640]", "");
            return s;
        }

        private static string RemoveInvalidXmlChars(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var sb = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                if (c == '\t' || c == '\n' || c == '\r' ||
                    (c >= '\u0020' && c <= '\uD7FF') ||
                    (c >= '\uE000' && c <= '\uFFFD'))
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        private static string NormalizeLine(string text)
        {
            return Regex.Replace(CleanText(text).ToLowerInvariant(), @"\s+", " ").Trim();
        }

        private static double Median(IList<double> values)
        {
            if (values == null || values.Count == 0) return 0;
            var sorted = values.OrderBy(v => v).ToList();
            int mid = sorted.Count / 2;
            return sorted.Count % 2 == 0 ? (sorted[mid - 1] + sorted[mid]) / 2.0 : sorted[mid];
        }

        private static double Percentile(IList<double> values, int percentile)
        {
            if (values == null || values.Count == 0) return 0;
            var sorted = values.OrderBy(v => v).ToList();
            double position = (sorted.Count - 1) * percentile / 100.0;
            int lower = (int)Math.Floor(position);
            int upper = (int)Math.Ceiling(position);
            if (lower == upper) return sorted[lower];
            return sorted[lower] + (sorted[upper] - sorted[lower]) * (position - lower);
        }

        private static int ClampTwips(int value, int min, int max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private enum BlockKind
        {
            Paragraph,
            Heading1,
            Heading2,
            Heading3,
            Table,
            ListingCaption,
            CodeBlock,
            Image,
            Separator,
            Shape,
            TocEntry
        }

        private enum TextDirection
        {
            Neutral,
            Ltr,
            Rtl
        }

        private sealed class BidiTextRun
        {
            public string Text { get; set; }
            public bool IsRtl { get; set; }
        }

        private sealed class OcrPageFitInfo
        {
            public int ContentHeightTwips { get; set; }
            public double Scale { get; set; } = 1.0;
            public int OverflowLines { get; set; }
            public int ExtraPagesCreated { get; set; }
            public Dictionary<OcrLayoutLine, OcrLineFit> Lines { get; } = new Dictionary<OcrLayoutLine, OcrLineFit>();
        }

        private sealed class OcrLineFit
        {
            public OcrLayoutLine Line { get; set; }
            public int TopTwips { get; set; }
            public int HeightTwips { get; set; }
        }

        private sealed class OcrFlowEstimate
        {
            public int EstimatedBottomTwips { get; set; }
            public int OverflowLines { get; set; }
        }

        private sealed class LayoutLine
        {
            public string Text { get; set; }
            public double Left { get; set; }
            public double Top { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
            public string SourceType { get; set; }
            public string FontName { get; set; }
            public double FontSize { get; set; }
            public string TextColorHex { get; set; }
            public string HighlightHex { get; set; }
            public bool Bold { get; set; }
            public bool Italic { get; set; }
            public bool Underline { get; set; }
            public int SourceIndex { get; set; }
            public double Bottom { get { return Top + Height; } }
        }

        private sealed class LayoutBlock
        {
            public string Text { get; set; }
            public BlockKind Kind { get; set; }
            public bool IsRtl { get; set; }
            public bool Bold { get; set; }
            public bool Italic { get; set; }
            public bool Underline { get; set; }
            public string FontName { get; set; }
            public double FontSizePt { get; set; }
            public JustificationValues Align { get; set; }
            public int IndentLeft { get; set; }
            public int IndentRight { get; set; }
            public int HangingTwips { get; set; }
            public int SpacingBefore { get; set; }
            public int SpacingAfter { get; set; }
            public bool IsListItem { get; set; }
            public bool IsNumberedList { get; set; }
            public int NumberingId { get; set; }
            public string Marker { get; set; }
            public string PageNumberText { get; set; }
            public string TextColorHex { get; set; }
            public string HighlightHex { get; set; }
            public string ImagePath { get; set; }
            public double Left { get; set; }
            public double Top { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
            public int TableWidthTwips { get; set; }
            public List<int> ColumnWidthsTwips { get; set; }
            public List<List<LayoutBlock>> TableRows { get; set; }
            public List<LayoutLine> SourceLines { get; set; }
        }

        private sealed class TableRegion
        {
            public double Left { get; set; }
            public double Top { get; set; }
            public double Right { get; set; }
            public double Bottom { get; set; }
            public bool HasVisualBoundary { get; set; }
            public string HeaderFillHex { get; set; }
            public string BorderColorHex { get; set; }
            public List<double> RowBoundaries { get; set; } = new List<double>();
        }

        private sealed class HeaderFooterInfo
        {
            public string HeaderText { get; set; } = "";
            public string FooterText { get; set; } = "";
            public bool HeaderPageNumber { get; set; }
            public bool FooterPageNumber { get; set; }
            public bool HeaderSeparatorLine { get; set; }
            public bool FooterSeparatorLine { get; set; }
            public JustificationValues HeaderTextAlign { get; set; } = JustificationValues.Left;
            public JustificationValues FooterTextAlign { get; set; } = JustificationValues.Left;
            public JustificationValues HeaderPageNumberAlign { get; set; } = JustificationValues.Center;
            public JustificationValues FooterPageNumberAlign { get; set; } = JustificationValues.Right;
        }

        private sealed class PageLayoutMetrics
        {
            public int PageWidthTwips { get; set; }
            public int PageHeightTwips { get; set; }
            public int LeftMarginTwips { get; set; }
            public int RightMarginTwips { get; set; }
            public int TopMarginTwips { get; set; }
            public int BottomMarginTwips { get; set; }
            public double LeftMarginPoints { get; set; }
            public double RightMarginPoints { get; set; }
            public double TopMarginPoints { get; set; }
            public double BottomMarginPoints { get; set; }
            public double ContentWidthPoints { get; set; }
            public int ContentWidthTwips { get; set; }

            public static PageLayoutMetrics Default()
            {
                return FromPoints(612, 792, 72, 72, 72, 72);
            }

            public static PageLayoutMetrics FromPoints(double pageWidth, double pageHeight, double left, double right, double top, double bottom)
            {
                return new PageLayoutMetrics
                {
                    PageWidthTwips = ClampTwips((int)Math.Round(pageWidth * TwipsPerPoint), 9000, 20160),
                    PageHeightTwips = ClampTwips((int)Math.Round(pageHeight * TwipsPerPoint), 9000, 20160),
                    LeftMarginTwips = ClampTwips((int)Math.Round(left * TwipsPerPoint), 360, 1800),
                    RightMarginTwips = ClampTwips((int)Math.Round(right * TwipsPerPoint), 360, 1800),
                    TopMarginTwips = ClampTwips((int)Math.Round(top * TwipsPerPoint), 360, 1800),
                    BottomMarginTwips = ClampTwips((int)Math.Round(bottom * TwipsPerPoint), 360, 1800),
                    LeftMarginPoints = left,
                    RightMarginPoints = right,
                    TopMarginPoints = top,
                    BottomMarginPoints = bottom,
                    ContentWidthPoints = Math.Max(72, pageWidth - left - right),
                    ContentWidthTwips = ClampTwips((int)Math.Round(Math.Max(72, pageWidth - left - right) * TwipsPerPoint), 1440, 18000)
                };
            }
        }

        private sealed class TocEntryParts
        {
            public string Title { get; set; }
            public string PageNumber { get; set; }
        }
    }
}
