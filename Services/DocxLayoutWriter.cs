using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace PdfToWordConverter.Services
{
    public class DocxLayoutWriter
    {
        private const double EmusPerPoint = 12700.0;
        private const double TwipsPerPoint = 20.0;
        private readonly RtlDocxWriter _rtlWriter;
        private readonly DocxValidationService _validator;
        private readonly NativeTextQualityValidator _textQuality;

        public DocxLayoutWriter()
            : this(new RtlDocxWriter(), new DocxValidationService(), new NativeTextQualityValidator())
        {
        }

        public DocxLayoutWriter(RtlDocxWriter rtlWriter, DocxValidationService validator)
            : this(rtlWriter, validator, new NativeTextQualityValidator())
        {
        }

        public DocxLayoutWriter(RtlDocxWriter rtlWriter, DocxValidationService validator, NativeTextQualityValidator textQuality)
        {
            _rtlWriter = rtlWriter ?? new RtlDocxWriter();
            _validator = validator ?? new DocxValidationService();
            _textQuality = textQuality ?? new NativeTextQualityValidator();
        }

        public virtual Task SaveAsync(
            NativePdfLayoutResult layout,
            string savePath,
            ResolvedConversionPlan plan,
            bool preservePageBreaks,
            IProgress<int> progress,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                if (layout == null) throw new ArgumentNullException(nameof(layout));
                if (string.IsNullOrWhiteSpace(savePath)) throw new ArgumentException("Output DOCX path is required.", nameof(savePath));
                if (!layout.HasText) throw new InvalidOperationException("Native PDF layout does not contain readable text.");
                var quality = _textQuality.EvaluateLayout(layout);
                if (!quality.IsAcceptable)
                    throw new InvalidOperationException("Native RTL text extraction failed quality validation.");

                ct.ThrowIfCancellationRequested();
                using (var document = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = document.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    AddSettings(main, plan);

                    var body = main.Document.Body;
                    var pages = layout.Pages == null ? new System.Collections.Generic.List<PageModel>() : layout.Pages.ToList();
                    uint drawingId = 1;
                    for (int i = 0; i < pages.Count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        AppendAbsolutePage(body, pages[i], plan, i < pages.Count - 1, ref drawingId);
                        progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                    }

                    AppendFinalSectionProperties(body, pages.LastOrDefault());
                    main.Document.Save();
                }

                _validator.Validate(savePath);
            }, ct);
        }

        private static void AppendAbsolutePage(Body body, PageModel page, ResolvedConversionPlan plan, bool hasNextPage, ref uint drawingId)
        {
            var paragraphProperties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    Line = "1",
                    LineRule = LineSpacingRuleValues.Exact
                });
            if (hasNextPage)
                paragraphProperties.Append(BuildSectionProperties(page, true));

            var paragraph = new Paragraph { ParagraphProperties = paragraphProperties };
            if (page != null)
            {
                foreach (var line in EnumerateLines(page))
                {
                    if (!LineHasText(line))
                        continue;
                    paragraph.Append(new Run(BuildAbsoluteTextBox(line, page, plan, drawingId++)));
                }
            }

            if (!paragraph.Elements<Run>().Any())
                paragraph.Append(new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve }));
            body.Append(paragraph);
        }

        private static void AddSettings(MainDocumentPart main, ResolvedConversionPlan plan)
        {
            var settings = main.AddNewPart<DocumentSettingsPart>();
            var documentSettings = new Settings();
            if (plan != null && plan.IsRightToLeft)
                documentSettings.Append(new DefaultTabStop { Val = 720 });
            settings.Settings = documentSettings;
            settings.Settings.Save();
        }

        private static IEnumerable<TextLineModel> EnumerateLines(PageModel page)
        {
            if (page == null || page.Blocks == null)
                yield break;

            foreach (var block in page.Blocks.OrderByDescending(b => b == null ? double.MinValue : b.Y + b.Height).ThenBy(b => b == null ? 0 : b.X))
            {
                if (block == null || block.Lines == null)
                    continue;

                foreach (var line in block.Lines.OrderByDescending(l => l == null ? double.MinValue : l.Y).ThenBy(l => l == null ? 0 : l.X))
                {
                    if (line == null || line.Runs == null)
                        continue;

                    yield return line;
                }
            }
        }

        private static bool LineHasText(TextLineModel line)
        {
            return line != null &&
                   line.Runs != null &&
                   line.Runs.Any(r => r != null && !string.IsNullOrEmpty(r.Text));
        }

        private static IEnumerable<TextRunModel> OrderLineRuns(TextLineModel line)
        {
            if (line == null || line.Runs == null)
                return Enumerable.Empty<TextRunModel>();

            bool rtl = line.IsRightToLeft ||
                       line.Runs.Any(r => r != null && (r.IsRightToLeft || RtlTextService.ContainsRtl(r.Text)));
            var runs = line.Runs.Where(r => r != null).ToList();
            if (!rtl)
                return runs.OrderBy(r => r.X);

            var groups = new List<DirectionRunGroup>();
            foreach (var run in runs.OrderBy(r => r.X))
            {
                bool runRtl = ShouldUseRtlRun(run);
                DirectionRunGroup current = groups.Count == 0 ? null : groups[groups.Count - 1];
                if (current == null || current.IsRightToLeft != runRtl)
                {
                    current = new DirectionRunGroup { IsRightToLeft = runRtl };
                    groups.Add(current);
                }
                current.Runs.Add(run);
            }

            return groups
                .OrderByDescending(g => g.Right)
                .SelectMany(g => g.IsRightToLeft
                    ? g.Runs.OrderByDescending(r => r.X)
                    : g.Runs.OrderBy(r => r.X));
        }

        private sealed class DirectionRunGroup
        {
            public bool IsRightToLeft { get; set; }
            public IList<TextRunModel> Runs { get; private set; } = new List<TextRunModel>();
            public double Right
            {
                get
                {
                    return Runs == null || Runs.Count == 0
                        ? 0
                        : Runs.Max(r => r.X + Math.Max(0, r.Width));
                }
            }
        }

        private static Drawing BuildAbsoluteTextBox(TextLineModel line, PageModel page, ResolvedConversionPlan plan, uint drawingId)
        {
            bool rtl = IsLineRightToLeft(line);
            double pageWidth = page == null || page.Width <= 0 ? 612 : page.Width;
            double pageHeight = page == null || page.Height <= 0 ? 792 : page.Height;
            double maxFontSize = GetMaxFontSize(line);
            double x = Clamp(line.X, 0, pageWidth);
            double width = Math.Max(1, Math.Min(line.Width > 0 ? line.Width : CalculateLineWidth(line, pageWidth - x), pageWidth - x));
            double sourceHeight = line.Height > 0 ? line.Height : CalculateLineHeight(line, maxFontSize);
            double height = Math.Max(1, Math.Max(sourceHeight, maxFontSize * 1.6 + 2.0));
            double yTop = pageHeight - line.Y - height;
            yTop = Clamp(yTop, 0, Math.Max(0, pageHeight - height));

            long xEmu = ToEmu(x);
            long yEmu = ToEmu(yTop);
            long widthEmu = Math.Max(1, ToEmu(width));
            long heightEmu = Math.Max(1, ToEmu(height));

            var textParagraph = BuildTextBoxParagraph(line, rtl, width);
            var shape = new Wps.WordprocessingShape(
                new Wps.NonVisualDrawingShapeProperties { TextBox = true },
                new Wps.ShapeProperties(
                    new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                    new A.NoFill(),
                    new A.Outline(new A.NoFill())),
                new Wps.TextBoxInfo2(new TextBoxContent(textParagraph)),
                new Wps.TextBodyProperties
                {
                    LeftInset = 0,
                    TopInset = 0,
                    RightInset = 0,
                    BottomInset = 0,
                    VerticalOverflow = A.TextVerticalOverflowValues.Clip,
                    HorizontalOverflow = A.TextHorizontalOverflowValues.Clip,
                    Wrap = A.TextWrappingValues.None,
                    RightToLeftColumns = rtl
                });

            var anchor = new DW.Anchor(
                new DW.SimplePosition { X = 0L, Y = 0L },
                new DW.HorizontalPosition(new DW.PositionOffset(xEmu.ToString())) { RelativeFrom = DW.HorizontalRelativePositionValues.Page },
                new DW.VerticalPosition(new DW.PositionOffset(yEmu.ToString())) { RelativeFrom = DW.VerticalRelativePositionValues.Page },
                new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.WrapNone(),
                new DW.DocProperties { Id = drawingId, Name = "PDF text line " + drawingId },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(new A.GraphicData(shape) { Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape" }))
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U,
                SimplePos = false,
                RelativeHeight = drawingId,
                BehindDoc = false,
                Locked = false,
                LayoutInCell = true,
                AllowOverlap = true
            };

            return new Drawing(anchor);
        }

        private static bool IsLineRightToLeft(TextLineModel line)
        {
            return line != null &&
                   (line.IsRightToLeft ||
                    (line.Runs != null && line.Runs.Any(r => r != null && ShouldUseRtlRun(r))));
        }

        private static double GetMaxFontSize(TextLineModel line)
        {
            if (line == null || line.Runs == null || line.Runs.Count == 0)
                return 11;
            return Math.Max(1, line.Runs.Where(r => r != null).Select(r => r.FontSize > 0 ? r.FontSize : 11).DefaultIfEmpty(11).Max());
        }

        private static double CalculateLineWidth(TextLineModel line, double fallback)
        {
            if (line == null || line.Runs == null || line.Runs.Count == 0)
                return Math.Max(1, fallback);

            double minX = line.Runs.Where(r => r != null).Select(r => r.X).DefaultIfEmpty(0).Min();
            double maxX = line.Runs.Where(r => r != null).Select(r => r.X + Math.Max(0, r.Width)).DefaultIfEmpty(minX + 1).Max();
            return Math.Max(1, maxX - minX);
        }

        private static double CalculateLineHeight(TextLineModel line, double maxFontSize)
        {
            if (line == null || line.Runs == null || line.Runs.Count == 0)
                return Math.Max(12, maxFontSize * 1.35);

            return line.Runs
                .Where(r => r != null)
                .Select(r => r.Height > 0 ? r.Height : Math.Max(12, (r.FontSize > 0 ? r.FontSize : maxFontSize) * 1.35))
                .DefaultIfEmpty(Math.Max(12, maxFontSize * 1.35))
                .Max();
        }

        private static Paragraph BuildTextBoxParagraph(TextLineModel line, bool lineRtl, double availableWidth)
        {
            var paragraph = new Paragraph(BuildTextBoxParagraphProperties(lineRtl));
            var segments = BuildLineSegments(line).ToList();
            double fontScale = CalculateFontScale(segments, availableWidth);
            foreach (var segment in segments)
                paragraph.Append(BuildTextRun(segment.Run, segment.IsRightToLeft, fontScale));

            return paragraph;
        }

        private static IEnumerable<TextRenderSegment> BuildLineSegments(TextLineModel line)
        {
            TextRunModel previous = null;
            foreach (var run in OrderLineRuns(line).Where(r => r != null && !string.IsNullOrEmpty(r.Text)))
            {
                if (previous != null && ShouldInsertWordSpace(previous.Text, run.Text))
                    yield return new TextRenderSegment
                    {
                        Run = BuildInsertedSpaceRun(previous),
                        IsRightToLeft = ShouldUseRtlRun(previous) && ShouldUseRtlRun(run)
                    };

                yield return new TextRenderSegment { Run = run, IsRightToLeft = ShouldUseRtlRun(run) };
                previous = run;
            }
        }

        private sealed class TextRenderSegment
        {
            public TextRunModel Run { get; set; }
            public bool IsRightToLeft { get; set; }
        }

        private static bool ShouldInsertWordSpace(string previousText, string currentText)
        {
            if (string.IsNullOrEmpty(previousText) || string.IsNullOrEmpty(currentText))
                return false;
            if (EndsWithWhiteSpace(previousText) || StartsWithWhiteSpace(currentText))
                return false;

            char previous = LastNonWhiteSpace(previousText);
            char current = FirstNonWhiteSpace(currentText);
            if (previous == '\0' || current == '\0')
                return false;
            if (IsAttachToPreviousPunctuation(current) || IsAttachToNextPunctuation(previous))
                return false;
            if (char.IsPunctuation(previous) && char.IsPunctuation(current))
                return false;

            return true;
        }

        private static char FirstNonWhiteSpace(string text)
        {
            if (string.IsNullOrEmpty(text))
                return '\0';
            for (int i = 0; i < text.Length; i++)
            {
                if (!char.IsWhiteSpace(text[i]))
                    return text[i];
            }
            return '\0';
        }

        private static char LastNonWhiteSpace(string text)
        {
            if (string.IsNullOrEmpty(text))
                return '\0';
            for (int i = text.Length - 1; i >= 0; i--)
            {
                if (!char.IsWhiteSpace(text[i]))
                    return text[i];
            }
            return '\0';
        }

        private static bool IsAttachToPreviousPunctuation(char c)
        {
            return c == '.' || c == ',' || c == ':' || c == ';' ||
                   c == '!' || c == '?' || c == ')' || c == ']' || c == '}' ||
                   c == '\u060C' || c == '\u061B' || c == '\u061F' ||
                   c == '/' || c == '\\' || c == '-' || c == '\u2013' || c == '\u2014';
        }

        private static bool IsAttachToNextPunctuation(char c)
        {
            return c == '(' || c == '[' || c == '{' ||
                   c == '/' || c == '\\' || c == '-' || c == '\u2013' || c == '\u2014';
        }

        private static bool StartsWithWhiteSpace(string text)
        {
            return !string.IsNullOrEmpty(text) && char.IsWhiteSpace(text[0]);
        }

        private static bool EndsWithWhiteSpace(string text)
        {
            return !string.IsNullOrEmpty(text) && char.IsWhiteSpace(text[text.Length - 1]);
        }

        private static TextRunModel BuildInsertedSpaceRun(TextRunModel previous)
        {
            return new TextRunModel
            {
                Text = " ",
                FontName = previous == null ? "" : previous.FontName,
                FontSize = previous == null ? 11 : previous.FontSize,
                IsRightToLeft = previous != null && previous.IsRightToLeft
            };
        }

        private static bool ShouldUseRtlRun(TextRunModel source)
        {
            if (source == null)
                return false;
            string text = source.Text ?? "";
            if (RtlTextService.ContainsRtl(text))
                return true;
            if (ContainsAsciiLetterOrDigit(text))
                return false;
            return source.IsRightToLeft;
        }

        private static bool ContainsAsciiLetterOrDigit(string text)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            foreach (char c in text)
            {
                if ((c >= 'A' && c <= 'Z') ||
                    (c >= 'a' && c <= 'z') ||
                    (c >= '0' && c <= '9'))
                    return true;
            }
            return false;
        }

        private static ParagraphProperties BuildTextBoxParagraphProperties(bool rtl)
        {
            var properties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    LineRule = LineSpacingRuleValues.Auto
                },
                new Justification { Val = rtl ? JustificationValues.Right : JustificationValues.Left });
            if (rtl)
            {
                properties.PrependChild(new BiDi());
                properties.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            }
            return properties;
        }

        private static double CalculateFontScale(IList<TextRenderSegment> segments, double availableWidth)
        {
            if (segments == null || segments.Count == 0 || availableWidth <= 0)
                return 1.0;

            double estimatedWidth = segments.Sum(s => EstimateTextWidth(s == null ? null : s.Run));
            if (estimatedWidth <= 0 || estimatedWidth <= availableWidth)
                return 1.0;

            return Math.Max(0.05, Math.Min(1.0, availableWidth / estimatedWidth));
        }

        private static double EstimateTextWidth(TextRunModel run)
        {
            if (run == null || string.IsNullOrEmpty(run.Text))
                return 0;

            double fontSize = run.FontSize > 0 ? run.FontSize : 11;
            double width = 0;
            foreach (char c in run.Text)
            {
                if (char.IsWhiteSpace(c))
                    width += fontSize * 0.33;
                else if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9'))
                    width += fontSize * 0.56;
                else if (char.IsPunctuation(c))
                    width += fontSize * 0.28;
                else
                    width += fontSize * 0.58;
            }

            return width;
        }

        private static Run BuildTextRun(TextRunModel source, bool rtl, double fontScale)
        {
            string fontName = StripPdfFontSubsetPrefix(string.IsNullOrWhiteSpace(source.FontName) ? (rtl ? "Arial" : "Calibri") : source.FontName);
            double scaledFontSize = (source.FontSize > 0 ? source.FontSize : 11) * Math.Max(0.05, Math.Min(1.0, fontScale));
            string size = Math.Max(2, (int)Math.Round(scaledFontSize * 2.0)).ToString();
            var properties = new RunProperties(
                new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                new FontSize { Val = size },
                new FontSizeComplexScript { Val = size });
            if (rtl)
                properties.Append(new RightToLeftText());
            return new Run(properties, new Text(source.Text ?? "") { Space = SpaceProcessingModeValues.Preserve });
        }

        private static string StripPdfFontSubsetPrefix(string fontName)
        {
            if (string.IsNullOrWhiteSpace(fontName))
                return fontName ?? "";

            int plus = fontName.IndexOf('+');
            if (plus == 6 && fontName.Length > plus + 1)
            {
                bool subsetPrefix = true;
                for (int i = 0; i < plus; i++)
                {
                    char c = fontName[i];
                    if (c < 'A' || c > 'Z')
                    {
                        subsetPrefix = false;
                        break;
                    }
                }

                if (subsetPrefix)
                    return fontName.Substring(plus + 1);
            }

            return fontName;
        }

        private static void AppendFinalSectionProperties(Body body, PageModel page)
        {
            body.Append(BuildSectionProperties(page, false));
        }

        private static SectionProperties BuildSectionProperties(PageModel page, bool nextPage)
        {
            double width = page == null || page.Width <= 0 ? 612 : page.Width;
            double height = page == null || page.Height <= 0 ? 792 : page.Height;

            var props = new SectionProperties();
            if (nextPage)
                props.Append(new SectionType { Val = SectionMarkValues.NextPage });
            props.Append(new PageSize
            {
                Width = (UInt32Value)(uint)Math.Max(1, Math.Round(width * TwipsPerPoint)),
                Height = (UInt32Value)(uint)Math.Max(1, Math.Round(height * TwipsPerPoint))
            });
            props.Append(new PageMargin
            {
                Top = 0,
                Bottom = 0,
                Left = 0U,
                Right = 0U,
                Header = 0U,
                Footer = 0U,
                Gutter = 0
            });
            return props;
        }

        private static long ToEmu(double points)
        {
            return (long)Math.Round(Math.Max(0, points) * EmusPerPoint);
        }

        private static double Clamp(double value, double min, double max)
        {
            if (max < min) max = min;
            return Math.Max(min, Math.Min(max, value));
        }
    }
}
