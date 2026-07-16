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
        private const string FlowInnerFrameTwips = "120";
        private const string FlowListStyleId = "PdfFlowList";
        private const int FlowListFrameTwips = 120;
        private const int FlowListMarkerWidthTwips = 360;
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

                ct.ThrowIfCancellationRequested();
                using (var document = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = document.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    AddSettings(main, plan);

                    var body = main.Document.Body;
                    var pages = layout.Pages == null ? new System.Collections.Generic.List<PageModel>() : layout.Pages.ToList();
                    AddNativeTableWrittenSummary(layout, pages);
                    var footerNumber = DetectFirstPageNumber(pages);
                    string footerRelId = footerNumber == null ? null : AddPageNumberFooter(main, footerNumber.DisplayText);
                    uint drawingId = 1;
                    for (int i = 0; i < pages.Count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        int? sectionStart = i == 0 && footerNumber != null ? (int?)footerNumber.Number : null;
                        AppendPage(body, pages[i], plan, i < pages.Count - 1, footerRelId, sectionStart, ref drawingId);
                        progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                    }

                    AppendFinalSectionProperties(
                        body,
                        pages.LastOrDefault(),
                        footerRelId,
                        pages.Count == 1 && footerNumber != null ? (int?)footerNumber.Number : null);
                    main.Document.Save();
                }

                _validator.Validate(savePath);
            }, ct);
        }

        private static void AppendPage(
            Body body,
            PageModel page,
            ResolvedConversionPlan plan,
            bool hasNextPage,
            string footerRelId,
            int? sectionStartNumber,
            ref uint drawingId)
        {
            bool wroteContent = false;
            if (IsFlowPage(page))
                AppendFlowPage(body, page, plan, ref wroteContent);
            else
                AppendAbsolutePage(body, page, plan, ref drawingId, ref wroteContent);

            if (!wroteContent)
            {
                var empty = BuildAbsoluteHostParagraph();
                empty.Append(new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve }));
                body.Append(empty);
                wroteContent = true;
            }

            if (hasNextPage)
                AppendSectionBreakParagraph(body, page, true, footerRelId, sectionStartNumber);
        }

        private static void AppendFlowPage(Body body, PageModel page, ResolvedConversionPlan plan, ref bool wroteContent)
        {
            foreach (var item in EnumeratePageContent(page))
            {
                if (item.Table != null)
                    AppendNativeTable(body, item.Table, page, ref wroteContent);
                else if (item.Block != null)
                    AppendFlowBlock(body, item.Block, page, plan, ref wroteContent);
            }
        }

        private static void AppendAbsolutePage(Body body, PageModel page, ResolvedConversionPlan plan, ref uint drawingId, ref bool wroteContent)
        {
            Paragraph absoluteParagraph = null;
            if (page != null)
            {
                foreach (var item in EnumeratePageContent(page))
                {
                    if (item.Table != null)
                    {
                        FlushAbsoluteParagraph(body, ref absoluteParagraph, ref wroteContent);
                        AppendNativeTable(body, item.Table, page, ref wroteContent);
                        continue;
                    }

                    if (item.Block == null)
                        continue;

                    foreach (var line in EnumerateBlockLines(item.Block))
                    {
                        if (!LineHasText(line))
                            continue;
                        if (IsDetectedPageNumberLine(line, page, out _, out _))
                            continue;

                        if (absoluteParagraph == null)
                            absoluteParagraph = BuildAbsoluteHostParagraph();
                        absoluteParagraph.Append(new Run(BuildAbsoluteTextBox(line, page, plan, drawingId++)));
                    }
                }
            }

            FlushAbsoluteParagraph(body, ref absoluteParagraph, ref wroteContent);
        }

        private static Paragraph BuildAbsoluteHostParagraph()
        {
            var paragraphProperties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    Line = "1",
                    LineRule = LineSpacingRuleValues.Exact
                });

            return new Paragraph { ParagraphProperties = paragraphProperties };
        }

        private static void FlushAbsoluteParagraph(Body body, ref Paragraph paragraph, ref bool wroteContent)
        {
            if (paragraph == null)
                return;

            if (!paragraph.Elements<Run>().Any())
                paragraph.Append(new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve }));
            body.Append(paragraph);
            paragraph = null;
            wroteContent = true;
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

        private static void AddNativeTableWrittenSummary(NativePdfLayoutResult layout, IList<PageModel> pages)
        {
            if (layout == null || layout.Warnings == null)
                return;

            int count = pages == null
                ? 0
                : pages.Sum(p => p == null || p.NativeTables == null ? 0 : p.NativeTables.Count);
            layout.Warnings.Add("NativeTablesWritten=" + count);
        }

        private static string AddPageNumberFooter(MainDocumentPart main, string displayText)
        {
            var footerPart = main.AddNewPart<FooterPart>();
            string cachedText = string.IsNullOrWhiteSpace(displayText) ? "1" : displayText.Trim();
            var field = new SimpleField { Instruction = "PAGE" };
            field.Append(new Run(BuildFooterRunProperties(), new Text(cachedText) { Space = SpaceProcessingModeValues.Preserve }));
            footerPart.Footer = new Footer(
                new Paragraph(
                    new ParagraphProperties(new Justification { Val = JustificationValues.Center }),
                    field));
            footerPart.Footer.Save();
            return main.GetIdOfPart(footerPart);
        }

        private static RunProperties BuildFooterRunProperties()
        {
            return new RunProperties(
                new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", ComplexScript = "Calibri" },
                new FontSize { Val = "20" },
                new FontSizeComplexScript { Val = "20" });
        }

        private static IEnumerable<TextBlockModel> EnumerateBlocks(PageModel page)
        {
            if (page == null || page.Blocks == null)
                yield break;

            foreach (var block in page.Blocks.OrderByDescending(b => b == null ? double.MinValue : b.Y + b.Height).ThenBy(b => b == null ? 0 : b.X))
            {
                if (block == null)
                    continue;
                yield return block;
            }
        }

        private static IEnumerable<PageContentItem> EnumeratePageContent(PageModel page)
        {
            if (page == null)
                yield break;

            var items = new List<PageContentItem>();
            if (page.Blocks != null)
            {
                items.AddRange(page.Blocks
                    .Where(b => b != null)
                    .Select(b => new PageContentItem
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
                    .Select(t => new PageContentItem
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

        private sealed class PageContentItem
        {
            public TextBlockModel Block { get; set; }
            public NativeTableModel Table { get; set; }
            public double Top { get; set; }
            public double X { get; set; }
            public int SourceOrder { get; set; }
        }

        private static IEnumerable<TextLineModel> EnumerateBlockLines(TextBlockModel block)
        {
            if (block == null || block.Lines == null)
                yield break;

            foreach (var line in block.Lines.OrderByDescending(l => l == null ? double.MinValue : l.Y).ThenBy(l => l == null ? 0 : l.X))
            {
                if (line == null || line.Runs == null)
                    continue;
                yield return line;
            }
        }

        private static bool IsNormalizedFlowBlock(TextBlockModel block, PageModel page)
        {
            return block != null &&
                   block.Lines != null &&
                   block.Lines.Count(l => LineHasText(l) && !IsDetectedPageNumberLine(l, page, out _, out _)) > 1;
        }

        private static bool IsFlowPage(PageModel page)
        {
            return EnumerateBlocks(page).Any(b => IsNormalizedFlowBlock(b, page));
        }

        private static bool LineHasText(TextLineModel line)
        {
            return line != null &&
                   line.Runs != null &&
                   line.Runs.Any(r => r != null && !string.IsNullOrEmpty(r.Text));
        }

        private static void AppendFlowBlock(Body body, TextBlockModel block, PageModel page, ResolvedConversionPlan plan, ref bool wroteContent)
        {
            var currentBodyLines = new List<TextLineModel>();
            foreach (var line in EnumerateBlockLines(block))
            {
                if (!LineHasText(line))
                    continue;
                if (IsDetectedPageNumberLine(line, page, out _, out _))
                    continue;

                if (IsListLine(line))
                {
                    FlushFlowBodyLines(body, currentBodyLines, block, page, plan, ref wroteContent);
                    body.Append(BuildFlowListTable(line, block, page, plan));
                    wroteContent = true;
                    continue;
                }

                currentBodyLines.Add(line);
            }

            FlushFlowBodyLines(body, currentBodyLines, block, page, plan, ref wroteContent);
        }

        private static void FlushFlowBodyLines(Body body, IList<TextLineModel> lines, TextBlockModel block, PageModel page, ResolvedConversionPlan plan, ref bool wroteContent)
        {
            if (lines == null || lines.Count == 0)
                return;

            var lineList = lines.Where(LineHasText).ToList();
            if (ShouldSplitShortFinalSourceLine(lineList, block, page))
            {
                body.Append(BuildFlowParagraph(lineList.Take(lineList.Count - 1), block, page, plan, false));
                body.Append(BuildFlowParagraph(new[] { lineList[lineList.Count - 1] }, block, page, plan, false, true));
            }
            else
            {
                body.Append(BuildFlowParagraph(lineList, block, page, plan, false));
            }

            lines.Clear();
            wroteContent = true;
        }

        private static Paragraph BuildFlowParagraph(IEnumerable<TextLineModel> lines, TextBlockModel block, PageModel page, ResolvedConversionPlan plan, bool listItem, bool continuation = false)
        {
            var lineList = (lines ?? Enumerable.Empty<TextLineModel>()).Where(LineHasText).ToList();
            var segments = BuildFlowSegments(lineList, listItem).ToList();
            string paragraphText = string.Concat(segments.Select(s => s.Run == null ? "" : s.Run.Text));
            bool rtl = IsParagraphRightToLeft(paragraphText);

            var paragraph = new Paragraph();
            paragraph.ParagraphProperties = BuildFlowParagraphProperties(block, page, paragraphText, rtl, listItem, lineList, continuation);
            foreach (var segment in segments)
                paragraph.Append(BuildTextRun(segment.Run, segment.IsRightToLeft, 1.0));
            return paragraph;
        }

        private static ParagraphProperties BuildFlowParagraphProperties(
            TextBlockModel block,
            PageModel page,
            string text,
            bool rtl,
            bool listItem,
            IList<TextLineModel> lines,
            bool continuation = false)
        {
            var properties = new ParagraphProperties();
            bool heading = !continuation && !listItem && IsSourceHeading(block, page, text, lines);

            if (heading)
            {
                properties.Append(new KeepNext());
                properties.Append(new KeepLines());
            }
            if (rtl)
                properties.Append(new BiDi());

            properties.Append(new SpacingBetweenLines
            {
                Before = heading ? "160" : "0",
                After = "120",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });

            if (listItem)
            {
                properties.Append(new Justification { Val = JustificationValues.Start });
                return properties;
            }

            properties.Append(new Indentation
            {
                Left = FlowInnerFrameTwips,
                Right = FlowInnerFrameTwips
            });

            bool centered = heading && IsSourceCentered(block, page);
            if (centered)
                properties.Append(new Justification { Val = JustificationValues.Center });
            else if (!continuation && ShouldJustifyFlowParagraph(text, lines, heading))
                properties.Append(new Justification { Val = JustificationValues.Both });
            else
                properties.Append(new Justification { Val = JustificationValues.Start });

            return properties;
        }

        private static void AppendNativeTable(Body body, NativeTableModel table, PageModel page, ref bool wroteContent)
        {
            if (body == null || table == null || table.Rows == null || table.Rows.Count == 0)
                return;

            body.Append(BuildNativeWordTable(table, page));
            wroteContent = true;
        }

        private static Table BuildNativeWordTable(NativeTableModel table, PageModel page)
        {
            int contentWidth = GetFlowContentWidthTwips(page);
            int sideMargin = GetSideMarginTwips(page == null || page.Width <= 0 ? 612 : page.Width);
            int sourceLeft = Math.Max(0, (int)Math.Round(Math.Max(0, table.X) * TwipsPerPoint));
            int indent = Math.Max(0, sourceLeft - sideMargin);
            int desiredWidth = Math.Max(1, (int)Math.Round(Math.Max(1, table.Width) * TwipsPerPoint));
            if (indent >= contentWidth)
                indent = 0;
            int tableWidth = Math.Max(1, Math.Min(desiredWidth, Math.Max(1, contentWidth - indent)));
            var columnWidths = GetNativeColumnWidthsTwips(table, tableWidth);

            var properties = new TableProperties(
                new TableStyle { Val = "TableGrid" },
                new TableWidth { Width = tableWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableIndentation { Width = indent, Type = TableWidthUnitValues.Dxa },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4, Color = "808080" },
                    new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "808080" },
                    new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "808080" },
                    new RightBorder { Val = BorderValues.Single, Size = 4, Color = "808080" },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "808080" },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "808080" }),
                new TableLayout { Type = TableLayoutValues.Fixed },
                new TableCellMarginDefault(
                    new TopMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                    new TableCellLeftMargin { Width = 60, Type = TableWidthValues.Dxa },
                    new BottomMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                    new TableCellRightMargin { Width = 60, Type = TableWidthValues.Dxa }));

            var wordTable = new Table(properties);
            wordTable.Append(new TableGrid(columnWidths.Select(w => new GridColumn { Width = w.ToString() })));

            foreach (var sourceRow in (table.Rows ?? new List<NativeTableRowModel>()).OrderBy(r => r.RowNumber))
            {
                var row = new TableRow();
                var cells = (sourceRow.Cells ?? new List<NativeTableCellModel>()).OrderBy(c => c.ColumnNumber).ToList();
                for (int i = 0; i < cells.Count; i++)
                {
                    int width = columnWidths.Count == 0 ? tableWidth : columnWidths[Math.Min(i, columnWidths.Count - 1)];
                    row.Append(BuildNativeTableCell(cells[i], width));
                }
                wordTable.Append(row);
            }

            return wordTable;
        }

        private static IList<int> GetNativeColumnWidthsTwips(NativeTableModel table, int tableWidth)
        {
            var firstRow = table == null || table.Rows == null
                ? null
                : table.Rows.OrderBy(r => r.RowNumber).FirstOrDefault(r => r.Cells != null && r.Cells.Count > 0);
            var widths = firstRow == null
                ? new List<double>()
                : firstRow.Cells.OrderBy(c => c.ColumnNumber).Select(c => Math.Max(0, c.Width)).ToList();
            if (widths.Count == 0)
                return new List<int> { Math.Max(1, tableWidth) };

            double total = widths.Sum();
            if (total <= 0)
                total = widths.Count;

            var result = new List<int>();
            int used = 0;
            for (int i = 0; i < widths.Count; i++)
            {
                int width = i == widths.Count - 1
                    ? Math.Max(1, tableWidth - used)
                    : Math.Max(1, (int)Math.Round(tableWidth * ((total <= 0 ? 1.0 : widths[i]) / total)));
                result.Add(width);
                used += width;
            }

            int drift = tableWidth - result.Sum();
            if (result.Count > 0 && drift != 0)
                result[result.Count - 1] = Math.Max(1, result[result.Count - 1] + drift);
            return result;
        }

        private static TableCell BuildNativeTableCell(NativeTableCellModel cell, int width)
        {
            var properties = new TableCellProperties(
                new TableCellWidth { Width = Math.Max(1, width).ToString(), Type = TableWidthUnitValues.Dxa });

            string fill = NormalizeFillColor(cell == null ? "" : cell.FillColor);
            if (!string.IsNullOrWhiteSpace(fill))
                properties.Append(new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = fill });
            properties.Append(new TableCellMargin(
                new TopMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                new LeftMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                new BottomMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                new RightMargin { Width = "60", Type = TableWidthUnitValues.Dxa }));

            return new TableCell(properties, BuildNativeTableCellParagraph(cell));
        }

        private static Paragraph BuildNativeTableCellParagraph(NativeTableCellModel cell)
        {
            var lines = cell == null || cell.Lines == null || cell.Lines.Count == 0
                ? BuildSingleCellLine(cell).ToList()
                : cell.Lines.ToList();
            var segments = BuildFlowSegments(lines).Where(s => s != null && s.Run != null).ToList();
            string text = string.Concat(segments.Select(s => s.Run.Text ?? ""));
            bool rtl = IsParagraphRightToLeft(text);
            var properties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    Line = "240",
                    LineRule = LineSpacingRuleValues.Auto
                },
                new Justification { Val = JustificationValues.Start });
            if (rtl)
            {
                properties.PrependChild(new BiDi());
                properties.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            }

            var paragraph = new Paragraph(properties);
            foreach (var segment in segments)
                paragraph.Append(BuildTextRun(segment.Run, segment.IsRightToLeft, 1.0));
            if (!paragraph.Elements<Run>().Any())
                paragraph.Append(new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve }));
            return paragraph;
        }

        private static IEnumerable<TextLineModel> BuildSingleCellLine(NativeTableCellModel cell)
        {
            var runs = cell == null || cell.Runs == null
                ? new List<TextRunModel>()
                : cell.Runs.Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text)).OrderBy(r => r.X).ToList();
            if (runs.Count == 0)
                yield break;

            yield return new TextLineModel
            {
                LineNumber = 1,
                IsRightToLeft = IsParagraphRightToLeft(string.Join(" ", runs.Select(r => r.Text))),
                Runs = runs,
                X = runs.Min(r => r.X),
                Y = runs.Min(r => r.Y),
                Width = runs.Max(r => r.X + Math.Max(0, r.Width)) - runs.Min(r => r.X),
                Height = runs.Max(r => r.Y + Math.Max(0, r.Height)) - runs.Min(r => r.Y)
            };
        }

        private static string NormalizeFillColor(string fill)
        {
            if (string.IsNullOrWhiteSpace(fill))
                return "";

            string value = fill.Trim();
            if (value.StartsWith("#", StringComparison.Ordinal))
                value = value.Substring(1);
            string hex = new string(value.Where(IsHexDigit).ToArray());
            if (hex.Length >= 6)
                return hex.Substring(0, 6).ToUpperInvariant();

            return "D9EAF7";
        }

        private static bool IsHexDigit(char c)
        {
            return (c >= '0' && c <= '9') ||
                   (c >= 'A' && c <= 'F') ||
                   (c >= 'a' && c <= 'f');
        }

        private static Table BuildFlowListTable(TextLineModel line, TextBlockModel block, PageModel page, ResolvedConversionPlan plan)
        {
            var parts = SplitListLine(line);
            bool rtl = IsParagraphRightToLeft(string.Concat(parts.TextSegments.Select(s => s.Run == null ? "" : s.Run.Text))) ||
                       line != null && line.IsRightToLeft;
            int tableWidth = Math.Max(1, GetFlowContentWidthTwips(page) - FlowListFrameTwips * 2);
            int markerWidth = Math.Max(1, Math.Min(FlowListMarkerWidthTwips, tableWidth / 2));
            int textWidth = Math.Max(1, tableWidth - markerWidth);

            var properties = new TableProperties(
                new TableStyle { Val = FlowListStyleId },
                new TableWidth { Width = tableWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableJustification { Val = TableRowAlignmentValues.Center },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new BottomBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil },
                    new InsideHorizontalBorder { Val = BorderValues.Nil },
                    new InsideVerticalBorder { Val = BorderValues.Nil }),
                new TableLayout { Type = TableLayoutValues.Fixed },
                new TableCellMarginDefault(
                    new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellLeftMargin { Width = 0, Type = TableWidthValues.Dxa },
                    new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellRightMargin { Width = 0, Type = TableWidthValues.Dxa }));

            var grid = rtl
                ? new TableGrid(new GridColumn { Width = textWidth.ToString() }, new GridColumn { Width = markerWidth.ToString() })
                : new TableGrid(new GridColumn { Width = markerWidth.ToString() }, new GridColumn { Width = textWidth.ToString() });
            var markerCell = BuildFlowListCell(parts.MarkerSegments, markerWidth, rtl, true);
            var textCell = BuildFlowListCell(parts.TextSegments, textWidth, rtl, false);
            var row = rtl ? new TableRow(textCell, markerCell) : new TableRow(markerCell, textCell);
            return new Table(properties, grid, row);
        }

        private static TableCell BuildFlowListCell(IList<TextRenderSegment> segments, int width, bool rtl, bool markerCell)
        {
            var cellProperties = new TableCellProperties(
                new TableCellWidth { Width = Math.Max(1, width).ToString(), Type = TableWidthUnitValues.Dxa },
                new TableCellMargin(
                    new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new LeftMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new RightMargin { Width = "0", Type = TableWidthUnitValues.Dxa }));
            var paragraphProperties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    Line = "240",
                    LineRule = LineSpacingRuleValues.Auto
                },
                new Justification { Val = JustificationValues.Start });
            if (rtl)
                paragraphProperties.PrependChild(new BiDi());
            var paragraph = new Paragraph(paragraphProperties);
            var contentSegments = segments == null ? new List<TextRenderSegment>() : segments.Where(s => s != null && s.Run != null).ToList();
            foreach (var segment in contentSegments)
                paragraph.Append(BuildTextRun(segment.Run, segment.IsRightToLeft, 1.0));
            if (markerCell && contentSegments.Count > 0)
                paragraph.Append(BuildTextRun(BuildInsertedSpaceRun(contentSegments[contentSegments.Count - 1].Run, "\u00A0"), rtl, 1.0));
            if (!paragraph.Elements<Run>().Any())
                paragraph.Append(new Run(new Text("") { Space = SpaceProcessingModeValues.Preserve }));
            return new TableCell(cellProperties, paragraph);
        }

        private static FlowListParts SplitListLine(TextLineModel line)
        {
            var segments = BuildLineSegments(line).Where(s => s != null && s.Run != null).ToList();
            int first = segments.FindIndex(s => !string.IsNullOrWhiteSpace(s.Run.Text));
            if (first < 0)
                return new FlowListParts();

            int markerEnd = first + 1;
            string markerText = segments[first].Run.Text ?? "";
            int next = markerEnd;
            while (next < segments.Count && string.IsNullOrWhiteSpace(segments[next].Run.Text))
                next++;
            if (IsAllListDigits(markerText) &&
                next < segments.Count &&
                IsListMarkerSuffix(segments[next].Run.Text))
                markerEnd = next + 1;

            int textStart = markerEnd;
            while (textStart < segments.Count && string.IsNullOrWhiteSpace(segments[textStart].Run.Text))
                textStart++;

            return new FlowListParts
            {
                MarkerSegments = segments.Skip(first).Take(markerEnd - first).Where(s => !string.IsNullOrWhiteSpace(s.Run.Text)).ToList(),
                TextSegments = segments.Skip(textStart).ToList()
            };
        }

        private sealed class FlowListParts
        {
            public IList<TextRenderSegment> MarkerSegments { get; set; } = new List<TextRenderSegment>();
            public IList<TextRenderSegment> TextSegments { get; set; } = new List<TextRenderSegment>();
        }

        private static bool ShouldJustifyFlowParagraph(string text, IList<TextLineModel> lines, bool heading)
        {
            if (heading)
                return false;
            var textLines = (lines ?? new List<TextLineModel>()).Where(LineHasText).ToList();
            if (textLines.Count <= 1)
                return false;
            if (ContainsMixedRtlAndLatin(text))
                return false;
            if (IsTechnicalOrLabelLike(text))
                return false;
            if (IsCaptionLike(text))
                return false;
            if (IsTableLikeFlow(textLines))
                return false;
            return true;
        }

        private static bool ShouldSplitShortFinalSourceLine(IList<TextLineModel> lines, TextBlockModel block, PageModel page)
        {
            var lineList = (lines ?? new List<TextLineModel>()).Where(LineHasText).ToList();
            if (lineList.Count < 3)
                return false;

            string text = string.Concat(BuildFlowSegments(lineList).Select(s => s.Run == null ? "" : s.Run.Text));
            if (!ShouldJustifyFlowParagraph(text, lineList, IsSourceHeading(block, page, text, lineList)))
                return false;

            var mainLines = lineList.Take(lineList.Count - 1).ToList();
            var finalLine = lineList[lineList.Count - 1];
            double mainWidth = Median(mainLines.Select(EffectiveLineWidth).Where(w => w > 0).ToList());
            double finalWidth = EffectiveLineWidth(finalLine);
            int mainChars = (int)Math.Round(Median(mainLines.Select(l => CountMeaningfulChars(GetLineText(l))).Where(c => c > 0).Select(c => (double)c).ToList()));
            int finalChars = CountMeaningfulChars(GetLineText(finalLine));
            return finalWidth > 0 &&
                   mainWidth > 0 &&
                   finalChars > 0 &&
                   (finalWidth <= mainWidth * 0.65 || finalChars <= Math.Max(1, mainChars) * 0.65);
        }

        private static bool ContainsMixedRtlAndLatin(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            bool rtl = RtlTextService.ContainsRtl(text);
            bool latin = text.Any(c => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'));
            return rtl && latin;
        }

        private static bool IsTechnicalOrLabelLike(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            string trimmed = text.Trim();
            if (trimmed.Length <= 90 && trimmed.EndsWith(":", StringComparison.Ordinal))
                return true;

            int meaningful = 0;
            int latinDigitsSymbols = 0;
            int digitOrTechnicalSymbols = 0;
            bool hasTechnicalSymbol = false;
            foreach (char c in trimmed)
            {
                if (char.IsWhiteSpace(c))
                    continue;

                meaningful++;
                bool latin = (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
                bool digit = char.IsDigit(c);
                bool technicalSymbol = c == ':' || c == '+' || c == '=' || c == '/' || c == '\\' ||
                                       c == '_' || c == '|' || c == '@' || c == '#' || c == '%' ||
                                       c == '<' || c == '>' || c == '[' || c == ']' || c == '(' ||
                                       c == ')' || c == '-';
                if (technicalSymbol)
                    hasTechnicalSymbol = true;
                if (digit || technicalSymbol)
                    digitOrTechnicalSymbols++;
                if (latin || digit || technicalSymbol)
                    latinDigitsSymbols++;
            }

            if (meaningful == 0)
                return false;

            double ratio = latinDigitsSymbols / (double)meaningful;
            return hasTechnicalSymbol && ratio >= 0.20 ||
                   digitOrTechnicalSymbols >= 2 && ratio >= 0.35;
        }

        private static bool IsCaptionLike(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            string trimmed = text.Trim();
            if (trimmed.Length > 140)
                return false;
            return trimmed.StartsWith("Figure ", StringComparison.OrdinalIgnoreCase) ||
                   trimmed.StartsWith("Fig. ", StringComparison.OrdinalIgnoreCase) ||
                   trimmed.StartsWith("Table ", StringComparison.OrdinalIgnoreCase) ||
                   trimmed.StartsWith("\u0634\u06A9\u0644 ", StringComparison.Ordinal) ||
                   trimmed.StartsWith("\u062C\u062F\u0648\u0644 ", StringComparison.Ordinal);
        }

        private static bool IsTableLikeFlow(IList<TextLineModel> lines)
        {
            var rows = (lines ?? new List<TextLineModel>())
                .Select(l => OrderLineRuns(l).Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text)).ToList())
                .Where(r => r.Count >= 2)
                .ToList();
            if (rows.Count < 2)
                return false;

            int columns = rows[0].Count;
            if (columns < 2 || rows.Any(r => r.Count != columns))
                return false;

            for (int column = 0; column < columns; column++)
            {
                double min = rows.Min(r => r[column].X);
                double max = rows.Max(r => r[column].X);
                if (max - min > 8.0)
                    return false;
            }

            return true;
        }

        private static bool IsParagraphRightToLeft(string text)
        {
            return !string.IsNullOrWhiteSpace(text) &&
                   (RtlTextService.IsDominantRtl(text) || RtlTextService.ContainsRtl(text));
        }

        private static IEnumerable<TextRenderSegment> BuildFlowSegments(IList<TextLineModel> lines, bool listItem = false)
        {
            TextRenderSegment previous = null;
            foreach (var line in lines ?? Enumerable.Empty<TextLineModel>())
            {
                foreach (var segment in BuildLineSegments(line, listItem))
                {
                    if (previous != null && ShouldInsertWordSpace(previous.Run == null ? "" : previous.Run.Text, segment.Run == null ? "" : segment.Run.Text))
                    {
                        string insertedText = listItem && IsListMarkerText(previous.Run == null ? "" : previous.Run.Text) ? "\u00A0" : " ";
                        yield return new TextRenderSegment
                        {
                            Run = BuildInsertedSpaceRun(previous.Run, insertedText),
                            IsRightToLeft = previous.IsRightToLeft && segment.IsRightToLeft
                        };
                    }

                    yield return segment;
                    previous = segment;
                }
            }
        }

        private static bool IsListLine(TextLineModel line)
        {
            string text = string.Concat(BuildLineSegments(line).Select(s => s.Run == null ? "" : s.Run.Text)).TrimStart();
            if (string.IsNullOrEmpty(text))
                return false;

            char first = text[0];
            if (first == '\u2022' || first == '-' || first == '*' || first == '\u25CF' || first == '\u25E6')
                return true;

            int index = 0;
            while (index < text.Length && IsListDigit(text[index]))
                index++;
            return index > 0 &&
                   index < text.Length &&
                   (text[index] == '.' ||
                    text[index] == ')' ||
                    text[index] == '\u06D4' ||
                    char.IsWhiteSpace(text[index]));
        }

        private static bool IsListMarkerText(string text)
        {
            text = string.IsNullOrWhiteSpace(text) ? "" : text.Trim();
            if (text.Length == 0)
                return false;

            char first = text[0];
            if (text.Length == 1 && (first == '\u2022' || first == '-' || first == '*' || first == '\u25CF' || first == '\u25E6'))
                return true;

            int index = 0;
            while (index < text.Length && IsListDigit(text[index]))
                index++;
            if (index == 0)
                return false;
            if (index == text.Length)
                return true;
            return index == text.Length - 1 &&
                   (text[index] == '.' || text[index] == ')' || text[index] == '\u06D4');
        }

        private static bool IsListDigit(char c)
        {
            return (c >= '0' && c <= '9') ||
                   (c >= '\u06F0' && c <= '\u06F9') ||
                   (c >= '\u0660' && c <= '\u0669');
        }

        private static bool IsSourceCentered(TextBlockModel block, PageModel page)
        {
            if (block == null || page == null || page.Width <= 0 || block.Width <= 0)
                return false;

            double sourceCenter = block.X + block.Width / 2.0;
            double pageCenter = page.Width / 2.0;
            return Math.Abs(sourceCenter - pageCenter) <= page.Width * 0.08;
        }

        private static bool IsSourceHeading(TextBlockModel block, PageModel page, string text, IList<TextLineModel> lines)
        {
            var lineList = (lines ?? new List<TextLineModel>()).Where(LineHasText).ToList();
            if (block == null || page == null || page.Height <= 0 || lineList.Count != 1 || string.IsNullOrWhiteSpace(text))
                return false;
            if (IsRunningHeaderNearTop(block, page))
                return false;

            double sourceFont = Median(lineList.SelectMany(l => l.Runs ?? new List<TextRunModel>()).Select(r => r == null ? 0 : r.FontSize).Where(s => s > 0).ToList());
            double bodyFont = GetPageMedianFontSize(page);
            if (sourceFont <= 0 || bodyFont <= 0)
                return false;

            double gapBelow = GetGapBelow(block, page);
            return sourceFont >= Math.Max(13.0, bodyFont * 1.20) &&
                   gapBelow >= Math.Max(8.0, sourceFont * 0.65);
        }

        private static bool IsRunningHeaderNearTop(TextBlockModel block, PageModel page)
        {
            if (block == null || page == null || page.Height <= 0)
                return false;
            return block.Y + Math.Max(0, block.Height) >= page.Height * 0.90;
        }

        private static double GetGapBelow(TextBlockModel block, PageModel page)
        {
            if (block == null || page == null || page.Blocks == null)
                return 0;

            double blockBottom = block.Y;
            double closestTopBelow = page.Blocks
                .Where(b => b != null && !ReferenceEquals(b, block))
                .Select(b => b.Y + Math.Max(0, b.Height))
                .Where(top => top <= blockBottom)
                .DefaultIfEmpty(double.MinValue)
                .Max();
            if (closestTopBelow == double.MinValue)
                return 0;
            return Math.Max(0, blockBottom - closestTopBelow);
        }

        private static double GetPageMedianFontSize(PageModel page)
        {
            if (page == null)
                return 0;

            var sizes = EnumerateBlocks(page)
                .SelectMany(EnumerateBlockLines)
                .Where(l => !IsDetectedPageNumberLine(l, page, out _, out _))
                .SelectMany(l => l.Runs ?? new List<TextRunModel>())
                .Where(r => r != null && r.FontSize > 0)
                .Select(r => r.FontSize)
                .ToList();
            return Median(sizes);
        }

        private static double Median(IList<double> values)
        {
            var sorted = (values ?? new List<double>()).Where(v => v > 0).OrderBy(v => v).ToList();
            if (sorted.Count == 0)
                return 0;
            int middle = sorted.Count / 2;
            if (sorted.Count % 2 == 1)
                return sorted[middle];
            return (sorted[middle - 1] + sorted[middle]) / 2.0;
        }

        private static double EffectiveLineWidth(TextLineModel line)
        {
            if (line == null || line.Runs == null)
                return 0;
            double minX = line.Runs.Where(r => r != null).Select(r => r.X).DefaultIfEmpty(0).Min();
            double maxX = line.Runs.Where(r => r != null).Select(r => r.X + Math.Max(0, r.Width)).DefaultIfEmpty(0).Max();
            return Math.Max(0, maxX - minX);
        }

        private static string GetLineText(TextLineModel line)
        {
            return string.Concat(BuildLineSegments(line).Select(s => s.Run == null ? "" : s.Run.Text));
        }

        private static int CountMeaningfulChars(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return 0;
            return text.Count(c => !char.IsWhiteSpace(c));
        }

        private static int GetFlowContentWidthTwips(PageModel page)
        {
            double width = page == null || page.Width <= 0 ? 612 : page.Width;
            int pageWidth = Math.Max(1, (int)Math.Round(width * TwipsPerPoint));
            int sideMargin = GetSideMarginTwips(width);
            return Math.Max(1, pageWidth - sideMargin * 2);
        }

        private static int GetSideMarginTwips(double pageWidthPoints)
        {
            return Math.Max(1, (int)Math.Round(Math.Max(42.0, pageWidthPoints * 0.07) * TwipsPerPoint));
        }

        private static bool IsAllListDigits(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;
            return text.Trim().All(IsListDigit);
        }

        private static bool IsListMarkerSuffix(string text)
        {
            text = string.IsNullOrWhiteSpace(text) ? "" : text.Trim();
            return text == "." || text == ")" || text == "\u06D4";
        }

        private static PageNumberInfo DetectFirstPageNumber(IList<PageModel> pages)
        {
            foreach (var page in pages ?? Enumerable.Empty<PageModel>())
            {
                foreach (var line in EnumerateBlocks(page).SelectMany(EnumerateBlockLines))
                {
                    if (IsDetectedPageNumberLine(line, page, out int number, out string displayText))
                        return new PageNumberInfo { Number = number, DisplayText = displayText };
                }
            }

            return null;
        }

        private static bool IsDetectedPageNumberLine(TextLineModel line, PageModel page, out int number, out string displayText)
        {
            number = 0;
            displayText = "";
            if (line == null || page == null || page.Width <= 0 || page.Height <= 0)
                return false;

            displayText = string.Concat(BuildLineSegments(line).Select(s => s.Run == null ? "" : s.Run.Text)).Trim();
            if (string.IsNullOrWhiteSpace(displayText))
                return false;

            string normalized = NormalizePageNumberDigits(displayText);
            if (string.IsNullOrEmpty(normalized) || normalized.Any(c => !char.IsDigit(c) && !char.IsWhiteSpace(c)))
                return false;

            string digits = new string(normalized.Where(char.IsDigit).ToArray());
            if (digits.Length == 0 || !int.TryParse(digits, out number) || number <= 0)
                return false;

            double lineCenter = line.X + line.Width / 2.0;
            double pageCenter = page.Width / 2.0;
            bool centered = Math.Abs(lineCenter - pageCenter) <= page.Width * 0.08;
            bool nearBottom = line.Y <= page.Height * 0.12;
            return centered && nearBottom;
        }

        private static string NormalizePageNumberDigits(string text)
        {
            if (string.IsNullOrEmpty(text))
                return "";

            var chars = text.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                char c = chars[i];
                if (c >= '\u06F0' && c <= '\u06F9')
                    chars[i] = (char)('0' + (c - '\u06F0'));
                else if (c >= '\u0660' && c <= '\u0669')
                    chars[i] = (char)('0' + (c - '\u0660'));
            }

            return new string(chars);
        }

        private sealed class PageNumberInfo
        {
            public int Number { get; set; }
            public string DisplayText { get; set; }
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

        private static IEnumerable<TextRenderSegment> BuildLineSegments(TextLineModel line, bool listItem = false)
        {
            TextRunModel previous = null;
            foreach (var run in OrderLineRuns(line).Where(r => r != null && !string.IsNullOrEmpty(r.Text)))
            {
                if (previous != null && ShouldInsertWordSpace(previous.Text, run.Text))
                {
                    string insertedText = listItem && IsListMarkerText(previous.Text) ? "\u00A0" : " ";
                    yield return new TextRenderSegment
                    {
                        Run = BuildInsertedSpaceRun(previous, insertedText),
                        IsRightToLeft = ShouldUseRtlRun(previous) && ShouldUseRtlRun(run)
                    };
                }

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
            return BuildInsertedSpaceRun(previous, " ");
        }

        private static TextRunModel BuildInsertedSpaceRun(TextRunModel previous, string text)
        {
            return new TextRunModel
            {
                Text = string.IsNullOrEmpty(text) ? " " : text,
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

        private static void AppendSectionBreakParagraph(Body body, PageModel page, bool nextPage, string footerRelId, int? sectionStartNumber)
        {
            var properties = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "0",
                    Line = "20",
                    LineRule = LineSpacingRuleValues.Exact
                },
                new Justification { Val = JustificationValues.Start });
            properties.Append(BuildSectionProperties(page, nextPage, footerRelId, sectionStartNumber));
            body.Append(new Paragraph(properties));
        }

        private static void AppendFinalSectionProperties(Body body, PageModel page, string footerRelId, int? sectionStartNumber)
        {
            body.Append(BuildSectionProperties(page, false, footerRelId, sectionStartNumber));
        }

        private static SectionProperties BuildSectionProperties(PageModel page, bool nextPage, string footerRelId, int? sectionStartNumber)
        {
            double width = page == null || page.Width <= 0 ? 612 : page.Width;
            double height = page == null || page.Height <= 0 ? 792 : page.Height;
            int verticalMargin = (int)Math.Round(54.0 * TwipsPerPoint);
            uint sideMargin = (uint)Math.Max(1, Math.Round(Math.Max(42.0, width * 0.07) * TwipsPerPoint));

            var props = new SectionProperties();
            if (!string.IsNullOrWhiteSpace(footerRelId))
                props.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = footerRelId });
            if (nextPage)
                props.Append(new SectionType { Val = SectionMarkValues.NextPage });
            props.Append(new PageSize
            {
                Width = (UInt32Value)(uint)Math.Max(1, Math.Round(width * TwipsPerPoint)),
                Height = (UInt32Value)(uint)Math.Max(1, Math.Round(height * TwipsPerPoint))
            });
            props.Append(new PageMargin
            {
                Top = verticalMargin,
                Bottom = verticalMargin,
                Left = sideMargin,
                Right = sideMargin,
                Header = 0U,
                Footer = string.IsNullOrWhiteSpace(footerRelId) ? 0U : (uint)Math.Round(24.0 * TwipsPerPoint),
                Gutter = 0
            });
            if (sectionStartNumber.HasValue && sectionStartNumber.Value > 0)
                props.Append(new PageNumberType { Start = sectionStartNumber.Value });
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
