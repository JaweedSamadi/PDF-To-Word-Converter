using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Models;
using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace PdfToWordConverter.Services
{
    public class DocxLayoutWriter
    {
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
                    for (int i = 0; i < pages.Count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        AppendPage(body, pages[i], plan);
                        if (preservePageBreaks && i < pages.Count - 1)
                            body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
                        progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                    }

                    AppendSectionProperties(body, pages.FirstOrDefault(), plan);
                    main.Document.Save();
                }

                _validator.Validate(savePath);
            }, ct);
        }

        private void AppendPage(Body body, PageModel page, ResolvedConversionPlan plan)
        {
            if (page == null || page.Blocks == null || page.Blocks.Count == 0)
            {
                body.Append(new Paragraph(new Run(new Text(""))));
                return;
            }

            foreach (var block in page.Blocks.OrderByDescending(b => b.Y + b.Height).ThenBy(b => b.X))
            {
                if (block == null || string.IsNullOrWhiteSpace(block.Text)) continue;
                body.Append(_rtlWriter.CreateParagraph(block, page, plan));
            }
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

        private static void AppendSectionProperties(Body body, PageModel firstPage, ResolvedConversionPlan plan)
        {
            double width = firstPage == null || firstPage.Width <= 0 ? 612 : firstPage.Width;
            double height = firstPage == null || firstPage.Height <= 0 ? 792 : firstPage.Height;
            bool rtl = plan != null && plan.IsRightToLeft;

            var props = new SectionProperties();
            props.Append(new PageSize
            {
                Width = (UInt32Value)(uint)Math.Max(1, Math.Round(width * 20.0)),
                Height = (UInt32Value)(uint)Math.Max(1, Math.Round(height * 20.0))
            });
            props.Append(new PageMargin
            {
                Top = 720,
                Bottom = 720,
                Left = rtl ? (UInt32Value)720U : (UInt32Value)900U,
                Right = rtl ? (UInt32Value)900U : (UInt32Value)720U,
                Header = 360,
                Footer = 360,
                Gutter = 0
            });
            body.Append(props);
        }
    }
}
