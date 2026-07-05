using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Models;
using System;
using System.Linq;

namespace PdfToWordConverter.Services
{
    public class RtlDocxWriter
    {
        public Paragraph CreateParagraph(TextBlockModel block, PageModel page, ResolvedConversionPlan plan)
        {
            bool rtl = block != null && block.IsRightToLeft;
            var paragraph = new Paragraph();
            paragraph.ParagraphProperties = BuildParagraphProperties(block, page, rtl);

            if (block == null || block.Lines == null || block.Lines.Count == 0)
            {
                paragraph.Append(BuildRun("", rtl, 11));
                return paragraph;
            }

            for (int i = 0; i < block.Lines.Count; i++)
            {
                var line = block.Lines[i];
                double fontSize = EstimateFontSize(line);
                paragraph.Append(BuildRun(line.Text ?? "", rtl || line.IsRightToLeft, fontSize));
                if (i < block.Lines.Count - 1)
                    paragraph.Append(new Run(new Break()));
            }

            return paragraph;
        }

        private static ParagraphProperties BuildParagraphProperties(TextBlockModel block, PageModel page, bool rtl)
        {
            var props = new ParagraphProperties();
            if (rtl)
                props.Append(new BiDi());
            props.Append(new SpacingBetweenLines { Before = "0", After = "80", LineRule = LineSpacingRuleValues.Auto });

            if (block != null && page != null && page.Width > 0)
            {
                int left = ToTwips(Math.Max(0, block.X));
                int right = ToTwips(Math.Max(0, page.Width - (block.X + block.Width)));
                props.Append(new Indentation
                {
                    Left = rtl ? "0" : Math.Min(left, 1440).ToString(),
                    Right = rtl ? Math.Min(right, 1440).ToString() : "0"
                });
            }

            props.Append(new Justification { Val = rtl ? JustificationValues.Right : JustificationValues.Left });
            if (rtl)
                props.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            return props;
        }

        private static Run BuildRun(string text, bool rtl, double fontSize)
        {
            var run = new Run();
            var props = new RunProperties();
            props.Append(new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", ComplexScript = "Arial" });
            string halfPoints = Math.Max(16, Math.Min(72, (int)Math.Round(fontSize * 2.0))).ToString();
            props.Append(new FontSize { Val = halfPoints });
            props.Append(new FontSizeComplexScript { Val = halfPoints });
            if (rtl)
                props.Append(new RightToLeftText());
            run.RunProperties = props;
            run.Append(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            return run;
        }

        private static double EstimateFontSize(TextLineModel line)
        {
            if (line == null || line.Runs == null || line.Runs.Count == 0) return 11;
            var values = line.Runs.Select(r => r.FontSize).Where(v => v > 0).OrderBy(v => v).ToList();
            if (values.Count == 0) return 11;
            return values[values.Count / 2];
        }

        private static int ToTwips(double points)
        {
            return (int)Math.Round(points * 20.0);
        }
    }
}
