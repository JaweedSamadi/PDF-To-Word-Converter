using System.Collections.Generic;
using System.Linq;

namespace PdfToWordConverter.Models
{
    public class NativePdfLayoutResult
    {
        public string SourceFilePath { get; set; } = "";
        public IList<PageModel> Pages { get; set; } = new List<PageModel>();
        public bool HasText { get { return Pages != null && Pages.Any(p => p.Blocks != null && p.Blocks.Any(b => !string.IsNullOrWhiteSpace(b.Text))); } }
        public string RawPlainText { get; set; } = "";
        public string PlainText { get; set; } = "";
        public int RtlTokensInspected { get; set; }
        public int RtlTokensRepaired { get; set; }
        public int RtlTokensStillSuspicious { get; set; }
        public bool RtlQualityPassed { get; set; } = true;
        public bool UsedSimplifiedFallback { get; set; }
        public IList<string> Warnings { get; set; } = new List<string>();
    }

    public class PageModel
    {
        public int PageNumber { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public IList<TextBlockModel> Blocks { get; set; } = new List<TextBlockModel>();
        public IList<TableCandidateModel> Tables { get; set; } = new List<TableCandidateModel>();
        public IList<ImageCandidateModel> Images { get; set; } = new List<ImageCandidateModel>();
    }

    public class TextBlockModel
    {
        public int BlockNumber { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public bool IsRightToLeft { get; set; }
        public RtlLanguage RtlLanguage { get; set; } = RtlLanguage.Auto;
        public IList<TextLineModel> Lines { get; set; } = new List<TextLineModel>();
        public string Text { get { return Lines == null ? "" : string.Join("\n", Lines.Select(l => l.Text ?? "")); } }
    }

    public class TextLineModel
    {
        public int LineNumber { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public bool IsRightToLeft { get; set; }
        public IList<TextRunModel> Runs { get; set; } = new List<TextRunModel>();
        public string Text { get { return Runs == null ? "" : string.Join(" ", Runs.Select(r => r.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t))); } }
    }

    public class TextRunModel
    {
        public string RawText { get; set; } = "";
        public string Text { get; set; } = "";
        public bool WasRepaired { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string FontName { get; set; } = "";
        public double FontSize { get; set; }
        public bool IsRightToLeft { get; set; }
        public IList<TextGlyphModel> Glyphs { get; set; } = new List<TextGlyphModel>();
    }

    public class TextGlyphModel
    {
        public string Text { get; set; } = "";
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
    }

    public class TableCandidateModel
    {
        public int TableNumber { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string Reason { get; set; } = "";
    }

    public class ImageCandidateModel
    {
        public int ImageNumber { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string Description { get; set; } = "";
    }
}
