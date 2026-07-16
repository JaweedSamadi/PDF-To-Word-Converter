using System.Collections.Generic;
using System.Linq;

namespace PdfToWordConverter.Models
{
    public class NativePdfLayoutResult
    {
        public string SourceFilePath { get; set; } = "";
        public IList<PageModel> Pages { get; set; } = new List<PageModel>();
        public bool HasText
        {
            get
            {
                return Pages != null && Pages.Any(p =>
                    p.Blocks != null && p.Blocks.Any(b => !string.IsNullOrWhiteSpace(b.Text)) ||
                    p.NativeTables != null && p.NativeTables.Any(t => !string.IsNullOrWhiteSpace(t.Text)));
            }
        }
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
        public IList<NativeTableModel> NativeTables { get; set; } = new List<NativeTableModel>();
        public IList<NativeImageModel> Images { get; set; } = new List<NativeImageModel>();
        public IList<VectorPathModel> VectorPaths { get; set; } = new List<VectorPathModel>();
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

    public class NativeTableModel
    {
        public int TableNumber { get; set; }
        public int SourceOrder { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public double Confidence { get; set; }
        public IList<NativeTableRowModel> Rows { get; set; } = new List<NativeTableRowModel>();
        public string Text
        {
            get
            {
                return Rows == null
                    ? ""
                    : string.Join("\n", Rows.Select(r => r.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t)));
            }
        }
    }

    public class NativeTableRowModel
    {
        public int RowNumber { get; set; }
        public int SourceOrder { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public double Confidence { get; set; }
        public IList<NativeTableCellModel> Cells { get; set; } = new List<NativeTableCellModel>();
        public string Text
        {
            get
            {
                return Cells == null
                    ? ""
                    : string.Join("\t", Cells.Select(c => c.Text ?? ""));
            }
        }
    }

    public class NativeTableCellModel
    {
        public int RowNumber { get; set; }
        public int ColumnNumber { get; set; }
        public int SourceOrder { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public double Confidence { get; set; }
        public string FillColor { get; set; } = "";
        public IList<TextLineModel> Lines { get; set; } = new List<TextLineModel>();
        public IList<TextRunModel> Runs { get; set; } = new List<TextRunModel>();
        public string Text
        {
            get
            {
                if (Lines != null && Lines.Count > 0)
                    return string.Join("\n", Lines.Select(l => l.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t)));
                return Runs == null
                    ? ""
                    : string.Join(" ", Runs.Select(r => r.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t)));
            }
        }
    }

    public class NativeImageModel
    {
        public int ImageNumber { get; set; }
        public int SourceOrder { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public int PixelWidth { get; set; }
        public int PixelHeight { get; set; }
        public byte[] PngBytes { get; set; } = new byte[0];
        public byte[] RawBytes { get; set; } = new byte[0];
        public string ColorSpace { get; set; } = "";
        public string Description { get; set; } = "";
    }

    public class VectorPathModel
    {
        public int PathNumber { get; set; }
        public int SourceOrder { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public bool IsFilled { get; set; }
        public bool IsStroked { get; set; }
        public string FillColor { get; set; } = "";
        public string StrokeColor { get; set; } = "";
        public double LineWidth { get; set; }
        public IList<VectorSubPathModel> SubPaths { get; set; } = new List<VectorSubPathModel>();
    }

    public class VectorSubPathModel
    {
        public int SubPathNumber { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public bool IsClosed { get; set; }
        public bool IsDrawnAsRectangle { get; set; }
        public IList<string> Commands { get; set; } = new List<string>();
        public IList<VectorPointModel> Points { get; set; } = new List<VectorPointModel>();
    }

    public class VectorPointModel
    {
        public double X { get; set; }
        public double Y { get; set; }
    }
}
