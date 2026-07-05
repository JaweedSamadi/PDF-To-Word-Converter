using System.Collections.Generic;

namespace PdfToWordConverter.Models
{
    public class PaddleOcrLayoutResult
    {
        public string Text { get; set; } = "";
        public string LayoutJsonPath { get; set; } = "";
        public string TempDirectory { get; set; } = "";
        public string RequestedLanguage { get; set; } = "";
        public string ActualLanguage { get; set; } = "";
        public IList<PaddleLayoutPage> Pages { get; set; } = new List<PaddleLayoutPage>();
        public bool HasLayoutBlocks
        {
            get
            {
                foreach (var page in Pages)
                    if (page.Blocks != null && page.Blocks.Count > 0) return true;
                return false;
            }
        }
    }

    public class PaddleLayoutPage
    {
        public int PageNumber { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string ImagePath { get; set; } = "";
        public IList<PaddleLayoutBlock> Blocks { get; set; } = new List<PaddleLayoutBlock>();
    }

    public class PaddleLayoutBlock
    {
        public string Type { get; set; } = "text";
        public string Text { get; set; } = "";
        public double Confidence { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string FontName { get; set; } = "";
        public double FontSize { get; set; }
        public string ColorHex { get; set; } = "";
        public string FillHex { get; set; } = "";
        public string ImagePath { get; set; } = "";
        public double PageCoverage { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
    }
}
