using System;

namespace PdfToWordConverter.Core.Exceptions
{
    [Serializable]
    public class OcrException : Exception
    {
        public int    PageNumber  { get; }
        public string OcrLanguage { get; }

        public OcrException(string message) : base(message) { }
        public OcrException(string message, Exception inner) : base(message, inner) { }
        public OcrException(string message, int pageNumber, string lang, Exception inner = null)
            : base(message, inner) { PageNumber = pageNumber; OcrLanguage = lang; }
    }

    [Serializable]
    public class PdfProcessingException : Exception
    {
        public string FilePath   { get; }
        public int    PageNumber { get; }

        public PdfProcessingException(string message) : base(message) { }
        public PdfProcessingException(string message, Exception inner) : base(message, inner) { }
        public PdfProcessingException(string message, string filePath,
            int pageNumber = -1, Exception inner = null)
            : base(message, inner) { FilePath = filePath; PageNumber = pageNumber; }
    }
}
