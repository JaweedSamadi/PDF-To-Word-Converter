using System;
using System.IO;

namespace PdfToWordConverter.Helpers
{
    public static class LocalPdfReaderNavigation
    {
        public static string BuildLocalPdfUri(string path, int pageNumber = 0)
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new ArgumentException("PDF path is required.", nameof(path));

            string fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath))
                throw new FileNotFoundException("The selected PDF file was not found.", fullPath);
            if (!string.Equals(Path.GetExtension(fullPath), ".pdf", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Reader can only open local PDF files.", nameof(path));

            string uri = new Uri(fullPath).AbsoluteUri;
            return pageNumber > 0 ? uri + "#page=" + pageNumber.ToString() : uri;
        }
    }
}
