using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System;
using System.IO;
using System.Linq;

namespace PdfToWordConverter.Services
{
    public class DocxValidationService
    {
        public void Validate(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                throw new IOException("DOCX validation failed because no file was created.");

            var info = new FileInfo(path);
            if (info.Length == 0)
                throw new IOException("DOCX validation failed because the file is empty.");

            using (var document = WordprocessingDocument.Open(path, false))
            {
                if (document.MainDocumentPart == null || document.MainDocumentPart.Document == null)
                    throw new IOException("DOCX validation failed because the document body is missing.");

                var validator = new OpenXmlValidator();
                var errors = validator.Validate(document).Take(5).ToList();
                if (errors.Count > 0)
                    throw new IOException("DOCX validation failed: " + string.Join("; ", errors.Select(e => e.Description)));

                string text = document.MainDocumentPart.Document.Body == null
                    ? ""
                    : document.MainDocumentPart.Document.Body.InnerText;
                if (string.IsNullOrWhiteSpace(text))
                    throw new IOException("DOCX validation failed because the document has no readable text.");
            }
        }
    }
}
