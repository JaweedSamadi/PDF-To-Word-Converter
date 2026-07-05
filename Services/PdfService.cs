using PdfiumViewer;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    /// <summary>
    /// Handles PDF validation, selectable text detection, direct text extraction, and page rendering.
    /// Uses PdfiumViewer exclusively for PDF loading, text extraction, preview, and rendering.
    /// PDFs with Dari/Pashto/Arabic filenames or special characters are copied to a unique temp path
    /// per call so concurrent renders never share or contend on the same file handle.
    /// </summary>
    public class PdfService
    {
        // ──────────────────────────────────────────────
        // Validation
        // ──────────────────────────────────────────────

        public bool ValidatePdf(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return false;
            if (!path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) return false;
            try
            {
                using (var fs = File.OpenRead(path))
                {
                    if (fs.Length < 5) return false;
                    var h = new byte[5];
                    fs.Read(h, 0, 5);
                    // %PDF-
                    return h[0] == 0x25 && h[1] == 0x50 && h[2] == 0x44 && h[3] == 0x46 && h[4] == 0x2D;
                }
            }
            catch { return false; }
        }

        // ──────────────────────────────────────────────
        // Selectable text detection
        // ──────────────────────────────────────────────

        public bool HasSelectableText(string path, int pagesToSample = 3)
        {
            string tempPath = null;
            try
            {
                string safePath = PrepareSafePdfPath(path, out tempPath);
                using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                {
                    int pages = Math.Min(document.PageCount, pagesToSample);
                    int chars = 0;
                    for (int i = 0; i < pages; i++)
                    {
                        string text = document.GetPdfText(i) ?? string.Empty;
                        chars += text.Replace(" ", "").Replace("\n", "").Replace("\r", "").Length;
                    }
                    return chars > 50;
                }
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Text detection failed: " + ex.Message);
                return false;
            }
            finally
            {
                TryDeleteTemp(tempPath);
            }
        }

        // ──────────────────────────────────────────────
        // Direct text extraction
        // ──────────────────────────────────────────────

        public async Task<string> ExtractTextDirectlyAsync(
            string path,
            IProgress<int> progress = null,
            CancellationToken ct = default(CancellationToken))
        {
            return await Task.Run(() =>
            {
                string tempPath = null;
                var sb = new StringBuilder();
                try
                {
                    string safePath = PrepareSafePdfPath(path, out tempPath);
                    using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                    {
                        int total = document.PageCount;
                        for (int i = 0; i < total; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            string pageText = RtlTextService.NormalizeExtractedText(document.GetPdfText(i) ?? "", RtlLanguage.Auto, DigitMode.PreserveOriginal);
                            if (!string.IsNullOrWhiteSpace(pageText))
                            {
                                sb.AppendLine("--- Page " + (i + 1) + " ---");
                                sb.AppendLine(pageText.Trim());
                                sb.AppendLine();
                            }
                            progress?.Report((i + 1) * 100 / Math.Max(1, total));
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException(
                        "Failed to extract text: " + ex.Message, path, -1, ex);
                }
                finally
                {
                    TryDeleteTemp(tempPath);
                }
                return sb.ToString();
            }, ct);
        }

        // ──────────────────────────────────────────────
        // Page count
        // ──────────────────────────────────────────────

        public int GetPageCount(string path)
        {
            string tempPath = null;
            try
            {
                string safePath = PrepareSafePdfPath(path, out tempPath);
                using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                    return document.PageCount;
            }
            catch { return 0; }
            finally { TryDeleteTemp(tempPath); }
        }

        public async Task<int> GetPageCountAsync(
            string path,
            CancellationToken ct = default(CancellationToken))
        {
            try
            {
                return await Task.Run(() =>
                {
                    string tempPath = null;
                    try
                    {
                        ct.ThrowIfCancellationRequested();
                        string safePath = PrepareSafePdfPath(path, out tempPath);
                        using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                            return document.PageCount;
                    }
                    finally { TryDeleteTemp(tempPath); }
                }, ct);
            }
            catch (Exception ex)
            {
                throw new PdfProcessingException(
                    "Failed to read PDF page count. Error: " + ex.Message, path, -1, ex);
            }
        }

        // ──────────────────────────────────────────────
        // Single page render  (pageNumber is 1-based)
        // ──────────────────────────────────────────────

        public async Task<Bitmap> RenderPageToImageAsync(
            string path,
            int pageNumber,
            int dpi = 120,
            CancellationToken ct = default(CancellationToken))
        {
            if (dpi > 400) dpi = 400;
            if (dpi < 72)  dpi = 72;

            return await Task.Run(() =>
            {
                string tempPath = null;
                try
                {
                    ct.ThrowIfCancellationRequested();
                    string safePath = PrepareSafePdfPath(path, out tempPath);

                    using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                    {
                        if (pageNumber < 1) pageNumber = 1;
                        if (pageNumber > document.PageCount) pageNumber = document.PageCount;

                        int pageIndex = pageNumber - 1; // PdfiumViewer is zero-based

                        var pageSize = document.PageSizes[pageIndex];
                        int widthPx  = Math.Max(1, (int)Math.Round(pageSize.Width  / 72.0 * dpi));
                        int heightPx = Math.Max(1, (int)Math.Round(pageSize.Height / 72.0 * dpi));

                        if (widthPx  > 4000) widthPx  = 4000;
                        if (heightPx > 5200) heightPx = 5200;

                        // Render returns a Bitmap whose pixel data is backed by the open document.
                        // Clone() with an explicit PixelFormat forces a full independent copy of
                        // the pixel data so the returned Bitmap stays valid after document.Dispose().
                        using (var rendered = document.Render(pageIndex, widthPx, heightPx, dpi, dpi, false))
                        {
                            var bmp = (Bitmap)rendered;
                            return bmp.Clone(
                                new Rectangle(0, 0, bmp.Width, bmp.Height),
                                PixelFormat.Format32bppArgb);
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException(
                        "Failed to preview PDF page. Error: " + ex.Message, path, pageNumber, ex);
                }
                finally
                {
                    TryDeleteTemp(tempPath);
                }
            }, ct);
        }

        // ──────────────────────────────────────────────
        // All-pages render  (used by Hybrid Word export)
        // ──────────────────────────────────────────────

        public async Task<IList<Bitmap>> RenderPagesToImagesAsync(
            string path,
            int dpi = 150,
            IProgress<int> progress = null,
            CancellationToken ct = default(CancellationToken))
        {
            if (dpi > 400) dpi = 400;
            if (dpi < 72)  dpi = 72;

            return await Task.Run(() =>
            {
                string tempPath = null;
                var images = new List<Bitmap>();
                try
                {
                    string safePath = PrepareSafePdfPath(path, out tempPath);
                    using (var document = PdfiumViewer.PdfDocument.Load(safePath))
                    {
                        int total = document.PageCount;
                        for (int i = 0; i < total; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            try
                            {
                                var pageSize = document.PageSizes[i];
                                int widthPx  = Math.Max(1, (int)Math.Round(pageSize.Width  / 72.0 * dpi));
                                int heightPx = Math.Max(1, (int)Math.Round(pageSize.Height / 72.0 * dpi));

                                if (widthPx  > 4000) widthPx  = 4000;
                                if (heightPx > 5200) heightPx = 5200;

                                // Same Clone() deep-copy technique as single-page render above.
                                using (var rendered = document.Render(i, widthPx, heightPx, dpi, dpi, false))
                                {
                                    var bmp = (Bitmap)rendered;
                                    images.Add(bmp.Clone(
                                        new Rectangle(0, 0, bmp.Width, bmp.Height),
                                        PixelFormat.Format32bppArgb));
                                }
                            }
                            catch (OperationCanceledException) { throw; }
                            catch (Exception ex)
                            {
                                foreach (var image in images) image.Dispose();
                                images.Clear();
                                throw new PdfProcessingException(
                                    "Failed to render PDF page " + (i + 1) + ". Error: " + ex.Message,
                                    path,
                                    i + 1,
                                    ex);
                            }
                            progress?.Report((i + 1) * 100 / Math.Max(1, total));
                        }
                    }
                }
                catch (OperationCanceledException)
                {
                    foreach (var b in images) b.Dispose();
                    throw;
                }
                catch (Exception ex)
                {
                    throw new PdfProcessingException(
                        "Failed to render PDF pages. Error: " + ex.Message, path, -1, ex);
                }
                finally
                {
                    TryDeleteTemp(tempPath);
                }
                return (IList<Bitmap>)images;
            }, ct);
        }

        // ──────────────────────────────────────────────
        // Safe-path helper
        //
        // If the path contains non-ASCII chars, parentheses, or a hash, copies the
        // PDF to a uniquely-named temp file (Guid) so PdfiumViewer can open it.
        // Each call gets its own file — no sharing between concurrent renders.
        // The caller is responsible for deleting tempPath (via TryDeleteTemp) in
        // a finally block once the PdfDocument has been disposed.
        // ──────────────────────────────────────────────

        private static string PrepareSafePdfPath(string path, out string tempPathCreated)
        {
            tempPathCreated = null;

            if (string.IsNullOrWhiteSpace(path))
                throw new FileNotFoundException("PDF path is empty.", path);

            if (!File.Exists(path))
                throw new FileNotFoundException("PDF file was not found.", path);

            bool unsafeName =
                path.Any(c => c > 127) ||
                path.IndexOf('(') >= 0 ||
                path.IndexOf(')') >= 0 ||
                path.IndexOf('#') >= 0;

            if (!unsafeName) return path;

            string tempDir = Path.Combine(Path.GetTempPath(), "PdfToWord_SafeInput");
            Directory.CreateDirectory(tempDir);

            // Guid ensures no two concurrent calls share the same temp file.
            string safePath = Path.Combine(
                tempDir,
                "input_" + Guid.NewGuid().ToString("N") + ".pdf");

            File.Copy(path, safePath, overwrite: false);
            tempPathCreated = safePath; // caller must delete this after PdfDocument.Dispose()
            return safePath;
        }

        private static void TryDeleteTemp(string tempPath)
        {
            if (string.IsNullOrEmpty(tempPath)) return;
            try { File.Delete(tempPath); } catch { /* best-effort */ }
        }
    }
}
