using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using PdfToWordConverter.Core.Exceptions;

namespace PdfToWordConverter.Services
{
    /// <summary>
    /// PDF toolkit operations using PDFsharp for split/merge.
    /// Save Copy uses byte-for-byte copy; Split/Merge use PDFsharp.
    /// </summary>
    public class PdfToolkitService
    {
        public Task SaveCopyAsync(string inputPath, string outputPath, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                string tempPath = null;
                try
                {
                    if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                        throw new FileNotFoundException("The source PDF was not found.", inputPath);

                    if (!inputPath.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("The selected file is not a PDF.");

                    EnsureDir(outputPath);
                    ct.ThrowIfCancellationRequested();

                    string sourceFull = Path.GetFullPath(inputPath);
                    string targetFull = Path.GetFullPath(outputPath);

                    if (string.Equals(sourceFull, targetFull, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("Choose a different output file. The original PDF cannot be overwritten from Reader Save As.");

                    tempPath = CreateTempSibling(targetFull, ".pdf");
                    if (File.Exists(tempPath))
                        File.Delete(tempPath);

                    const int bufferSize = 1024 * 1024;
                    byte[] buffer = new byte[bufferSize];
                    long copied = 0;
                    var info = new FileInfo(sourceFull);

                    using (var input = new FileStream(sourceFull, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var output = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        int read;
                        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            ct.ThrowIfCancellationRequested();
                            output.Write(buffer, 0, read);
                            copied += read;

                            if (info.Length > 0)
                                progress?.Report((int)Math.Min(99, copied * 100 / info.Length));
                        }

                        output.Flush(true);
                    }

                    CommitFile(tempPath, targetFull);
                    tempPath = null;
                    progress?.Report(100);
                }
                catch (OperationCanceledException) { throw; }
                catch (PdfProcessingException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException("Failed to save PDF copy: " + ex.Message, inputPath, -1, ex);
                }
                finally
                {
                    TryDeleteFile(tempPath);
                }
            }, ct);
        }

        public Task SplitByRangeAsync(string inputPath, string outputPath, IEnumerable<int> pages, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                string tempPath = null;
                try
                {
                    if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                        throw new FileNotFoundException("The source PDF was not found.", inputPath);

                    var pageList = pages == null
                        ? new List<int>()
                        : pages.Distinct().OrderBy(p => p).ToList();

                    if (pageList.Count == 0)
                        throw new ArgumentException("No pages selected.");

                    EnsureDir(outputPath);
                    tempPath = CreateTempSibling(outputPath, ".pdf");

                    using (var source = PdfReader.Open(inputPath, PdfDocumentOpenMode.Import))
                    using (var output = new PdfDocument())
                    {
                        foreach (var pageNumber in pageList)
                        {
                            ct.ThrowIfCancellationRequested();

                            if (pageNumber < 1 || pageNumber > source.PageCount)
                                throw new ArgumentOutOfRangeException(nameof(pages), "Page " + pageNumber + " is outside the document range.");

                            output.AddPage(source.Pages[pageNumber - 1]);
                        }

                        output.Save(tempPath);
                    }
                    CommitFile(tempPath, outputPath);
                    tempPath = null;
                }
                catch (OperationCanceledException) { throw; }
                catch (PdfProcessingException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException("Failed to split PDF: " + ex.Message, inputPath, -1, ex);
                }
                finally
                {
                    TryDeleteFile(tempPath);
                }
            }, ct);
        }

        public Task SplitEveryNPagesAsync(string inputPath, string outputFolder, int pagesPerFile, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                        throw new FileNotFoundException("The source PDF was not found.", inputPath);

                    if (pagesPerFile < 1)
                        throw new ArgumentException("Pages per file must be at least 1.", nameof(pagesPerFile));

                    Directory.CreateDirectory(outputFolder);

                    using (var source = PdfReader.Open(inputPath, PdfDocumentOpenMode.Import))
                    {
                        int total = source.PageCount;
                        int part = 1;

                        for (int start = 1; start <= total; start += pagesPerFile)
                        {
                            ct.ThrowIfCancellationRequested();

                            int end = Math.Min(total, start + pagesPerFile - 1);
                            string name = Path.GetFileNameWithoutExtension(inputPath) + "_part_" + part.ToString("00") + ".pdf";
                            string partOutputPath = Path.Combine(outputFolder, name);
                            string tempPartPath = CreateTempSibling(partOutputPath, ".pdf");

                            try
                            {
                                using (var output = new PdfDocument())
                                {
                                    for (int page = start; page <= end; page++)
                                        output.AddPage(source.Pages[page - 1]);

                                    output.Save(tempPartPath);
                                }
                                CommitFile(tempPartPath, partOutputPath);
                                tempPartPath = null;
                            }
                            finally
                            {
                                TryDeleteFile(tempPartPath);
                            }

                            part++;
                            progress?.Report(end * 100 / Math.Max(1, total));
                        }
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (PdfProcessingException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException("Failed to split PDF: " + ex.Message, inputPath, -1, ex);
                }
            }, ct);
        }

        public Task MergeAsync(IEnumerable<string> inputFiles, string outputPath, IProgress<int> progress, CancellationToken ct)
        {
            return Task.Run(() =>
            {
                string tempPath = null;
                try
                {
                    var requested = inputFiles == null ? new List<string>() : inputFiles.Where(x => !string.IsNullOrWhiteSpace(x)).ToList();
                    var missing = requested.Where(x => !File.Exists(x)).ToList();
                    if (missing.Count > 0)
                        throw new FileNotFoundException("One or more selected PDF files are missing: " + string.Join(", ", missing));

                    var files = requested.ToList();

                    if (files.Count < 2)
                        throw new ArgumentException("Select at least two PDF files to merge.");

                    EnsureDir(outputPath);
                    tempPath = CreateTempSibling(outputPath, ".pdf");

                    using (var output = new PdfDocument())
                    {
                        int done = 0;

                        foreach (var file in files)
                        {
                            ct.ThrowIfCancellationRequested();

                            using (var source = PdfReader.Open(file, PdfDocumentOpenMode.Import))
                            {
                                for (int i = 0; i < source.PageCount; i++)
                                    output.AddPage(source.Pages[i]);
                            }

                            done++;
                            progress?.Report(done * 100 / files.Count);
                        }

                        output.Save(tempPath);
                    }
                    CommitFile(tempPath, outputPath);
                    tempPath = null;
                }
                catch (OperationCanceledException) { throw; }
                catch (PdfProcessingException) { throw; }
                catch (Exception ex)
                {
                    throw new PdfProcessingException("Failed to merge PDFs: " + ex.Message, null, -1, ex);
                }
                finally
                {
                    TryDeleteFile(tempPath);
                }
            }, ct);
        }

        public static IList<int> ParsePageSelection(string input, int maxPage)
        {
            var result = new List<int>();

            if (string.IsNullOrWhiteSpace(input))
                throw new ArgumentException("Enter pages or a page range.");

            string normalizedInput = NormalizePageSelectionInput(input);

            foreach (var raw in normalizedInput.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var token = raw.Trim();
                if (string.Equals(token, "all", StringComparison.OrdinalIgnoreCase))
                {
                    for (int i = 1; i <= maxPage; i++)
                        AddPage(result, i, maxPage);
                    continue;
                }

                if (token.Contains("-"))
                {
                    var parts = token.Split('-');

                    if (parts.Length != 2)
                        throw new ArgumentException("Invalid page range: " + token);

                    int a;
                    int b;
                    if (!int.TryParse(parts[0].Trim(), out a) || !int.TryParse(parts[1].Trim(), out b))
                        throw new ArgumentException("Invalid page range: " + token);

                    if (a > b)
                    {
                        int temp = a;
                        a = b;
                        b = temp;
                    }

                    for (int i = a; i <= b; i++)
                        AddPage(result, i, maxPage);
                }
                else
                {
                    int page;
                    if (!int.TryParse(token, out page))
                        throw new ArgumentException("Invalid page number: " + token);
                    AddPage(result, page, maxPage);
                }
            }

            return result.Distinct().OrderBy(p => p).ToList();
        }

        public static string NormalizePageSelectionInput(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return "";

            var chars = new List<char>();
            foreach (char c in input.Trim())
            {
                if (c >= '\u06F0' && c <= '\u06F9')
                    chars.Add((char)('0' + (c - '\u06F0')));
                else if (c >= '\u0660' && c <= '\u0669')
                    chars.Add((char)('0' + (c - '\u0660')));
                else if (c == '\u2010' || c == '\u2011' || c == '\u2012' || c == '\u2013' || c == '\u2014' || c == '\u2212')
                    chars.Add('-');
                else if (c == '\u060C' || c == '\u066B')
                    chars.Add(',');
                else
                    chars.Add(c);
            }

            return new string(chars.ToArray());
        }

        private static void AddPage(IList<int> pages, int page, int maxPage)
        {
            if (page < 1 || page > maxPage)
                throw new ArgumentOutOfRangeException(nameof(page), "Page " + page + " is invalid. Max page is " + maxPage + ".");

            pages.Add(page);
        }

        private static void EnsureDir(string path)
        {
            var dir = Path.GetDirectoryName(path);

            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);
        }

        private static string CreateTempSibling(string targetPath, string extension)
        {
            string dir = Path.GetDirectoryName(Path.GetFullPath(targetPath));
            string name = Path.GetFileNameWithoutExtension(targetPath);
            return Path.Combine(dir, name + "." + Guid.NewGuid().ToString("N") + ".tmp" + extension);
        }

        private static void CommitFile(string tempPath, string targetPath)
        {
            if (string.IsNullOrWhiteSpace(tempPath) || !File.Exists(tempPath))
                throw new IOException("Temporary PDF output was not created.");

            if (File.Exists(targetPath))
            {
                try
                {
                    File.Replace(tempPath, targetPath, null);
                    return;
                }
                catch
                {
                    File.Delete(targetPath);
                }
            }

            File.Move(tempPath, targetPath);
        }

        private static void TryDeleteFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;
            try
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Could not delete temporary PDF file: " + ex.Message);
            }
        }
    }
}
