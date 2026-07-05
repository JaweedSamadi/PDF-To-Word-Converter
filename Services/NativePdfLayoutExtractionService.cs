using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

namespace PdfToWordConverter.Services
{
    public class NativePdfLayoutExtractionService
    {
        private readonly NativeRtlTextRepairService _rtlRepair;
        private readonly NativeTextQualityValidator _quality;

        public NativePdfLayoutExtractionService()
            : this(new NativeRtlTextRepairService(), new NativeTextQualityValidator())
        {
        }

        public NativePdfLayoutExtractionService(NativeRtlTextRepairService rtlRepair, NativeTextQualityValidator quality)
        {
            _rtlRepair = rtlRepair ?? new NativeRtlTextRepairService();
            _quality = quality ?? new NativeTextQualityValidator();
        }

        public virtual Task<NativePdfLayoutResult> ExtractAsync(
            string pdfPath,
            ResolvedConversionPlan plan,
            IProgress<int> progress,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(pdfPath) || !System.IO.File.Exists(pdfPath))
                        throw new System.IO.FileNotFoundException("The source PDF was not found.", pdfPath);

                    var result = new NativePdfLayoutResult { SourceFilePath = pdfPath };
                    var rawPlain = new StringBuilder();
                    var plain = new StringBuilder();

                    using (var document = PdfDocument.Open(pdfPath))
                    {
                        var pages = document.GetPages().ToList();
                        for (int i = 0; i < pages.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var pageModel = BuildPage(pages[i], plan, result);
                            result.Pages.Add(pageModel);
                            AppendPlainText(rawPlain, pageModel, true);
                            AppendPlainText(plain, pageModel, false);
                            progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                        }
                    }

                    result.RawPlainText = rawPlain.ToString();
                    result.PlainText = plain.ToString();
                    if (!result.HasText)
                        throw new InvalidOperationException("PdfPig did not find readable native text in this PDF.");

                    ApplyQualitySummary(result);
                    return result;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (ex is PdfProcessingException) throw;
                    throw new PdfProcessingException("Failed to extract native PDF layout: " + ex.Message, pdfPath, -1, ex);
                }
            }, ct);
        }

        public virtual Task<NativePdfLayoutResult> ExtractSimpleTextAsync(
            string pdfPath,
            ResolvedConversionPlan plan,
            IProgress<int> progress,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(pdfPath) || !System.IO.File.Exists(pdfPath))
                        throw new System.IO.FileNotFoundException("The source PDF was not found.", pdfPath);

                    var result = new NativePdfLayoutResult
                    {
                        SourceFilePath = pdfPath,
                        UsedSimplifiedFallback = true
                    };
                    result.Warnings.Add("Layout simplified because native RTL layout extraction was unsafe.");

                    var rawPlain = new StringBuilder();
                    var plain = new StringBuilder();
                    using (var document = PdfDocument.Open(pdfPath))
                    {
                        var pages = document.GetPages().ToList();
                        for (int i = 0; i < pages.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var pageModel = BuildSimpleTextPage(pages[i], plan, result);
                            result.Pages.Add(pageModel);
                            AppendPlainText(rawPlain, pageModel, true);
                            AppendPlainText(plain, pageModel, false);
                            progress?.Report((i + 1) * 100 / Math.Max(1, pages.Count));
                        }
                    }

                    result.RawPlainText = rawPlain.ToString();
                    result.PlainText = plain.ToString();
                    if (!result.HasText)
                        throw new InvalidOperationException("Direct searchable text extraction did not find readable text in this PDF.");

                    ApplyQualitySummary(result);
                    return result;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (ex is PdfProcessingException) throw;
                    throw new PdfProcessingException("Failed to extract simple searchable PDF text: " + ex.Message, pdfPath, -1, ex);
                }
            }, ct);
        }

        private PageModel BuildPage(Page page, ResolvedConversionPlan plan, NativePdfLayoutResult result)
        {
            var model = new PageModel
            {
                PageNumber = page.Number,
                Width = page.Width,
                Height = page.Height
            };

            var words = NearestNeighbourWordExtractor.Instance
                .GetWords(page.Letters)
                .Where(w => !string.IsNullOrWhiteSpace(w.Text))
                .Select(ToRun)
                .Where(r => !string.IsNullOrWhiteSpace(r.Text))
                .ToList();

            var lines = BuildLines(words);
            foreach (var line in lines)
            {
                var repair = _rtlRepair.RepairLineRuns(line, plan != null && plan.IsRightToLeft);
                result.RtlTokensInspected += repair.TokensInspected;
                result.RtlTokensRepaired += repair.TokensRepaired;
            }

            var blocks = BuildBlocks(lines, plan);
            for (int i = 0; i < blocks.Count; i++)
                blocks[i].BlockNumber = i + 1;
            model.Blocks = blocks;
            return model;
        }

        private PageModel BuildSimpleTextPage(Page page, ResolvedConversionPlan plan, NativePdfLayoutResult result)
        {
            var model = new PageModel
            {
                PageNumber = page.Number,
                Width = page.Width,
                Height = page.Height
            };

            var lines = new List<TextLineModel>();
            string text = page.Text ?? "";
            string[] rawLines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
            int lineNumber = 1;
            double y = Math.Max(0, page.Height - 72);
            foreach (string raw in rawLines)
            {
                string lineText = raw == null ? "" : raw.Trim();
                if (string.IsNullOrWhiteSpace(lineText))
                    continue;

                bool rtl = RtlTextService.IsDominantRtl(lineText) || (plan != null && plan.IsRightToLeft);
                var line = new TextLineModel
                {
                    LineNumber = lineNumber++,
                    X = 72,
                    Y = y,
                    Width = Math.Max(1, page.Width - 144),
                    Height = 14,
                    IsRightToLeft = rtl,
                    Runs = new List<TextRunModel>
                    {
                        new TextRunModel
                        {
                            RawText = lineText,
                            Text = lineText,
                            X = 72,
                            Y = y,
                            Width = Math.Max(1, page.Width - 144),
                            Height = 14,
                            FontName = "Arial",
                            FontSize = 12,
                            IsRightToLeft = rtl
                        }
                    }
                };

                var repair = _rtlRepair.RepairLineRuns(line, rtl);
                result.RtlTokensInspected += repair.TokensInspected;
                result.RtlTokensRepaired += repair.TokensRepaired;
                lines.Add(line);
                y = Math.Max(0, y - 16);
            }

            model.Blocks = BuildBlocks(lines, plan);
            for (int i = 0; i < model.Blocks.Count; i++)
                model.Blocks[i].BlockNumber = i + 1;
            return model;
        }

        private static TextRunModel ToRun(Word word)
        {
            PdfRectangle box = word.BoundingBox;
            Letter first = word.Letters == null ? null : word.Letters.FirstOrDefault();
            string text = word.Text ?? "";
            return new TextRunModel
            {
                RawText = text,
                Text = text,
                X = box.Left,
                Y = box.Bottom,
                Width = Math.Max(0, box.Width),
                Height = Math.Max(0, box.Height),
                FontName = first == null ? "" : first.FontName,
                FontSize = first == null ? 0 : first.FontSize,
                IsRightToLeft = RtlTextService.IsDominantRtl(text),
                Glyphs = word.Letters == null ? new List<TextGlyphModel>() : word.Letters.Select(ToGlyph).ToList()
            };
        }

        private static TextGlyphModel ToGlyph(Letter letter)
        {
            PdfRectangle box = letter.BoundingBox;
            return new TextGlyphModel
            {
                Text = letter.Value,
                X = box.Left,
                Y = box.Bottom,
                Width = Math.Max(0, box.Width),
                Height = Math.Max(0, box.Height)
            };
        }

        private static IList<TextLineModel> BuildLines(IList<TextRunModel> runs)
        {
            var result = new List<TextLineModel>();
            if (runs == null || runs.Count == 0) return result;

            var ordered = runs.OrderByDescending(r => r.Y + r.Height / 2.0).ThenBy(r => r.X).ToList();
            var open = new List<List<TextRunModel>>();

            foreach (var run in ordered)
            {
                double center = run.Y + run.Height / 2.0;
                List<TextRunModel> line = null;
                foreach (var candidate in open)
                {
                    double candidateCenter = candidate.Average(r => r.Y + r.Height / 2.0);
                    double tolerance = Math.Max(3.0, Math.Max(candidate.Average(r => r.Height), run.Height) * 0.65);
                    if (Math.Abs(candidateCenter - center) <= tolerance)
                    {
                        line = candidate;
                        break;
                    }
                }

                if (line == null)
                {
                    line = new List<TextRunModel>();
                    open.Add(line);
                }
                line.Add(run);
            }

            int number = 1;
            foreach (var group in open.OrderByDescending(g => g.Average(r => r.Y + r.Height / 2.0)))
            {
                bool rtl = RtlTextService.IsDominantRtl(string.Join(" ", group.Select(r => r.Text)));
                var lineRuns = rtl ? group.OrderByDescending(r => r.X).ToList() : group.OrderBy(r => r.X).ToList();
                result.Add(new TextLineModel
                {
                    LineNumber = number++,
                    Runs = lineRuns,
                    IsRightToLeft = rtl,
                    X = lineRuns.Min(r => r.X),
                    Y = lineRuns.Min(r => r.Y),
                    Width = lineRuns.Max(r => r.X + r.Width) - lineRuns.Min(r => r.X),
                    Height = lineRuns.Max(r => r.Y + r.Height) - lineRuns.Min(r => r.Y)
                });
            }

            return result;
        }

        private static IList<TextBlockModel> BuildBlocks(IList<TextLineModel> lines, ResolvedConversionPlan plan)
        {
            var blocks = new List<TextBlockModel>();
            if (lines == null || lines.Count == 0) return blocks;

            var current = new List<TextLineModel>();
            double medianHeight = Median(lines.Select(l => l.Height).Where(h => h > 0).ToList(), 12);

            foreach (var line in lines)
            {
                if (current.Count > 0)
                {
                    var previous = current[current.Count - 1];
                    double gap = previous.Y - (line.Y + line.Height);
                    bool directionChanged = previous.IsRightToLeft != line.IsRightToLeft;
                    if (gap > medianHeight * 1.4 || directionChanged)
                    {
                        blocks.Add(BuildBlock(current, plan));
                        current = new List<TextLineModel>();
                    }
                }
                current.Add(line);
            }

            if (current.Count > 0)
                blocks.Add(BuildBlock(current, plan));

            return blocks;
        }

        private static TextBlockModel BuildBlock(IList<TextLineModel> lines, ResolvedConversionPlan plan)
        {
            bool rtl = RtlTextService.IsDominantRtl(string.Join(" ", lines.Select(l => l.Text)));
            if (!rtl && plan != null && plan.IsRightToLeft)
                rtl = lines.Any(l => l.IsRightToLeft);

            double left = lines.Min(l => l.X);
            double bottom = lines.Min(l => l.Y);
            double right = lines.Max(l => l.X + l.Width);
            double top = lines.Max(l => l.Y + l.Height);

            return new TextBlockModel
            {
                Lines = lines.ToList(),
                IsRightToLeft = rtl,
                RtlLanguage = rtl ? (plan == null ? RtlLanguage.MixedRtl : plan.RtlLanguage) : RtlLanguage.English,
                X = left,
                Y = bottom,
                Width = right - left,
                Height = top - bottom
            };
        }

        private static double Median(IList<double> values, double fallback)
        {
            if (values == null || values.Count == 0) return fallback;
            var ordered = values.OrderBy(x => x).ToList();
            int mid = ordered.Count / 2;
            if (ordered.Count % 2 == 1) return ordered[mid];
            return (ordered[mid - 1] + ordered[mid]) / 2.0;
        }

        private void ApplyQualitySummary(NativePdfLayoutResult result)
        {
            var quality = _quality.EvaluateLayout(result);
            result.RtlQualityPassed = quality.IsAcceptable;
            result.RtlTokensStillSuspicious = quality.LikelyReversedTokens;
            if (result.RtlTokensRepaired > 0)
                result.Warnings.Add("Native RTL text repair adjusted " + result.RtlTokensRepaired + " token(s).");
            if (!quality.IsAcceptable)
                result.Warnings.Add("Possible RTL extraction-order issue detected. " + quality.Summary + ".");
        }

        private static void AppendPlainText(StringBuilder sb, PageModel page, bool raw)
        {
            sb.AppendLine("--- Page " + page.PageNumber + " ---");
            foreach (var block in page.Blocks)
            {
                foreach (var line in block.Lines)
                {
                    if (raw)
                        sb.AppendLine(string.Join(" ", line.Runs.Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText)));
                    else
                        sb.AppendLine(line.Text);
                }
                sb.AppendLine();
            }
        }
    }
}
