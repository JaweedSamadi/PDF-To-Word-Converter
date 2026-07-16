using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace PdfToWordConverter.Services
{
    public class NativeRtlRepairResult
    {
        public string Text { get; set; } = "";
        public bool Changed { get; set; }
        public bool WasReversed { get; set; }
        public int TokensInspected { get; set; }
        public int TokensRepaired { get; set; }
    }

    public class NativeRtlTextRepairService
    {
        private static readonly Regex ArabicTokenRegex = new Regex(
            @"[\u0600-\u06FF\u0750-\u077F\u0870-\u08FF\uFB50-\uFEFF]+",
            RegexOptions.Compiled);
        private static readonly string[] PersianProductiveSuffixes =
        {
            "\u067E\u0630\u06CC\u0631\u06CC",
            "\u06A9\u0646\u0646\u062F\u0647",
            "\u06AF\u06CC\u0631\u06CC",
            "\u0633\u0627\u0632\u06CC",
            "\u0628\u0646\u062F\u06CC",
            "\u0634\u062F\u0647"
        };

        private readonly NativeTextQualityValidator _quality;

        public NativeRtlTextRepairService()
            : this(new NativeTextQualityValidator())
        {
        }

        public NativeRtlTextRepairService(NativeTextQualityValidator quality)
        {
            _quality = quality ?? new NativeTextQualityValidator();
        }

        public NativeRtlRepairResult RepairText(string text, bool lineIsRightToLeft)
        {
            var result = new NativeRtlRepairResult { Text = text ?? "" };
            if (string.IsNullOrEmpty(text))
                return result;

            var parts = Regex.Split(text, "(\r\n|\n|\r)");
            var sb = new StringBuilder(text.Length);
            foreach (string part in parts)
            {
                if (part == "\r\n" || part == "\n" || part == "\r")
                {
                    sb.Append(part);
                    continue;
                }

                var repairedLine = RepairLine(part, lineIsRightToLeft || RtlTextService.IsDominantRtl(part));
                result.TokensInspected += repairedLine.TokensInspected;
                result.TokensRepaired += repairedLine.TokensRepaired;
                if (repairedLine.Changed) result.Changed = true;
                if (repairedLine.WasReversed) result.WasReversed = true;
                sb.Append(repairedLine.Text);
            }

            result.Text = sb.ToString();
            return result;
        }

        public NativeRtlRepairResult RepairToken(
            string token,
            bool lineIsRightToLeft,
            IEnumerable<TextGlyphModel> glyphs = null,
            bool lineLooksVisualOrder = false)
        {
            var result = new NativeRtlRepairResult { Text = token ?? "" };
            if (string.IsNullOrEmpty(token))
                return result;

            string normalized = NormalizeForOutput(token);

            string coordinateCandidate = BuildCoordinateCandidate(glyphs);
            if (!string.IsNullOrWhiteSpace(coordinateCandidate))
            {
                coordinateCandidate = RestorePersianProductiveSuffixZwnj(coordinateCandidate);
                result.TokensInspected = 1;
                if (!string.Equals(coordinateCandidate, normalized, StringComparison.Ordinal))
                {
                    result.Text = coordinateCandidate;
                    result.Changed = true;
                    result.TokensRepaired = 1;
                }
                else if (!string.Equals(normalized, token, StringComparison.Ordinal))
                {
                    result.Text = normalized;
                    result.Changed = true;
                }
                return result;
            }

            if (!lineIsRightToLeft)
                return result;

            if (!NativeTextQualityValidator.ShouldInspectToken(token))
            {
                string zwnjCandidate = RestorePersianProductiveSuffixZwnj(normalized);
                if (!string.Equals(zwnjCandidate, token, StringComparison.Ordinal))
                {
                    result.Text = zwnjCandidate;
                    result.Changed = true;
                }
                return result;
            }

            result.TokensInspected = 1;
            string best = normalized;
            var baseScore = _quality.ScoreToken(normalized);

            if (string.Equals(best, normalized, StringComparison.Ordinal))
            {
                string reversed = ReverseGraphemes(normalized);
                if (!string.Equals(reversed, normalized, StringComparison.Ordinal) &&
                    (baseScore.IsRepairCandidate || lineLooksVisualOrder && baseScore.IsAmbiguousRepairCandidate))
                {
                    best = reversed;
                    result.WasReversed = true;
                }
            }

            best = RestorePersianProductiveSuffixZwnj(best);

            if (!string.Equals(best, token, StringComparison.Ordinal))
            {
                result.Text = best;
                result.Changed = true;
                if (!string.Equals(best, normalized, StringComparison.Ordinal))
                    result.WasReversed = true;
                result.TokensRepaired = result.WasReversed ? 1 : 0;
            }

            return result;
        }

        public NativeRtlRepairResult RepairLayout(NativePdfLayoutResult layout, bool planIsRightToLeft)
        {
            var result = new NativeRtlRepairResult();
            if (layout == null || layout.Pages == null)
                return result;

            foreach (var page in layout.Pages)
            {
                if (page == null || page.Blocks == null) continue;
                foreach (var block in page.Blocks)
                {
                    if (block == null || block.Lines == null) continue;
                    foreach (var line in block.Lines)
                    {
                        var lineRepair = RepairLineRuns(line, planIsRightToLeft || block.IsRightToLeft);
                        result.TokensInspected += lineRepair.TokensInspected;
                        result.TokensRepaired += lineRepair.TokensRepaired;
                        if (lineRepair.Changed) result.Changed = true;
                        if (lineRepair.WasReversed) result.WasReversed = true;
                    }
                    block.IsRightToLeft = planIsRightToLeft || RtlTextService.IsDominantRtl(block.Text);
                }
            }

            layout.PlainText = BuildPlainText(layout);
            var quality = _quality.EvaluateLayout(layout);
            layout.RtlQualityPassed = quality.IsAcceptable;
            layout.RtlTokensStillSuspicious = quality.LikelyReversedTokens;
            layout.RtlTokensInspected = Math.Max(layout.RtlTokensInspected, result.TokensInspected);
            layout.RtlTokensRepaired += result.TokensRepaired;
            result.Text = layout.PlainText;
            return result;
        }

        public NativeRtlRepairResult RepairLineRuns(TextLineModel line, bool lineIsRightToLeft)
        {
            var result = new NativeRtlRepairResult();
            if (line == null || line.Runs == null || line.Runs.Count == 0)
                return result;

            string lineText = string.Join(" ", line.Runs.Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText));
            bool rtl = lineIsRightToLeft || RtlTextService.IsDominantRtl(lineText);
            bool lineLooksVisualOrder = _quality.IsLikelyVisualOrderLine(lineText);

            foreach (var run in line.Runs)
            {
                if (run == null) continue;

                NativeRtlRepairResult repaired;
                if (HasGlyphs(run))
                    repaired = RepairToken(run.Text, rtl, run.Glyphs, lineLooksVisualOrder);
                else
                    repaired = RepairText(run.Text, rtl);

                result.TokensInspected += repaired.TokensInspected;
                result.TokensRepaired += repaired.TokensRepaired;
                if (repaired.Changed) result.Changed = true;
                if (repaired.WasReversed) result.WasReversed = true;
                run.Text = repaired.Text;
                run.WasRepaired = repaired.Changed || run.WasRepaired;
                run.IsRightToLeft = RtlTextService.IsDominantRtl(run.Text);
            }

            line.IsRightToLeft = rtl || RtlTextService.IsDominantRtl(line.Text);
            result.Text = line.Text;
            return result;
        }

        private static bool HasGlyphs(TextRunModel run)
        {
            if (run == null || run.Glyphs == null || run.Glyphs.Count == 0)
                return false;
            return run.Glyphs.Any(g => g != null && !string.IsNullOrEmpty(g.Text));
        }

        public static string ReverseGraphemes(string text)
        {
            if (string.IsNullOrEmpty(text))
                return text ?? "";

            int[] indexes = StringInfo.ParseCombiningCharacters(text);
            var sb = new StringBuilder(text.Length);
            for (int i = indexes.Length - 1; i >= 0; i--)
            {
                int start = indexes[i];
                int end = i == indexes.Length - 1 ? text.Length : indexes[i + 1];
                sb.Append(text.Substring(start, end - start));
            }
            return sb.ToString();
        }

        private NativeRtlRepairResult RepairLine(string line, bool lineIsRightToLeft)
        {
            var result = new NativeRtlRepairResult { Text = line ?? "" };
            if (string.IsNullOrEmpty(line) || !lineIsRightToLeft)
                return result;

            bool lineLooksVisualOrder = _quality.IsLikelyVisualOrderLine(line);
            var sb = new StringBuilder(line.Length);
            int index = 0;
            foreach (Match match in ArabicTokenRegex.Matches(line))
            {
                if (match.Index > index)
                    sb.Append(line.Substring(index, match.Index - index));

                var repaired = RepairToken(match.Value, true, null, lineLooksVisualOrder);
                result.TokensInspected += repaired.TokensInspected;
                result.TokensRepaired += repaired.TokensRepaired;
                if (repaired.Changed) result.Changed = true;
                if (repaired.WasReversed) result.WasReversed = true;
                sb.Append(repaired.Text);
                index = match.Index + match.Length;
            }

            if (index < line.Length)
                sb.Append(line.Substring(index));

            result.Text = sb.ToString();
            return result;
        }

        private static string BuildCoordinateCandidate(IEnumerable<TextGlyphModel> glyphs)
        {
            if (glyphs == null)
                return "";

            var available = glyphs
                .Where(g => g != null && !string.IsNullOrEmpty(g.Text))
                .ToList();

            if (available.Count == 0)
                return "";

            bool rtl = available.Any(g => RtlTextService.ContainsRtl(g.Text)) &&
                       !available.Any(g => ContainsLatinLetterOrDigit(g.Text));
            var ordered = (rtl
                    ? available.OrderByDescending(g => g.X + g.Width / 2.0)
                    : available.OrderBy(g => g.X + g.Width / 2.0))
                .Select(g => NormalizeForOutput(g.Text))
                .ToList();

            string candidate = string.Concat(ordered);
            return candidate;
        }

        private static bool ContainsLatinLetterOrDigit(string text)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            foreach (char c in text)
            {
                if ((c >= 'A' && c <= 'Z') ||
                    (c >= 'a' && c <= 'z') ||
                    (c >= '0' && c <= '9'))
                    return true;
            }
            return false;
        }

        private static bool IsSingleArabicToken(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            Match match = ArabicTokenRegex.Match(text);
            return match.Success && match.Index == 0 && match.Length == text.Length;
        }

        private static string NormalizeForOutput(string token)
        {
            if (string.IsNullOrEmpty(token))
                return "";

            string normalized = RtlTextService.NormalizeArabicPresentationForms(token);
            return normalized.Replace("\u0640", "");
        }

        private static string RestorePersianProductiveSuffixZwnj(string token)
        {
            if (string.IsNullOrEmpty(token) ||
                token.IndexOf('\u200C') >= 0 ||
                token.Any(char.IsWhiteSpace) ||
                ContainsLatinLetterOrDigit(token) ||
                ContainsPashtoSpecificLetter(token))
                return token ?? "";

            foreach (string suffix in PersianProductiveSuffixes.OrderByDescending(s => s.Length))
            {
                if (!token.EndsWith(suffix, StringComparison.Ordinal) || token.Length <= suffix.Length)
                    continue;

                int suffixStart = token.Length - suffix.Length;
                if (suffixStart <= 0 || token[suffixStart - 1] == '\u200C')
                    continue;

                string stem = token.Substring(0, suffixStart);
                if (stem.Count(IsArabicScriptLetter) < 3)
                    continue;

                return stem + "\u200C" + suffix;
            }

            return token;
        }

        private static bool IsArabicScriptLetter(char c)
        {
            return (c >= '\u0600' && c <= '\u06FF') ||
                   (c >= '\u0750' && c <= '\u077F') ||
                   (c >= '\u0870' && c <= '\u08FF') ||
                   (c >= '\uFB50' && c <= '\uFEFF');
        }

        private static bool ContainsPashtoSpecificLetter(string text)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            foreach (char c in text)
            {
                if (c == '\u067C' || // ټ
                    c == '\u0681' || // ځ
                    c == '\u0685' || // څ
                    c == '\u0689' || // ډ
                    c == '\u0693' || // ړ
                    c == '\u0696' || // ږ
                    c == '\u069A' || // ښ
                    c == '\u06BC' || // ڼ
                    c == '\u06CD' || // ۍ
                    c == '\u06D0')   // ې
                    return true;
            }

            return false;
        }

        private static string BuildPlainText(NativePdfLayoutResult layout)
        {
            if (layout == null || layout.Pages == null)
                return "";

            var sb = new StringBuilder();
            foreach (var page in layout.Pages)
            {
                if (page == null) continue;
                sb.AppendLine("--- Page " + page.PageNumber + " ---");
                if (page.Blocks != null)
                {
                    foreach (var block in page.Blocks)
                    {
                        if (block == null || block.Lines == null) continue;
                        foreach (var line in block.Lines)
                            sb.AppendLine(line == null ? "" : line.Text);
                        sb.AppendLine();
                    }
                }
            }
            return sb.ToString();
        }
    }
}
