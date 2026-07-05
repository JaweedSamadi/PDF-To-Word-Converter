using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace PdfToWordConverter.Services
{
    public class NativeTextQualityResult
    {
        public int TotalRtlTokens { get; set; }
        public int LikelyReversedTokens { get; set; }
        public int SuspiciousRtlLines { get; set; }
        public double ReversedTokenRatio { get; set; }
        public bool NeedsRepair { get; set; }
        public bool IsAcceptable { get { return !NeedsRepair; } }
        public string Summary
        {
            get
            {
                return "RTL tokens=" + TotalRtlTokens +
                       ", likely reversed=" + LikelyReversedTokens +
                       ", suspicious lines=" + SuspiciousRtlLines +
                       ", ratio=" + ReversedTokenRatio.ToString("0.00", CultureInfo.InvariantCulture);
            }
        }
    }

    public class NativeRtlTokenScore
    {
        public string Token { get; set; } = "";
        public string ReversedToken { get; set; } = "";
        public double NormalScore { get; set; }
        public double ReversedScore { get; set; }
        public bool IsRepairCandidate { get; set; }
        public bool IsAmbiguousRepairCandidate { get; set; }
    }

    public class NativeTextSourceComparison
    {
        public string FirstSourceName { get; set; } = "";
        public string SecondSourceName { get; set; } = "";
        public NativeTextQualityResult FirstQuality { get; set; } = new NativeTextQualityResult();
        public NativeTextQualityResult SecondQuality { get; set; } = new NativeTextQualityResult();
        public int FirstLikelyReversedLines { get; set; }
        public int SecondLikelyReversedLines { get; set; }
        public double FirstRiskScore { get; set; }
        public double SecondRiskScore { get; set; }
        public string SaferSourceName { get; set; } = "";
        public bool FirstIsSafer { get { return string.Equals(SaferSourceName, FirstSourceName, StringComparison.Ordinal); } }
        public bool SecondIsSafer { get { return string.Equals(SaferSourceName, SecondSourceName, StringComparison.Ordinal); } }
        public string Summary
        {
            get
            {
                return FirstSourceName + " risk=" + FirstRiskScore.ToString("0.00", CultureInfo.InvariantCulture) +
                       ", " + SecondSourceName + " risk=" + SecondRiskScore.ToString("0.00", CultureInfo.InvariantCulture) +
                       ", safer=" + SaferSourceName;
            }
        }
    }

    public class NativeTextQualityValidator
    {
        private static readonly Regex ArabicTokenRegex = new Regex(
            @"[\u0600-\u06FF\u0750-\u077F\u0870-\u08FF\uFB50-\uFEFF]+",
            RegexOptions.Compiled);

        public NativeTextQualityResult EvaluateLayout(NativePdfLayoutResult layout)
        {
            return Evaluate(layout == null ? "" : layout.PlainText);
        }

        public NativeTextQualityResult Evaluate(string text)
        {
            var result = new NativeTextQualityResult();
            if (string.IsNullOrWhiteSpace(text))
                return result;

            foreach (string rawLine in Regex.Split(text, "\r\n|\n|\r"))
            {
                string line = rawLine == null ? "" : rawLine.Trim();
                if (line.Length == 0 || !RtlTextService.IsDominantRtl(line))
                    continue;

                var scores = GetTokenScores(line)
                    .Where(s => ShouldInspectToken(s.Token))
                    .ToList();
                if (scores.Count == 0)
                    continue;

                int suspicious = scores.Count(s => s.IsRepairCandidate);
                result.TotalRtlTokens += scores.Count;
                result.LikelyReversedTokens += suspicious;

                if (scores.Count >= 3 && suspicious >= Math.Max(2, (int)Math.Ceiling(scores.Count * 0.45)))
                    result.SuspiciousRtlLines++;
            }

            result.ReversedTokenRatio = result.TotalRtlTokens == 0
                ? 0
                : (double)result.LikelyReversedTokens / result.TotalRtlTokens;
            result.NeedsRepair =
                result.TotalRtlTokens >= 3 &&
                result.LikelyReversedTokens >= 2 &&
                (result.ReversedTokenRatio >= 0.30 || result.SuspiciousRtlLines > 0);
            return result;
        }

        public NativeTextSourceComparison CompareTextSources(
            string firstSourceName,
            string firstText,
            string secondSourceName,
            string secondText)
        {
            var firstQuality = Evaluate(firstText);
            var secondQuality = Evaluate(secondText);
            int firstLines = RtlTextService.CountLikelyReversedRtlLines(firstText);
            int secondLines = RtlTextService.CountLikelyReversedRtlLines(secondText);
            double firstRisk = CalculateRiskScore(firstText, firstQuality, firstLines);
            double secondRisk = CalculateRiskScore(secondText, secondQuality, secondLines);
            string safer = "";
            if (firstRisk < secondRisk)
                safer = firstSourceName ?? "";
            else if (secondRisk < firstRisk)
                safer = secondSourceName ?? "";
            else
                safer = "Equal";

            return new NativeTextSourceComparison
            {
                FirstSourceName = firstSourceName ?? "",
                SecondSourceName = secondSourceName ?? "",
                FirstQuality = firstQuality,
                SecondQuality = secondQuality,
                FirstLikelyReversedLines = firstLines,
                SecondLikelyReversedLines = secondLines,
                FirstRiskScore = firstRisk,
                SecondRiskScore = secondRisk,
                SaferSourceName = safer
            };
        }

        public bool IsLikelyReversedToken(string token)
        {
            return ScoreToken(token).IsRepairCandidate;
        }

        public bool IsLikelyVisualOrderLine(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || !RtlTextService.IsDominantRtl(text))
                return false;

            var scores = GetTokenScores(text)
                .Where(s => ShouldInspectToken(s.Token))
                .ToList();
            if (scores.Count < 3) return false;

            int repairCandidates = scores.Count(s => s.IsRepairCandidate);
            return repairCandidates >= Math.Max(2, (int)Math.Ceiling(scores.Count * 0.45));
        }

        public IEnumerable<NativeRtlTokenScore> GetTokenScores(string text)
        {
            if (string.IsNullOrEmpty(text))
                yield break;

            foreach (Match match in ArabicTokenRegex.Matches(text))
                yield return ScoreToken(match.Value);
        }

        public NativeRtlTokenScore ScoreToken(string token)
        {
            string normalized = NormalizeArabicToken(token);
            string reversed = NativeRtlTextRepairService.ReverseGraphemes(normalized);
            double normalScore = ScoreLogicalTokenShape(normalized);
            double reversedScore = ScoreLogicalTokenShape(reversed);
            double delta = reversedScore - normalScore;

            return new NativeRtlTokenScore
            {
                Token = token ?? "",
                ReversedToken = reversed,
                NormalScore = normalScore,
                ReversedScore = reversedScore,
                IsRepairCandidate = ShouldInspectToken(normalized) && delta >= 1.15 && reversedScore >= 0.25,
                IsAmbiguousRepairCandidate = ShouldInspectToken(normalized) && delta >= 0.35 && reversedScore >= 0.15
            };
        }

        public static bool ShouldInspectToken(string token)
        {
            if (string.IsNullOrWhiteSpace(token))
                return false;
            if (ContainsAsciiLetterOrDigit(token))
                return false;

            string normalized = NormalizeArabicToken(token);
            int arabicLetters = 0;
            int letters = 0;
            foreach (char c in normalized)
            {
                if (char.IsLetter(c)) letters++;
                if (IsArabicScriptLetter(c)) arabicLetters++;
            }

            if (arabicLetters < 3)
                return false;
            return letters == 0 || (double)arabicLetters / letters >= 0.70;
        }

        public static string NormalizeArabicToken(string token)
        {
            if (string.IsNullOrEmpty(token))
                return "";

            string normalized = RtlTextService.NormalizeArabicPresentationForms(token);
            var chars = new List<char>(normalized.Length);
            foreach (char c in normalized)
            {
                if (IsArabicDiacritic(c) || c == '\u0640' || c == '\u200C' || c == '\u200D')
                    continue;
                chars.Add(c);
            }

            return new string(chars.ToArray());
        }

        public static bool IsArabicScriptLetter(char c)
        {
            if (!char.IsLetter(c))
                return false;
            return (c >= '\u0600' && c <= '\u06FF') ||
                   (c >= '\u0750' && c <= '\u077F') ||
                   (c >= '\u0870' && c <= '\u08FF') ||
                   (c >= '\uFB50' && c <= '\uFDFF') ||
                   (c >= '\uFE70' && c <= '\uFEFF');
        }

        private static bool ContainsAsciiLetterOrDigit(string text)
        {
            foreach (char c in text)
            {
                if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9'))
                    return true;
            }
            return false;
        }

        private static double CalculateRiskScore(string text, NativeTextQualityResult quality, int likelyReversedLines)
        {
            double score = 0;
            if (!HasReadableText(text))
                score += 1000;
            if (quality == null)
                return score + 1000;

            score += quality.LikelyReversedTokens * 4.0;
            score += quality.SuspiciousRtlLines * 10.0;
            score += likelyReversedLines * 12.0;
            if (quality.NeedsRepair)
                score += 25.0;
            score += quality.ReversedTokenRatio * 10.0;
            return score;
        }

        private static bool HasReadableText(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;

            foreach (char c in text)
            {
                if (char.IsLetterOrDigit(c))
                    return true;
            }
            return false;
        }

        private static bool IsArabicDiacritic(char c)
        {
            return (c >= '\u064B' && c <= '\u065F') ||
                   c == '\u0670' ||
                   (c >= '\u06D6' && c <= '\u06ED');
        }

        private static double ScoreLogicalTokenShape(string token)
        {
            if (!ShouldInspectShape(token))
                return 0;

            string t = token;
            char first = t[0];
            char last = t[t.Length - 1];
            double score = 0;

            if (IsCommonArabicScriptStart(first)) score += 0.30;
            if (IsCommonPersianEnding(last)) score += 0.45;
            if (last == '\u06CC' || last == '\u064A' || last == '\u0649') score += 0.65;
            if (last == '\u0647' || last == '\u06C0' || last == '\u06D5') score += 0.20;
            if (StartsWithSuffixLikeLetter(first, t.Length)) score -= 0.85;
            if (EndsWithRareLongWordFinal(last, t.Length)) score -= 1.30;

            if (HasGenericPersianSuffix(t)) score += 0.55;
            if (HasGenericArabicScriptPrefix(t)) score += 0.25;
            if (HasUnlikelyStartCluster(t)) score -= 0.45;
            if (HasUnlikelyFinalCluster(t)) score -= 0.45;

            return score;
        }

        private static bool ShouldInspectShape(string token)
        {
            if (string.IsNullOrWhiteSpace(token) || token.Length < 3)
                return false;
            return token.Count(IsArabicScriptLetter) >= 3;
        }

        private static bool IsCommonArabicScriptStart(char c)
        {
            return c == '\u0622' || c == '\u0627' || c == '\u0628' || c == '\u067E' ||
                   c == '\u062A' || c == '\u062C' || c == '\u0686' || c == '\u062D' ||
                   c == '\u062E' || c == '\u062F' || c == '\u0631' || c == '\u0632' ||
                   c == '\u0633' || c == '\u0634' || c == '\u0641' || c == '\u0642' ||
                   c == '\u06A9' || c == '\u0643' || c == '\u06AF' || c == '\u0644' ||
                   c == '\u0645' || c == '\u0646' || c == '\u0647' || c == '\u0648';
        }

        private static bool IsCommonPersianEnding(char c)
        {
            return c == '\u062A' || c == '\u062F' || c == '\u0631' || c == '\u0634' ||
                   c == '\u0645' || c == '\u0646' || c == '\u0647' || c == '\u06CC' ||
                   c == '\u064A' || c == '\u0649' || c == '\u06D0' || c == '\u06D2';
        }

        private static bool StartsWithSuffixLikeLetter(char c, int length)
        {
            if (length < 4) return false;
            return c == '\u06CC' || c == '\u064A' || c == '\u0649' || c == '\u06D0' || c == '\u06D2';
        }

        private static bool EndsWithRareLongWordFinal(char c, int length)
        {
            if (length < 4) return false;
            return c == '\u0622' || c == '\u0627' || c == '\u0628' || c == '\u067E' ||
                   c == '\u062C' || c == '\u0686' || c == '\u062E' || c == '\u0641' ||
                   c == '\u0642' || c == '\u06A9' || c == '\u0643' || c == '\u06AF' ||
                   c == '\u0644';
        }

        private static bool HasGenericPersianSuffix(string t)
        {
            return t.EndsWith("\u0647\u0627", StringComparison.Ordinal) ||
                   t.EndsWith("\u0647\u0627\u06CC", StringComparison.Ordinal) ||
                   t.EndsWith("\u0627\u0646", StringComparison.Ordinal) ||
                   t.EndsWith("\u0627\u062A", StringComparison.Ordinal) ||
                   t.EndsWith("\u062A\u0631", StringComparison.Ordinal) ||
                   t.EndsWith("\u062A\u0631\u06CC\u0646", StringComparison.Ordinal) ||
                   t.EndsWith("\u0645\u0646\u062F", StringComparison.Ordinal) ||
                   t.EndsWith("\u0646\u062F", StringComparison.Ordinal);
        }

        private static bool HasGenericArabicScriptPrefix(string t)
        {
            return t.StartsWith("\u0645\u06CC", StringComparison.Ordinal) ||
                   t.StartsWith("\u0646\u0645\u06CC", StringComparison.Ordinal) ||
                   t.StartsWith("\u0628\u06CC", StringComparison.Ordinal);
        }

        private static bool HasUnlikelyStartCluster(string t)
        {
            if (t.Length < 4) return false;
            return t.StartsWith("\u06CC\u0627", StringComparison.Ordinal) && !t.EndsWith("\u06CC", StringComparison.Ordinal) ||
                   t.StartsWith("\u0647\u0627", StringComparison.Ordinal) && !t.EndsWith("\u06CC", StringComparison.Ordinal);
        }

        private static bool HasUnlikelyFinalCluster(string t)
        {
            if (t.Length < 4) return false;
            return t.EndsWith("\u0622", StringComparison.Ordinal) ||
                   t.EndsWith("\u064B", StringComparison.Ordinal) ||
                   t.EndsWith("\u06CC\u0627", StringComparison.Ordinal);
        }
    }
}
