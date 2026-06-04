using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace PdfToWordConverter.Services
{
    public static class RtlTextService
    {
        private static readonly HashSet<string> StrongStartWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "بسم", "سلام", "این", "آن", "ما", "من", "شما", "او", "وی", "افغانستان", "کابل",
            "الله", "الحمد", "محمد", "در", "به", "از", "برای"
        };

        private static readonly HashSet<string> StrongEndWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "است", "هست", "بود", "باشد", "شد", "شود", "نیست", "گردد", "کرد", "اند", "همه"
        };

        private static readonly HashSet<string> WeakStartWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "را", "ها", "های", "تر", "ترین", "است", "بود", "شد", "شود", "باشد"
        };

        private static readonly HashSet<string> WeakEndWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "به", "از", "در", "برای", "با", "و", "که", "یا", "تا"
        };

        public static bool IsRtlChar(char c)
        {
            return (c >= '\u0590' && c <= '\u05FF') ||
                   (c >= '\u0600' && c <= '\u06FF') ||
                   (c >= '\u0750' && c <= '\u077F') ||
                   (c >= '\u0870' && c <= '\u089F') ||
                   (c >= '\u08A0' && c <= '\u08FF') ||
                   (c >= '\uFB50' && c <= '\uFDFF') ||
                   (c >= '\uFE70' && c <= '\uFEFF');
        }

        public static bool ContainsRtl(string text)
        {
            return !string.IsNullOrEmpty(text) && text.Any(IsRtlChar);
        }

        public static bool IsDominantRtl(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            int rtl = 0;
            int ltr = 0;
            foreach (char c in text)
            {
                if (IsRtlChar(c)) rtl++;
                else if (char.IsLetter(c)) ltr++;
            }

            if (rtl == 0) return false;
            if (ltr == 0) return true;
            return rtl >= ltr || ltr <= rtl * 2;
        }

        public static bool IsPashtoText(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.Any(c => c == 'ټ' || c == 'ډ' || c == 'ړ' || c == 'ږ' || c == 'ښ' ||
                                 c == 'ګ' || c == 'ڼ' || c == 'څ' || c == 'ځ');
        }

        public static bool IsPersianDariText(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.Any(c => c == 'پ' || c == 'چ' || c == 'ژ' || c == 'گ' || c == 'ک' || c == 'ی');
        }

        public static string NormalizeArabicPresentationForms(string text)
        {
            return string.IsNullOrEmpty(text) ? text : text.Normalize(NormalizationForm.FormKC);
        }

        public static string NormalizeDigits(string text, DigitMode mode)
        {
            if (string.IsNullOrEmpty(text) || mode == DigitMode.PreserveOriginal) return text;

            var sb = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                int digit = GetDigitValue(c);
                if (digit < 0)
                {
                    sb.Append(c);
                    continue;
                }

                if (mode == DigitMode.English)
                    sb.Append((char)('0' + digit));
                else if (mode == DigitMode.Persian)
                    sb.Append((char)('\u06F0' + digit));
                else if (mode == DigitMode.ArabicIndic)
                    sb.Append((char)('\u0660' + digit));
                else
                    sb.Append(c);
            }

            return sb.ToString();
        }

        public static string FixCommonOcrMistakes(string text, RtlLanguage language)
        {
            if (string.IsNullOrEmpty(text)) return text;

            string fixedText = NormalizeArabicPresentationForms(text)
                .Replace("\u0640", ""); // tatweel/kashida

            RtlLanguage resolved = ResolveLanguage(fixedText, language);
            if (resolved == RtlLanguage.PersianDari ||
                resolved == RtlLanguage.Pashto ||
                resolved == RtlLanguage.MixedRtl ||
                resolved == RtlLanguage.MixedEnglishRtl)
            {
                fixedText = fixedText
                    .Replace('\u064A', '\u06CC') // Arabic yeh -> Persian yeh
                    .Replace('\u0649', '\u06CC')
                    .Replace('\u0643', '\u06A9'); // Arabic kaf -> Persian kaf
            }
            else if (resolved == RtlLanguage.Arabic)
            {
                fixedText = fixedText
                    .Replace('\u06CC', '\u064A')
                    .Replace('\u06A9', '\u0643');
            }

            return fixedText;
        }

        public static bool ShouldApplyVisualToLogicalFix(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || !IsDominantRtl(text)) return false;

            foreach (string line in SplitLines(text))
            {
                if (ShouldApplyVisualToLogicalFixForLine(line))
                    return true;
            }

            return false;
        }

        public static string ConvertVisualToLogicalByWordsSafely(string text)
        {
            if (string.IsNullOrEmpty(text) || !ShouldApplyVisualToLogicalFix(text)) return text;

            var parts = Regex.Split(text, "(\r\n|\n|\r)");
            var sb = new StringBuilder(text.Length);
            foreach (string part in parts)
            {
                if (part == "\r\n" || part == "\n" || part == "\r")
                    sb.Append(part);
                else if (ShouldApplyVisualToLogicalFixForLine(part))
                    sb.Append(ReverseWordsOnly(part));
                else
                    sb.Append(part);
            }

            return sb.ToString();
        }

        public static string NormalizeForExport(string text, RtlLanguage language, DigitMode digitMode)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";

            string normalized = NormalizeArabicPresentationForms(text);
            normalized = FixCommonOcrMistakes(normalized, language);

            if (ShouldApplyVisualToLogicalFix(normalized))
                normalized = ConvertVisualToLogicalByWordsSafely(normalized);

            return NormalizeDigits(normalized, digitMode);
        }

        private static bool ShouldApplyVisualToLogicalFixForLine(string line)
        {
            string trimmed = (line ?? "").Trim();
            if (trimmed.Length == 0 || !IsDominantRtl(trimmed)) return false;

            // Mixed English/RTL text is too easy to damage. Let Word's bidi engine handle it.
            if (Regex.IsMatch(trimmed, @"[A-Za-z]")) return false;

            var rtlWords = GetRtlWords(trimmed);
            if (rtlWords.Count < 3) return false;

            string reversed = ReverseWordsOnly(trimmed);
            int originalScore = ScoreLogicalWordOrder(trimmed);
            int reversedScore = ScoreLogicalWordOrder(reversed);
            bool punctuationEvidence =
                Regex.IsMatch(trimmed, @"^[\.,;:!\?؟،؛\)\]\}]+") ||
                Regex.IsMatch(trimmed, @"[\(\[\{]+$");

            if (punctuationEvidence && reversedScore >= originalScore)
                return true;

            return reversedScore >= originalScore + 4 && originalScore <= 2;
        }

        private static string ReverseWordsOnly(string line)
        {
            if (string.IsNullOrWhiteSpace(line)) return line;

            Match leading = Regex.Match(line, @"^\s+");
            Match trailing = Regex.Match(line, @"\s+$");
            string prefix = leading.Success ? leading.Value : "";
            string suffix = trailing.Success ? trailing.Value : "";
            string core = line.Trim();

            var tokens = Regex.Matches(core, @"[^\s]+").Cast<Match>().Select(m => m.Value).ToList();
            if (tokens.Count < 2) return line;

            tokens.Reverse();
            return prefix + string.Join(" ", tokens.ToArray()) + suffix;
        }

        private static int ScoreLogicalWordOrder(string text)
        {
            var words = GetRtlWords(NormalizeForScoring(text));
            if (words.Count == 0) return 0;

            int score = 0;
            string first = words[0];
            string last = words[words.Count - 1];

            if (StrongStartWords.Contains(first)) score += 3;
            if (StrongEndWords.Contains(last)) score += 3;
            if (WeakStartWords.Contains(first)) score -= 3;
            if (WeakEndWords.Contains(last)) score -= 3;
            if (Regex.IsMatch(text.Trim(), @"^[\.,;:!\?؟،؛\)\]\}]+")) score -= 4;
            if (Regex.IsMatch(text.Trim(), @"[\(\[\{]+$")) score -= 4;
            if (Regex.IsMatch(text.Trim(), @"[\.,;:!\?؟،؛]$")) score += 1;

            foreach (string word in words)
            {
                if (word.StartsWith("می", StringComparison.Ordinal) || word.StartsWith("نمی", StringComparison.Ordinal)) score += 1;
                if (word.EndsWith("ها", StringComparison.Ordinal) ||
                    word.EndsWith("های", StringComparison.Ordinal) ||
                    word.EndsWith("تر", StringComparison.Ordinal) ||
                    word.EndsWith("ترین", StringComparison.Ordinal))
                    score += 1;
            }

            return score;
        }

        private static List<string> GetRtlWords(string text)
        {
            if (string.IsNullOrEmpty(text)) return new List<string>();
            return Regex.Matches(text, @"[\u0590-\u08FF\uFB50-\uFEFF]{1,}")
                .Cast<Match>()
                .Select(m => m.Value)
                .Where(w => w.Any(IsRtlChar))
                .ToList();
        }

        private static IEnumerable<string> SplitLines(string text)
        {
            return Regex.Split(text ?? "", "\r\n|\n|\r");
        }

        private static string NormalizeForScoring(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string s = NormalizeArabicPresentationForms(text)
                .Replace('\u064A', '\u06CC')
                .Replace('\u0649', '\u06CC')
                .Replace('\u0643', '\u06A9')
                .Replace("\u200C", "");
            return Regex.Replace(s, @"[\u064B-\u065F\u0670\u0640]", "");
        }

        private static int GetDigitValue(char c)
        {
            if (c >= '0' && c <= '9') return c - '0';
            if (c >= '\u06F0' && c <= '\u06F9') return c - '\u06F0';
            if (c >= '\u0660' && c <= '\u0669') return c - '\u0660';
            return -1;
        }

        private static RtlLanguage ResolveLanguage(string text, RtlLanguage language)
        {
            if (language != RtlLanguage.Auto) return language;
            if (!ContainsRtl(text)) return RtlLanguage.English;
            if (IsPashtoText(text)) return RtlLanguage.Pashto;
            if (IsPersianDariText(text)) return RtlLanguage.PersianDari;
            return RtlLanguage.Arabic;
        }
    }
}
