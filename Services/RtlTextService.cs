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

        private static readonly HashSet<string> KnownLogicalWords = new HashSet<string>(StringComparer.Ordinal)
        {
            "وزارت", "معارف", "زبان", "ادبیات", "درسی", "صنف", "دهم", "افغانستان", "وطن",
            "سرود", "ملی", "کتاب", "درس", "فنی", "سلام", "این", "است", "بود", "شد",
            "پشتو", "هزاره", "تاجک", "ترکمن", "بلوچ", "پامیر", "نورستانی", "قاموس",
            "مضمون", "تعلیمی", "شمول", "فهرست", "حق", "نوم", "رهبر", "دی", "دری",
            "کور", "عزت", "قهرمان", "بچی", "آسمان", "جاودان", "آسیا", "سینه", "واد",
            "الله", "محمد", "ناشرین", "مؤلفان", "گروه", "مشخصات", "ناشران", "چاپ",
            "سال", "فصل", "درس", "خواندن", "معلم", "دانش", "آموز", "افغان"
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
            // Do not reverse RTL text. Word BiDi formatting should handle direction.
            return false;
        }

        public static string ConvertVisualToLogicalByWordsSafely(string text)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";

            return Regex.Replace(text, @"^.*$", match =>
            {
                string line = match.Value;
                return ShouldApplyVisualToLogicalFixForLine(line) ? ReverseVisualRtlLine(line) : line;
            }, RegexOptions.Multiline);
        }

        public static string NormalizeForExport(string text, RtlLanguage language, DigitMode digitMode)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";

            string normalized = NormalizeArabicPresentationForms(text);
            normalized = FixCommonOcrMistakes(normalized, language);

            // Do not reverse RTL text. Word BiDi formatting should handle direction.
            return NormalizeDigits(normalized, digitMode);
        }

        private static bool ShouldApplyVisualToLogicalFixForLine(string line)
        {
            string trimmed = (line ?? "").Trim();
            if (trimmed.Length == 0 || !IsDominantRtl(trimmed)) return false;
            if (ScoreLogicalWordOrder(trimmed) >= 4) return false;

            string fixedLine = ReverseVisualRtlLine(trimmed);
            if (fixedLine == trimmed) return false;

            int originalKnown = CountSignificantKnownWords(trimmed);
            int fixedKnown = CountSignificantKnownWords(fixedLine);
            if (fixedKnown > originalKnown) return true;
            if (originalKnown > 0) return false;

            return ScoreLogicalWordOrder(fixedLine) > ScoreLogicalWordOrder(trimmed);
        }

        private static int CountSignificantKnownWords(string text)
        {
            int count = 0;
            foreach (string word in GetRtlWords(NormalizeForScoring(text)))
            {
                if (word.Length < 3) continue;
                if (KnownLogicalWords.Contains(word))
                    count++;
            }
            return count;
        }

        private static int CountKnownLogicalWords(string text)
        {
            return CountSignificantKnownWords(text);
        }

        private static string ReverseVisualRtlLine(string line)
        {
            if (string.IsNullOrEmpty(line)) return line ?? "";
            if (!line.Any(IsAsciiLtrChar))
                return ReverseString(line);

            var result = new StringBuilder(line.Length);
            var current = new StringBuilder();
            bool? rtlRun = null;

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                bool rtl = IsRtlChar(c);
                bool ltr = IsAsciiLtrChar(c);

                if (!rtl && !ltr)
                {
                    current.Append(c);
                    continue;
                }

                bool runRtl = rtl;
                if (rtlRun == null)
                    rtlRun = runRtl;
                else if (runRtl != rtlRun.Value)
                {
                    AppendVisualRun(result, rtlRun.Value, current);
                    current.Clear();
                    rtlRun = runRtl;
                }

                current.Append(c);
            }

            if (current.Length > 0)
            {
                if (rtlRun == null)
                    result.Append(current);
                else
                    AppendVisualRun(result, rtlRun.Value, current);
            }

            return result.Length > 0 ? result.ToString() : ReverseString(line);
        }

        private static void AppendVisualRun(StringBuilder result, bool rtlRun, StringBuilder current)
        {
            string chunk = current.ToString();
            result.Append(rtlRun ? ReverseString(chunk) : chunk);
        }

        private static bool IsAsciiLtrChar(char c)
        {
            if (c > 127) return false;
            return char.IsLetterOrDigit(c) ||
                   c == ':' || c == '.' || c == ',' || c == ';' || c == '!' || c == '?' ||
                   c == '-' || c == '_' || c == '(' || c == ')' || c == '[' || c == ']' ||
                   c == '{' || c == '}' || c == '@' || c == '#' || c == '%' || c == '/' ||
                   c == '\\' || c == '|' || c == '\'' || c == '"';
        }

        private static string ReverseString(string text)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";
            char[] chars = text.ToCharArray();
            Array.Reverse(chars);
            return new string(chars);
        }

        private static string ReverseWordsOnly(string line)
        {
            if (string.IsNullOrWhiteSpace(line)) return line ?? "";

            int start = 0;
            while (start < line.Length && char.IsWhiteSpace(line[start])) start++;
            int end = line.Length;
            while (end > start && char.IsWhiteSpace(line[end - 1])) end--;
            if (start >= end) return line;

            string prefix = line.Substring(0, start);
            string suffix = line.Substring(end);
            string core = line.Substring(start, end - start);
            var words = core.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (words.Length < 2) return line;

            Array.Reverse(words);
            return prefix + string.Join(" ", words) + suffix;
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
