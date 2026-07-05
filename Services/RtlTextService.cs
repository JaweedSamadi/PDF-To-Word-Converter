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
                .Replace("\u0640", "")
                .Replace("\u200D", "");

            RtlLanguage resolved = ResolveLanguage(fixedText, language);
            if (resolved == RtlLanguage.PersianDari ||
                resolved == RtlLanguage.Pashto ||
                resolved == RtlLanguage.MixedRtl ||
                resolved == RtlLanguage.MixedEnglishRtl)
            {
                fixedText = fixedText
                    .Replace('\u064A', '\u06CC')
                    .Replace('\u0649', '\u06CC')
                    .Replace('\u0643', '\u06A9');
            }
            else if (resolved == RtlLanguage.Arabic)
            {
                fixedText = fixedText
                    .Replace('\u06CC', '\u064A')
                    .Replace('\u06A9', '\u0643');
            }

            return fixedText;
        }

        public static string NormalizeExtractedText(string text, RtlLanguage language, DigitMode digitMode)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";
            string normalized = FixCommonOcrMistakes(text, language);
            return NormalizeDigits(normalized, digitMode);
        }

        public static string NormalizeForExport(string text, RtlLanguage language, DigitMode digitMode)
        {
            return NormalizeExtractedText(text, language, digitMode);
        }

        public static int CountLikelyReversedRtlLines(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;
            var validator = new NativeTextQualityValidator();
            int count = 0;
            foreach (string raw in Regex.Split(text, "\r\n|\n|\r"))
            {
                string line = string.IsNullOrWhiteSpace(raw) ? "" : raw.Trim();
                if (line.Length == 0 || !IsDominantRtl(line)) continue;
                if (validator.Evaluate(line).NeedsRepair) count++;
            }
            return count;
        }

        public static bool ContainsLikelyReversedRtlText(string text)
        {
            return CountLikelyReversedRtlLines(text) > 0;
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
