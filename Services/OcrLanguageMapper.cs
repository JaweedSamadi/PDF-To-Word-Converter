using System;
using System.Collections.Generic;
using System.Linq;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public static class OcrLanguageMapper
    {
        public const string AutoDetect = "Auto Detect";
        public const string English = "English";
        public const string PersianDari = "Dari / Persian";
        public const string Pashto = "Pashto";
        public const string PersianDariPashto = "Persian/Dari + Pashto";
        public const string PersianDariPashtoEnglish = "Dari + Pashto + English";
        public const string Arabic = "Arabic";
        public const string ArabicEnglish = "Arabic + English";

        public static readonly string[] DisplayLanguages =
        {
            AutoDetect,
            English,
            PersianDari,
            Pashto,
            PersianDariPashtoEnglish
        };

        public static string NormalizeDisplayLanguage(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return PersianDariPashtoEnglish;
            string v = Normalize(value);
            if (v.Contains("auto")) return AutoDetect;
            var tokens = v.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Contains("ara") || v.Contains("arabic"))
                return v.Contains("eng") || v.Contains("english") ? ArabicEnglish : Arabic;

            bool hasPersian = v.Contains("fas") || v.Contains("dari") || v.Contains("persian") || v.Contains("farsi");
            bool hasPashto = v.Contains("pus") || v.Contains("pashto");
            bool hasEnglish = v.Contains("eng") || v.Contains("english");

            // Prefer combined-language labels before falling back to single-language matches
            if (hasPersian && hasPashto && hasEnglish) return PersianDariPashtoEnglish;
            if (hasPersian && hasPashto) return PersianDariPashto;
            if (hasPersian) return PersianDari;
            if (hasPashto) return Pashto;
            if (hasEnglish) return English;

            // Default to the combined DPR profile as a safe fallback
            return PersianDariPashtoEnglish;
        }

        public static string GetTesseractLanguage(ConversionProfileMode profile, string selectedLanguage, bool forceDariPashto)
        {
            if (forceDariPashto) return "fas+pus+eng";

            switch (profile)
            {
                case ConversionProfileMode.English:
                    return "eng";
                case ConversionProfileMode.Dari:
                case ConversionProfileMode.Persian:
                    return "fas+eng";
                case ConversionProfileMode.Pashto:
                    return "pus+fas+eng";
                case ConversionProfileMode.Arabic:
                    return "ara+eng";
            }

            string language = NormalizeDisplayLanguage(selectedLanguage);
            if (language == English) return "eng";
            if (language == PersianDari) return "fas+eng";
            if (language == Pashto) return "pus+fas+eng";
            if (language == PersianDariPashto) return "fas+pus";
            if (language == Arabic) return "ara";
            if (language == ArabicEnglish) return "ara+eng";
            return "fas+pus+eng";
        }

        public static string GetPaddleLanguage(ConversionProfileMode profile, string selectedLanguage)
        {
            switch (profile)
            {
                case ConversionProfileMode.Dari:
                case ConversionProfileMode.Persian:
                case ConversionProfileMode.Pashto:
                case ConversionProfileMode.Arabic:
                    return "arabic";
                case ConversionProfileMode.English:
                    return "en";
            }

            string language = NormalizeDisplayLanguage(selectedLanguage);
            return language == English ? "en" : "arabic";
        }

        public static RtlLanguage GetRtlLanguage(ConversionProfileMode profile, string selectedLanguage)
        {
            switch (profile)
            {
                case ConversionProfileMode.English:
                    return RtlLanguage.English;
                case ConversionProfileMode.Dari:
                case ConversionProfileMode.Persian:
                    return RtlLanguage.PersianDari;
                case ConversionProfileMode.Pashto:
                    return RtlLanguage.Pashto;
                case ConversionProfileMode.Arabic:
                    return RtlLanguage.Arabic;
            }

            string language = NormalizeDisplayLanguage(selectedLanguage);
            if (language == English) return RtlLanguage.English;
            if (language == PersianDari) return RtlLanguage.PersianDari;
            if (language == Pashto) return RtlLanguage.Pashto;
            if (language == Arabic || language == ArabicEnglish) return RtlLanguage.Arabic;
            return RtlLanguage.MixedRtl;
        }

        public static IList<string> SplitTesseractCodes(string language)
        {
            return (language ?? "")
                .Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim())
                .Where(x => x.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        public static string DescribeMissingTessdata(IEnumerable<string> missing, string tessDataPath)
        {
            var list = missing == null ? new List<string>() : missing.ToList();
            if (list.Count == 0) return "";

            var messages = new List<string>();
            foreach (var file in list)
            {
                if (string.Equals(file, "eng.traineddata", StringComparison.OrdinalIgnoreCase))
                    messages.Add("English OCR requires eng.traineddata in the tessdata folder.");
                else if (string.Equals(file, "fas.traineddata", StringComparison.OrdinalIgnoreCase))
                    messages.Add("Dari/Persian OCR requires fas.traineddata in the tessdata folder.");
                else if (string.Equals(file, "pus.traineddata", StringComparison.OrdinalIgnoreCase))
                    messages.Add("Pashto OCR requires pus.traineddata in the tessdata folder.");
                else
                    messages.Add("OCR requires " + file + " in the tessdata folder.");
            }

            return string.Join(" ", messages) + " Tessdata folder: " + tessDataPath;
        }

        private static string Normalize(string value)
        {
            return new string((value ?? "")
                    .ToLowerInvariant()
                    .Select(c => char.IsLetterOrDigit(c) ? c : ' ')
                    .ToArray())
                .Trim();
        }
    }
}
