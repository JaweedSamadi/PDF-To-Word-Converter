using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public static class AppSettingsManager
    {
        private const string AppFolderName = "PDF To Word Studio";
        private const string SettingsFileName = "appsettings.txt";

        public static string SettingsDirectory
        {
            get
            {
                string overrideDirectory = Environment.GetEnvironmentVariable("PDF_TO_WORD_SETTINGS_DIR");
                if (!string.IsNullOrWhiteSpace(overrideDirectory))
                    return overrideDirectory;
                string root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (string.IsNullOrWhiteSpace(root))
                    root = AppDomain.CurrentDomain.BaseDirectory;
                return Path.Combine(root, AppFolderName);
            }
        }

        public static string SettingsFilePath
        {
            get { return Path.Combine(SettingsDirectory, SettingsFileName); }
        }

        public static string DefaultLogFilePath
        {
            get { return Path.Combine(SettingsDirectory, "log.txt"); }
        }

        public static AppSettings Load()
        {
            var settings = new AppSettings();
            string path = File.Exists(SettingsFilePath)
                ? SettingsFilePath
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, SettingsFileName);

            if (!File.Exists(path))
            {
                Validate(settings);
                return settings;
            }

            try
            {
                ApplyLines(settings, File.ReadAllLines(path));
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Config read error: " + ex.Message);
            }

            Validate(settings);
            return settings;
        }

        public static void Save(AppSettings settings)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            Validate(settings);

            Directory.CreateDirectory(SettingsDirectory);
            File.WriteAllLines(SettingsFilePath, ToLines(settings));
        }

        public static void ApplyLines(AppSettings settings, IEnumerable<string> lines)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            if (lines == null) return;

            foreach (var line in lines)
            {
                if (string.IsNullOrWhiteSpace(line) || line.TrimStart().StartsWith("#", StringComparison.Ordinal))
                    continue;

                int idx = line.IndexOf('=');
                if (idx < 0) continue;

                string key = line.Substring(0, idx).Trim();
                string value = line.Substring(idx + 1).Trim();
                ApplyValue(settings, key, value);
            }
        }

        public static string[] ToLines(AppSettings settings)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            Validate(settings);
            return new[]
            {
                "# PDF To Word Studio settings",
                "# Stored in " + SettingsFilePath,
                "TesseractDataPath=" + settings.TesseractDataPath,
                "DefaultDocumentLanguage=" + settings.DefaultDocumentLanguage,
                "AutoDetectLanguage=" + settings.AutoDetectLanguage.ToString(CultureInfo.InvariantCulture),
                "UseSmartDetection=" + settings.UseSmartDetection.ToString(CultureInfo.InvariantCulture),
                "PreserveLayout=" + settings.PreserveLayout.ToString(CultureInfo.InvariantCulture),
                "UseHybridVisualLayer=" + settings.UseHybridVisualLayer.ToString(CultureInfo.InvariantCulture),
                "UseLocalAiLayout=" + settings.UseLocalAiLayout.ToString(CultureInfo.InvariantCulture),
                "RenderDpi=" + settings.RenderDpi.ToString(CultureInfo.InvariantCulture),
                "ForceRtl=" + settings.ForceRtl.ToString(CultureInfo.InvariantCulture),
                "PreservePageBreaks=" + settings.PreservePageBreaks.ToString(CultureInfo.InvariantCulture),
                "StrictRtlValidation=" + settings.StrictRtlValidation.ToString(CultureInfo.InvariantCulture),
                "DigitMode=" + settings.DigitMode,
                "DefaultConversionProfile=" + settings.DefaultConversionProfile,
                "DefaultConversionMode=" + settings.DefaultConversionMode,
                "ThemeMode=" + settings.ThemeMode,
                "LogFilePath=" + NormalizeLogPath(settings.LogFilePath),
                "LastOutputFolder=" + settings.LastOutputFolder,
                "EnableExperimentalTableReconstruction=" + settings.EnableExperimentalTableReconstruction.ToString(CultureInfo.InvariantCulture)
            };
        }

        public static string NormalizeLogPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path) ||
                string.Equals(path.Trim(), "log.txt", StringComparison.OrdinalIgnoreCase))
                return DefaultLogFilePath;

            try
            {
                return Path.IsPathRooted(path)
                    ? path
                    : Path.Combine(SettingsDirectory, path);
            }
            catch
            {
                return DefaultLogFilePath;
            }
        }

        private static void ApplyValue(AppSettings settings, string key, string value)
        {
            switch (key)
            {
                case "TesseractDataPath":
                case "TessdataPath":
                    settings.TesseractDataPath = value;
                    break;
                case "DefaultOcrLanguage":
                case "OcrLanguage":
                case "SelectedLanguage":
                    settings.DefaultDocumentLanguage = value;
                    settings.DefaultOcrLanguage = value;
                    break;
                case "DefaultDocumentLanguage":
                case "SelectedDocumentLanguage":
                case "DocumentLanguage":
                    settings.DefaultDocumentLanguage = value;
                    break;
                case "AutoDetectLanguage":
                    settings.AutoDetectLanguage = ParseBool(value, settings.AutoDetectLanguage);
                    break;
                case "UseSmartDetection":
                    settings.UseSmartDetection = ParseBool(value, settings.UseSmartDetection);
                    break;
                case "PreserveLayout":
                    settings.PreserveLayout = ParseBool(value, settings.PreserveLayout);
                    break;
                case "UseHybridVisualLayer":
                    settings.UseHybridVisualLayer = ParseBool(value, settings.UseHybridVisualLayer);
                    break;
                case "UseLocalAiLayout":
                    settings.UseLocalAiLayout = ParseBool(value, settings.UseLocalAiLayout);
                    break;
                case "RenderDpi":
                case "Dpi":
                    settings.RenderDpi = ParseInt(value, settings.RenderDpi);
                    break;
                case "ForceRtl":
                    settings.ForceRtl = ParseBool(value, settings.ForceRtl);
                    break;
                case "PreservePageBreaks":
                    settings.PreservePageBreaks = ParseBool(value, settings.PreservePageBreaks);
                    break;
                case "StrictRtlValidation":
                    settings.StrictRtlValidation = ParseBool(value, settings.StrictRtlValidation);
                    break;
                case "DigitMode":
                    settings.DigitMode = NormalizeDigitMode(value);
                    break;
                case "DefaultConversionProfile":
                    settings.DefaultConversionProfile = value;
                    break;
                case "DefaultConversionMode":
                    settings.DefaultConversionMode = value;
                    break;
                case "ThemeMode":
                case "Theme":
                    settings.ThemeMode = value;
                    break;
                case "LogFilePath":
                    settings.LogFilePath = value;
                    break;
                case "LastOutputFolder":
                case "OutputFolder":
                    settings.LastOutputFolder = value;
                    break;
                case "EnableExperimentalTableReconstruction":
                    settings.EnableExperimentalTableReconstruction = ParseBool(value, settings.EnableExperimentalTableReconstruction);
                    break;
            }
        }

        private static void Validate(AppSettings settings)
        {
            if (settings == null) return;
            if (string.IsNullOrWhiteSpace(settings.TesseractDataPath))
                settings.TesseractDataPath = @"C:\Program Files\Tesseract-OCR\tessdata";
            if (settings.RenderDpi < 150 || settings.RenderDpi > 400)
                settings.RenderDpi = 300;
            if (string.IsNullOrWhiteSpace(settings.DefaultOcrLanguage))
                settings.DefaultOcrLanguage = OcrLanguageMapper.AutoDetect;
            if (string.IsNullOrWhiteSpace(settings.DefaultDocumentLanguage))
                settings.DefaultDocumentLanguage = settings.DefaultOcrLanguage;
            settings.DefaultDocumentLanguage = NormalizeDocumentLanguage(settings.DefaultDocumentLanguage);
            if (string.IsNullOrWhiteSpace(settings.DefaultConversionProfile))
                settings.DefaultConversionProfile = "AutoDetect";
            if (string.IsNullOrWhiteSpace(settings.DefaultConversionMode))
                settings.DefaultConversionMode = ConversionMode.AutoSmart.ToString();
            if (string.IsNullOrWhiteSpace(settings.ThemeMode))
                settings.ThemeMode = ThemeMode.Light.ToString();
            settings.DigitMode = NormalizeDigitMode(settings.DigitMode);
            settings.LogFilePath = NormalizeLogPath(settings.LogFilePath);
        }

        private static bool ParseBool(string value, bool fallback)
        {
            bool parsed;
            return bool.TryParse(value, out parsed) ? parsed : fallback;
        }

        private static int ParseInt(string value, int fallback)
        {
            int parsed;
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) ? parsed : fallback;
        }

        private static string NormalizeDigitMode(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return "Preserve digits";
            string normalized = value.Trim().ToLowerInvariant();
            if (normalized.Contains("english")) return "Convert to English digits";
            if (normalized.Contains("persian")) return "Convert to Persian digits";
            if (normalized.Contains("arabic")) return "Convert to Arabic-Indic digits";
            return "Preserve digits";
        }

        private static string NormalizeDocumentLanguage(string value)
        {
            string normalized = OcrLanguageMapper.NormalizeDisplayLanguage(value);
            if (normalized == OcrLanguageMapper.Arabic || normalized == OcrLanguageMapper.ArabicEnglish)
                return OcrLanguageMapper.PersianDariPashtoEnglish;
            return normalized;
        }
    }
}
