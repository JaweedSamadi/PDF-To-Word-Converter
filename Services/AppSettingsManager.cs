using System;
using System.IO;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public static class AppSettingsManager
    {
        private static readonly string _file = "appsettings.txt";

        public static AppSettings Load()
        {
            var s = new AppSettings();
            if (!File.Exists(_file)) return s;
            try
            {
                foreach (var line in File.ReadAllLines(_file))
                {
                    if (string.IsNullOrWhiteSpace(line) || line.StartsWith("#")) continue;
                    int idx = line.IndexOf('=');
                    if (idx < 0) continue;
                    string k = line.Substring(0, idx).Trim();
                    string v = line.Substring(idx + 1).Trim();
                    switch (k)
                    {
                        case "TesseractDataPath":   s.TesseractDataPath  = v; break;
                        case "DefaultOcrLanguage":  s.DefaultOcrLanguage = v; break;
                        case "AutoDetectLanguage":
                            bool b; if (bool.TryParse(v, out b)) s.AutoDetectLanguage = b; break;
                        case "UseSmartDetection":
                            bool usd; if (bool.TryParse(v, out usd)) s.UseSmartDetection = usd; break;
                        case "PreserveLayout":
                            bool pl; if (bool.TryParse(v, out pl)) s.PreserveLayout = pl; break;
                        case "UseHybridVisualLayer":
                            bool uh; if (bool.TryParse(v, out uh)) s.UseHybridVisualLayer = uh; break;
                        case "UseLocalAiLayout":
                            bool ul; if (bool.TryParse(v, out ul)) s.UseLocalAiLayout = ul; break;
                        case "RenderDpi":
                            int d; if (int.TryParse(v, out d)) s.RenderDpi = d; break;
                        case "ForceRtl":
                            bool fr; if (bool.TryParse(v, out fr)) s.ForceRtl = fr; break;
                        case "PreservePageBreaks":
                            bool ppb; if (bool.TryParse(v, out ppb)) s.PreservePageBreaks = ppb; break;
                        case "DigitMode":           s.DigitMode = v; break;
                        case "DefaultConversionProfile": s.DefaultConversionProfile = v; break;
                        case "DefaultConversionMode": s.DefaultConversionMode = v; break;
                        case "ThemeMode":           s.ThemeMode = v; break;
                        case "LogFilePath":         s.LogFilePath        = v; break;
                        case "LastOutputFolder":    s.LastOutputFolder   = v; break;
                    }
                }
            }
            catch (Exception ex) { LoggingService.Warning("Config read error: " + ex.Message); }
            return s;
        }

        public static void Save(AppSettings s)
        {
            try
            {
                File.WriteAllLines(_file, new[]
                {
                    "# PDF to Word Converter Settings",
                    "TesseractDataPath="  + s.TesseractDataPath,
                    "DefaultOcrLanguage=" + s.DefaultOcrLanguage,
                    "AutoDetectLanguage=" + s.AutoDetectLanguage,
                    "UseSmartDetection=" + s.UseSmartDetection,
                    "PreserveLayout=" + s.PreserveLayout,
                    "UseHybridVisualLayer=" + s.UseHybridVisualLayer,
                    "UseLocalAiLayout=" + s.UseLocalAiLayout,
                    "RenderDpi="         + s.RenderDpi,
                    "ForceRtl="          + s.ForceRtl,
                    "PreservePageBreaks=" + s.PreservePageBreaks,
                    "DigitMode="         + s.DigitMode,
                    "DefaultConversionProfile=" + s.DefaultConversionProfile,
                    "DefaultConversionMode=" + s.DefaultConversionMode,
                    "ThemeMode="         + s.ThemeMode,
                    "LogFilePath="       + s.LogFilePath,
                    "LastOutputFolder="  + s.LastOutputFolder
                });
            }
            catch (Exception ex) { LoggingService.Warning("Config save error: " + ex.Message); }
        }
    }
}
