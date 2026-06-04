using System;
using System.Windows;
using System.Windows.Media;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public static class ThemeService
    {
        public static void ApplyTheme(ThemeMode mode, string accentColor, bool compactMode)
        {
            bool dark = mode == ThemeMode.Dark || (mode == ThemeMode.System && IsSystemDarkTheme());
            Color accent = ParseColor(accentColor, Color.FromRgb(37, 99, 235));

            if (dark)
                ApplyDarkTheme(accent);
            else
                ApplyLightTheme(accent);

            SetResource("PagePadding", compactMode ? new Thickness(12) : new Thickness(18));
            SetResource("CardPadding", compactMode ? new Thickness(12) : new Thickness(18));
            SetResource("ControlPadding", compactMode ? new Thickness(12, 7, 12, 7) : new Thickness(16, 9, 16, 9));
            SetResource("TightControlPadding", compactMode ? new Thickness(9, 5, 9, 5) : new Thickness(12, 7, 12, 7));
        }

        public static void ApplyLightTheme()
        {
            ApplyLightTheme(Color.FromRgb(37, 99, 235));
        }

        public static void ApplyDarkTheme()
        {
            ApplyDarkTheme(Color.FromRgb(59, 130, 246));
        }

        private static void ApplyLightTheme(Color accent)
        {
            SetBrush("Bg", "#F6F8FB");
            SetBrush("Surface", "#FFFFFF");
            SetBrush("SurfaceAlt", "#F8FAFC");
            SetBrush("Surface2", "#EEF4FF");
            SetBrush("CardHover", "#EDF4FF");
            SetBrush("Text", "#0F172A");
            SetBrush("Muted", "#64748B");
            SetBrush("Border", "#D7E0EE");
            SetBrush("CanvasBg", "#E8EEF7");
            SetBrush("InputBg", "#FFFFFF");
            SetBrush("Danger", "#DC2626");
            SetBrush("Success", "#16A34A");
            SetBrush("WarningBg", "#FEE2E2");
            SetBrush("ButtonDisabledBg", "#CBD5E1");
            SetBrush("ButtonDisabledText", "#64748B");
            SetBrush("SecondaryButtonBg", "#E2E8F0");
            SetBrush("SecondaryButtonHover", "#CBD5E1");
            SetBrush("SecondaryButtonPressed", "#94A3B8");
            SetBrush("SecondaryButtonText", "#0F172A");
            SetBrush("ToolbarButtonBg", "#EEF2FF");
            SetBrush("ToolbarButtonHover", "#DBEAFE");
            SetBrush("ToolbarButtonPressed", "#BFDBFE");
            SetBrush("ToolbarButtonText", "#1E3A8A");
            SetBrush("DangerHover", "#B91C1C");
            SetBrush("DangerPressed", "#991B1B");
            SetBrush("DangerDisabledBg", "#FCA5A5");
            SetBrush("DangerDisabledText", "#7F1D1D");
            SetAccentBrushes(accent, false);
        }

        private static void ApplyDarkTheme(Color accent)
        {
            SetBrush("Bg", "#0B1220");
            SetBrush("Surface", "#111827");
            SetBrush("SurfaceAlt", "#172033");
            SetBrush("Surface2", "#1E293B");
            SetBrush("CardHover", "#1F2937");
            SetBrush("Text", "#F8FAFC");
            SetBrush("Muted", "#94A3B8");
            SetBrush("Border", "#334155");
            SetBrush("CanvasBg", "#050A14");
            SetBrush("InputBg", "#0F172A");
            SetBrush("Danger", "#EF4444");
            SetBrush("Success", "#22C55E");
            SetBrush("WarningBg", "#3B1F1F");
            SetBrush("ButtonDisabledBg", "#334155");
            SetBrush("ButtonDisabledText", "#94A3B8");
            SetBrush("SecondaryButtonBg", "#1E293B");
            SetBrush("SecondaryButtonHover", "#334155");
            SetBrush("SecondaryButtonPressed", "#475569");
            SetBrush("SecondaryButtonText", "#F8FAFC");
            SetBrush("ToolbarButtonBg", "#172554");
            SetBrush("ToolbarButtonHover", "#1E3A8A");
            SetBrush("ToolbarButtonPressed", "#1D4ED8");
            SetBrush("ToolbarButtonText", "#DBEAFE");
            SetBrush("DangerHover", "#DC2626");
            SetBrush("DangerPressed", "#B91C1C");
            SetBrush("DangerDisabledBg", "#7F1D1D");
            SetBrush("DangerDisabledText", "#FCA5A5");
            SetAccentBrushes(accent, true);
        }

        private static void SetAccentBrushes(Color accent, bool dark)
        {
            SetBrush("Primary", accent);
            SetBrush("PrimaryDark", Shift(accent, dark ? -0.18 : -0.12));
            SetBrush("PrimaryPressed", Shift(accent, dark ? -0.28 : -0.22));
            SetBrush("PrimarySoft", Mix(accent, dark ? Color.FromRgb(17, 24, 39) : Colors.White, dark ? 0.72 : 0.82));
            SetBrush("Accent", accent);
        }

        private static bool IsSystemDarkTheme()
        {
            try
            {
                object value = Microsoft.Win32.Registry.GetValue(
                    @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                    "AppsUseLightTheme",
                    1);
                return value is int && (int)value == 0;
            }
            catch
            {
                return false;
            }
        }

        private static Color ParseColor(string value, Color fallback)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(value))
                    return (Color)ColorConverter.ConvertFromString(value);
            }
            catch
            {
            }

            return fallback;
        }

        private static void SetBrush(string key, string hex)
        {
            SetBrush(key, ParseColor(hex, Colors.Transparent));
        }

        private static void SetBrush(string key, Color color)
        {
            SetResource(key, new SolidColorBrush(color));
        }

        private static void SetResource(string key, object value)
        {
            if (Application.Current == null)
                return;

            if (Application.Current.Resources.Contains(key))
                Application.Current.Resources[key] = value;
            else
                Application.Current.Resources.Add(key, value);
        }

        private static Color Shift(Color color, double amount)
        {
            return Color.FromRgb(
                ShiftChannel(color.R, amount),
                ShiftChannel(color.G, amount),
                ShiftChannel(color.B, amount));
        }

        private static byte ShiftChannel(byte channel, double amount)
        {
            double value = amount < 0
                ? channel * (1.0 + amount)
                : channel + (255 - channel) * amount;
            return (byte)Math.Max(0, Math.Min(255, value));
        }

        private static Color Mix(Color source, Color target, double targetWeight)
        {
            double sourceWeight = 1.0 - targetWeight;
            return Color.FromRgb(
                (byte)(source.R * sourceWeight + target.R * targetWeight),
                (byte)(source.G * sourceWeight + target.G * targetWeight),
                (byte)(source.B * sourceWeight + target.B * targetWeight));
        }
    }
}
