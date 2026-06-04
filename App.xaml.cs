using System.Windows;
using PdfToWordConverter.Models;
using PdfToWordConverter.Services;

namespace PdfToWordConverter
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);
            var settings = AppSettingsManager.Load();
            LoggingService.Configure(settings.LogFilePath);
            ThemeMode mode;
            if (!System.Enum.TryParse(settings.ThemeMode, true, out mode))
                mode = ThemeMode.Light;
            ThemeService.ApplyTheme(mode, "#2563EB", false);
            LoggingService.Info("Application started.");

            // Global WPF exception handler
            DispatcherUnhandledException += (s, ex) =>
            {
                LoggingService.Error("Unhandled UI exception", ex.Exception);
                MessageBox.Show(
                    "An unexpected error occurred. Details were written to log.txt.",
                    "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                ex.Handled = true;
            };
        }

        protected override void OnExit(ExitEventArgs e)
        {
            LoggingService.Info("Application exited.");
            base.OnExit(e);
        }
    }
}
