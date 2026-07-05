using System;
using System.Threading.Tasks;
using System.Windows;
using PdfToWordConverter.Models;
using PdfToWordConverter.Services;

namespace PdfToWordConverter
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            RegisterGlobalExceptionHandlers();

            var settings = AppSettingsManager.Load();
            LoggingService.Configure(settings.LogFilePath);
            LoggingService.Info("Application starting.");

            base.OnStartup(e);

            ThemeMode mode;
            if (!Enum.TryParse(settings.ThemeMode, true, out mode))
                mode = ThemeMode.Light;

            ThemeService.ApplyTheme(mode, "#2563EB", false);
            LoggingService.Info("Application started.");
        }

        protected override void OnExit(ExitEventArgs e)
        {
            LoggingService.Info("Application exited.");
            base.OnExit(e);
        }

        private void RegisterGlobalExceptionHandlers()
        {
            DispatcherUnhandledException += (s, ex) =>
            {
                LoggingService.Error("Unhandled UI exception", ex.Exception);
                MessageBox.Show(
                    "An unexpected error occurred. Details were written to:\n" + LoggingService.CurrentPath,
                    "Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                ex.Handled = true;
            };

            AppDomain.CurrentDomain.UnhandledException += (s, ex) =>
            {
                var exception = ex.ExceptionObject as Exception;
                LoggingService.Error("Unhandled application exception", exception);
            };

            TaskScheduler.UnobservedTaskException += (s, ex) =>
            {
                LoggingService.Error("Unobserved background task exception", ex.Exception);
                ex.SetObserved();
            };
        }
    }
}
