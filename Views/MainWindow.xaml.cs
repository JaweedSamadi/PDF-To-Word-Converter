using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Web.WebView2.Core;
using PdfToWordConverter.Services;
using PdfToWordConverter.ViewModels;

namespace PdfToWordConverter.Views
{
    public partial class MainWindow : Window
    {
        private MainViewModel VM => DataContext as MainViewModel;
        private bool _syncingScroll;
        private string _lastReaderNavigationUri = "";

        public MainWindow()
        {
            InitializeComponent();

            if (VM != null)
            {
                VM.ScrollToPageRequested += page =>
                {
                    if (_syncingScroll) return;

                    _syncingScroll = true;
                    try
                    {
                        ScrollToPage(ConvertPagesControl, ConvertScroll, page);
                    }
                    finally
                    {
                        _syncingScroll = false;
                    }
                };

                VM.ReaderPageNavigationRequested += (page, uri) =>
                {
                    _ = NavigateReaderToUriAsync(page, uri);
                };
            }

            Loaded += (s, e) =>
            {
                if (VM != null && VM.HasFile)
                    VM.NavigateReaderToPage(VM.SelectedReaderPageNumber);
            };
        }

        private static void ScrollToPage(ItemsControl ctrl, ScrollViewer sv, int page)
        {
            if (ctrl == null || sv == null || page < 1) return;

            int index = -1;
            for (int i = 0; i < ctrl.Items.Count; i++)
            {
                var preview = ctrl.Items[i] as PdfToWordConverter.Models.PdfPreviewPage;
                if (preview != null && preview.PageNumber == page)
                {
                    index = i;
                    break;
                }
            }
            if (index < 0) return;

            var el = ctrl.ItemContainerGenerator.ContainerFromIndex(index) as FrameworkElement;
            if (el == null)
            {
                return;
            }

            el.BringIntoView();
        }

        private void ConvertScroll_Loaded(object sender, RoutedEventArgs e)
        {
            ApplyFitIfPossible(ConvertScroll);
        }

        private void ConvertScroll_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            ApplyFitIfPossible(ConvertScroll);
        }

        private void ApplyFitIfPossible(ScrollViewer scrollViewer)
        {
            if (VM == null || scrollViewer == null || scrollViewer.ActualWidth <= 0) return;

            // Reader opens in fit-width mode by default.
            VM.FitPageCommand?.Execute(scrollViewer.ActualWidth);
        }

        private void ConvertScroll_ScrollChanged(object sender, ScrollChangedEventArgs e)
        {
            UpdateCurrentPageFromScroll(ConvertPagesControl, ConvertScroll);
        }

        private void UpdateCurrentPageFromScroll(ItemsControl ctrl, ScrollViewer sv)
        {
            if (VM == null || ctrl == null || sv == null || _syncingScroll) return;
            if (ctrl.Items.Count == 0 || sv.ViewportHeight <= 0) return;

            double viewportCenter = sv.ViewportHeight / 2.0;
            int bestPage = VM.CurrentPage;
            double bestDistance = double.MaxValue;

            for (int i = 0; i < ctrl.Items.Count; i++)
            {
                var container = ctrl.ItemContainerGenerator.ContainerFromIndex(i) as FrameworkElement;
                if (container == null) continue;

                try
                {
                    GeneralTransform transform = container.TransformToAncestor(sv);
                    Rect bounds = transform.TransformBounds(new Rect(new Point(0, 0), container.RenderSize));
                    double itemCenter = bounds.Top + bounds.Height / 2.0;
                    double distance = Math.Abs(itemCenter - viewportCenter);

                    // Prefer pages that are at least partly visible.
                    bool partlyVisible = bounds.Bottom >= 0 && bounds.Top <= sv.ViewportHeight;
                    if (partlyVisible && distance < bestDistance)
                    {
                        bestDistance = distance;
                        var preview = ctrl.Items[i] as PdfToWordConverter.Models.PdfPreviewPage;
                        bestPage = preview != null ? preview.PageNumber : i + 1;
                    }
                }
                catch
                {
                    // Ignore visual tree race conditions during virtualization/layout updates.
                }
            }

            if (bestPage > 0 && bestPage != VM.CurrentPage)
                VM.CurrentPage = bestPage;
        }

        private async System.Threading.Tasks.Task NavigateReaderToUriAsync(int pageNumber, string uri)
        {
            if (ReaderWebView == null || string.IsNullOrWhiteSpace(uri))
            {
                ShowReaderMessage("Open a local PDF to use the selectable Reader.");
                return;
            }

            try
            {
                await ReaderWebView.EnsureCoreWebView2Async();
                ReaderWebViewMessage.Visibility = Visibility.Collapsed;
                ReaderWebView.Visibility = Visibility.Visible;

                LoggingService.Info("Reader WebView navigating: page " + pageNumber + ", uri " + uri);
                if (IsSamePdfDifferentPage(_lastReaderNavigationUri, uri))
                {
                    ReaderWebView.CoreWebView2.Navigate("about:blank");
                    await System.Threading.Tasks.Task.Delay(75);
                }

                ReaderWebView.CoreWebView2.Navigate(uri);
                _lastReaderNavigationUri = uri;
            }
            catch (WebView2RuntimeNotFoundException)
            {
                ShowReaderMessage("WebView2 Runtime is required for the selectable PDF Reader. Please install Microsoft Edge WebView2 Runtime and reopen this PDF.");
            }
            catch (Exception ex)
            {
                ShowReaderMessage("The selectable PDF Reader could not be opened. WebView2 Runtime may need repair or installation. " + ex.Message);
            }
        }

        private void ShowReaderMessage(string message)
        {
            if (ReaderWebViewMessageText != null)
                ReaderWebViewMessageText.Text = message;
            if (ReaderWebViewMessage != null)
                ReaderWebViewMessage.Visibility = Visibility.Visible;
            if (ReaderWebView != null)
                ReaderWebView.Visibility = Visibility.Collapsed;
        }

        private static bool IsSamePdfDifferentPage(string previousUri, string nextUri)
        {
            if (string.IsNullOrWhiteSpace(previousUri) || string.IsNullOrWhiteSpace(nextUri))
                return false;

            return string.Equals(RemoveFragment(previousUri), RemoveFragment(nextUri), StringComparison.OrdinalIgnoreCase)
                && !string.Equals(previousUri, nextUri, StringComparison.OrdinalIgnoreCase);
        }

        private static string RemoveFragment(string uri)
        {
            int index = uri.IndexOf('#');
            return index >= 0 ? uri.Substring(0, index) : uri;
        }

        // Full-screen preview: pass current pages + page number
        private void OpenFullScreen_Click(object sender, RoutedEventArgs e)
        {
            if (VM == null || VM.ReaderPages.Count == 0) return;
            var win = new FullScreenPreviewWindow(VM.ReaderPages.ToList(), VM.SelectedReaderPageNumber, page => VM.NavigateReaderToPage(page));
            win.ShowDialog();
        }

        // Drag-and-drop
        private void Window_Drop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0)
                    VM?.LoadFile(files[0]);
            }
        }

        private void Window_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop)
                ? DragDropEffects.Copy
                : DragDropEffects.None;
            e.Handled = true;
        }
    }
}
