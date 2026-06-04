using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using PdfToWordConverter.ViewModels;

namespace PdfToWordConverter.Views
{
    public partial class MainWindow : Window
    {
        private MainViewModel VM => DataContext as MainViewModel;
        private bool _syncingScroll;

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
                        ScrollToPage(ReaderPagesControl, ReaderScroll, page);
                        ScrollToPage(ConvertPagesControl, ConvertScroll, page);
                    }
                    finally
                    {
                        _syncingScroll = false;
                    }
                };
            }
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

        private void ReaderScroll_Loaded(object sender, RoutedEventArgs e)
        {
            ApplyFitIfPossible(ReaderScroll);
        }

        private void ReaderScroll_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            ApplyFitIfPossible(ReaderScroll);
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

        private void ReaderScroll_ScrollChanged(object sender, ScrollChangedEventArgs e)
        {
            UpdateCurrentPageFromScroll(ReaderPagesControl, ReaderScroll);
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

        // Full-screen preview: pass current pages + page number
        private void OpenFullScreen_Click(object sender, RoutedEventArgs e)
        {
            if (VM == null || VM.ReaderPages.Count == 0) return;
            var win = new FullScreenPreviewWindow(VM.ReaderPages.ToList(), VM.CurrentPage, page => VM.CurrentPage = page);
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
