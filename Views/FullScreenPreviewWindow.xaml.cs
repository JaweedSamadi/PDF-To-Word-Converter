using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Views
{
    public partial class FullScreenPreviewWindow : Window
    {
        private double _zoom = 1.0;
        private readonly IList<PdfPreviewPage> _pages;
        private readonly Action<int> _pageChanged;
        private int _currentPage;

        public FullScreenPreviewWindow(IList<PdfPreviewPage> pages, int currentPage, Action<int> pageChanged = null)
        {
            InitializeComponent();
            _pages = pages ?? new List<PdfPreviewPage>();
            _pageChanged = pageChanged;
            _currentPage = Math.Max(1, currentPage);
            PageList.ItemsSource = _pages;
            SetZoom(_zoom);
            UpdatePageInfo(_currentPage);

            Loaded += (s, e) =>
            {
                FitWidth();
                Dispatcher.BeginInvoke(new Action(() => ScrollToPage(_currentPage)), DispatcherPriority.Loaded);
            };
        }

        private void ScrollToPage(int page)
        {
            if (page < 1 || page > _pages.Count) return;
            PageList.UpdateLayout();
            var item = PageList.ItemContainerGenerator.ContainerFromIndex(page - 1) as FrameworkElement;
            item?.BringIntoView();
        }

        private void ZoomIn_Click(object sender, RoutedEventArgs e)  => SetZoom(Math.Min(4.0, _zoom + 0.15));
        private void ZoomOut_Click(object sender, RoutedEventArgs e) => SetZoom(Math.Max(0.2, _zoom - 0.15));
        private void FitWidth_Click(object sender, RoutedEventArgs e)
        {
            FitWidth();
        }

        private void FitWidth()
        {
            double avail = Scroller.ActualWidth - 80;
            if (avail <= 0) avail = 800;
            SetZoom(Math.Max(0.2, Math.Min(3.0, avail / 800.0)));
        }

        private void SetZoom(double z)
        {
            _zoom = z;
            ZoomText.Text = ((int)(z * 100)) + "%";
            ApplyZoomToAllItems();
        }

        private void ApplyZoomToAllItems()
        {
            // Walk the visual tree and update every ScaleTransform named "PageScale"
            ApplyZoomToPanel(PageList);
        }

        private void Scroller_Loaded(object sender, RoutedEventArgs e)
        {
            UpdateCurrentPageFromScroll();
        }

        private void Scroller_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            FitWidth();
            UpdateCurrentPageFromScroll();
        }

        private void Scroller_ScrollChanged(object sender, ScrollChangedEventArgs e)
        {
            UpdateCurrentPageFromScroll();
        }

        private void UpdateCurrentPageFromScroll()
        {
            if (_pages.Count == 0 || Scroller.ViewportHeight <= 0) return;

            PageList.UpdateLayout();
            double viewportCenter = Scroller.ViewportHeight / 2.0;
            int bestPage = _currentPage;
            double bestDistance = double.MaxValue;

            for (int i = 0; i < PageList.Items.Count; i++)
            {
                var container = PageList.ItemContainerGenerator.ContainerFromIndex(i) as FrameworkElement;
                if (container == null) continue;

                try
                {
                    GeneralTransform transform = container.TransformToAncestor(Scroller);
                    Rect bounds = transform.TransformBounds(new Rect(new Point(0, 0), container.RenderSize));
                    bool partlyVisible = bounds.Bottom >= 0 && bounds.Top <= Scroller.ViewportHeight;
                    if (!partlyVisible) continue;

                    double itemCenter = bounds.Top + bounds.Height / 2.0;
                    double distance = Math.Abs(itemCenter - viewportCenter);
                    if (distance < bestDistance)
                    {
                        bestDistance = distance;
                        bestPage = i + 1;
                    }
                }
                catch
                {
                    // Ignore layout races while pages are being measured.
                }
            }

            if (bestPage > 0 && bestPage != _currentPage)
            {
                _currentPage = bestPage;
                UpdatePageInfo(bestPage);
                _pageChanged?.Invoke(bestPage);
            }
        }

        private void UpdatePageInfo(int page)
        {
            PageInfoText.Text = _pages.Count > 0
                ? page + " / " + _pages.Count + " pages"
                : "No pages";
        }

        private void ApplyZoomToPanel(DependencyObject parent)
        {
            if (parent == null) return;
            int count = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < count; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is Image img)
                {
                    if (img.LayoutTransform is ScaleTransform st)
                    { st.ScaleX = _zoom; st.ScaleY = _zoom; }
                }
                ApplyZoomToPanel(child);
            }
        }

        private void Close_Click(object sender, RoutedEventArgs e) => Close();
    }
}
