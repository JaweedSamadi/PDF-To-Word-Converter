using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;

namespace PdfToWordConverter.Helpers
{
    public class StatusBrushConverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => value is bool b && b ? Brushes.Firebrick : Brushes.SlateGray;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => DependencyProperty.UnsetValue;
    }


    public class BoolToFlowDirectionConverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => value is bool b && b ? FlowDirection.RightToLeft : FlowDirection.LeftToRight;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => value is FlowDirection f && f == FlowDirection.RightToLeft;
    }

    /// <summary>bool → Visibility (true = Visible)</summary>
    public class BoolToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => value is bool b && b ? Visibility.Visible : Visibility.Collapsed;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => value is Visibility v && v == Visibility.Visible;
    }

    /// <summary>bool → Visibility (true = Collapsed)</summary>
    public class InverseBoolToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => value is bool b && b ? Visibility.Collapsed : Visibility.Visible;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => value is Visibility v && v == Visibility.Collapsed;
    }

    /// <summary>bool → bool (inverted)</summary>
    public class BoolInverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => value is bool b && !b;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => value is bool b && !b;
    }

    /// <summary>string → Visibility (empty/null = Collapsed)</summary>
    public class StringToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type t, object p, CultureInfo c)
            => string.IsNullOrWhiteSpace(value as string)
                ? Visibility.Collapsed : Visibility.Visible;

        public object ConvertBack(object value, Type t, object p, CultureInfo c)
            => DependencyProperty.UnsetValue;
    }

    /// <summary>double progress → width (for animated bar)</summary>
    public class ProgressToWidthConverter : IMultiValueConverter
    {
        public object Convert(object[] values, Type t, object p, CultureInfo c)
        {
            if (values.Length < 2) return 0d;
            if (values[0] is double progress && values[1] is double totalWidth)
                return totalWidth * progress / 100.0;
            return 0d;
        }

        public object[] ConvertBack(object value, Type[] types, object p, CultureInfo c)
            => throw new NotImplementedException();
    }
}
