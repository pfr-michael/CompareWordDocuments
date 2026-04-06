using System;
using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;
using CompareWordDocuments.Models;

namespace CompareWordDocuments.Converters
{
    [ValueConversion(typeof(CompareStatus), typeof(Brush))]
    public sealed class CompareStatusToBrushConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not CompareStatus status) return Brushes.Gray;
            return status switch
            {
                CompareStatus.None => Brushes.White,
                CompareStatus.Unknown => Brushes.Gray,
                CompareStatus.Exact => Brushes.Green,
                CompareStatus.Equal => Brushes.DodgerBlue,
                CompareStatus.Different => Brushes.Red,
                CompareStatus.Directory => Brushes.White,
                _ => Brushes.Gray
            };
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotSupportedException();
    }
}