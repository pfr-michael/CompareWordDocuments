using System;
using System.Globalization;
using System.Windows.Data;
using CompareWordDocuments.Models;

namespace CompareWordDocuments.Converters
{
    [ValueConversion(typeof(CompareStatus), typeof(string))]
    public sealed class CompareStatusToGlyphConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not CompareStatus status) return "?";
            return status switch
            {
                CompareStatus.Unknown => "?",
                CompareStatus.Exact => "=",
                CompareStatus.Equal => "=",
                CompareStatus.Different => "≠",
                CompareStatus.Directory => "",
                _ => ""
            };
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotSupportedException();
    }
}