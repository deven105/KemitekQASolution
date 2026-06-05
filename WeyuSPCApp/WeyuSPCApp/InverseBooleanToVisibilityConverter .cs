using System;
using System.Configuration;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;
using WeyuSPCService;

namespace WeyuSPCApp
{
    // 將布林值轉換為顏色的轉換器
    public class BoolToColorConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            bool isRunning = (bool)value;
            return isRunning ? Brushes.Green : Brushes.Yellow;
        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    // 將布林值轉換為狀態文字的轉換器
    public class RunningStatusConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            // 從設定檔中取得 SPCUploadTime，預設為 30 分鐘
            double uploadIntervalMin = double.TryParse(ConfigurationManager.AppSettings["SPCUploadTime"], out double result) ? result : 30;

            bool isRunning = (bool)value;
            string callerId = parameter as string;
            if ( callerId=="SPC Uploader")
            {
                return isRunning ? "執行中" : $"閒置中 ，下次執行於 {DateTime.Now.AddMinutes(uploadIntervalMin)}";
            }
            else
                return isRunning ? "執行中" : $"監聽中";


        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    // 將布林值轉換為可見性的轉換器
    public class BoolToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            bool visible = (bool)value;
            return visible ? Visibility.Visible : Visibility.Collapsed;
        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    // 將日誌類型轉換為顏色的轉換器
    public class LogTypeToColorConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            if (value == null) return Brushes.White;
            
            LogType logType = (LogType)value;
            switch (logType)
            {
                case LogType.Error:
                    return Brushes.Red;
                case LogType.Warn:
                    return Brushes.Orange;
                case LogType.Info:
                    return Brushes.Blue;
                case LogType.Open:
                    return Brushes.LightGreen;
                case LogType.Close:
                    return Brushes.LightBlue;
                default:
                    return Brushes.Black;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
