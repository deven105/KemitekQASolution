using System;
using System.IO;
using System.Reflection;
using log4net;
using log4net.Config;
using WeyuModels;

namespace WeyuCore_H5
{
    /// <summary>
    /// 提供泛型的日誌記錄功能，支援 log4net 並可選擇性輸出到自定義的日誌輸出介面。
    /// </summary>
    /// <typeparam name="T">日誌記錄器的類型，用於區分不同的記錄來源。</typeparam>
    public static class WeyuLogger<T>
    {
        private static readonly ILog _logger;
        private static ILogOutput _logOutput;

        /// <summary>
        /// 靜態建構函式，初始化 log4net 並確保日誌目錄存在。
        /// </summary>
        static WeyuLogger()
        {
            try
            {
                // 初始化 log4net
                var logRepository = LogManager.GetRepository(Assembly.GetEntryAssembly());
                XmlConfigurator.Configure(logRepository, new FileInfo("log4net.config"));

                // 確保 logs 目錄存在
                string logDirectory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "logs");
                if (!Directory.Exists(logDirectory))
                {
                    Directory.CreateDirectory(logDirectory);
                }

                _logger = LogManager.GetLogger(typeof(T));
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Log 初始化失敗: {ex.Message}");
            }
        }

        /// <summary>
        /// 設定自定義的日誌輸出介面。
        /// </summary>
        /// <param name="logOutput">實作 <see cref="ILogOutput"/> 的日誌輸出介面。</param>
        public static void SetLogOutput(ILogOutput logOutput)
        {
            _logOutput = logOutput;
        }

        /// <summary>
        /// 寫入日誌訊息到自定義的日誌輸出介面。
        /// </summary>
        /// <param name="message">要寫入的日誌訊息。</param>
        private static void WriteLog(string message)
        {
            _logOutput?.Write(message);
        }

        /// <summary>
        /// 記錄資訊級別的日誌訊息。
        /// </summary>
        /// <param name="message">要記錄的訊息。</param>
        public static void Info(string message)
        {
            _logger?.Info(message);
            WriteLog(message);
        }

        /// <summary>
        /// 記錄錯誤級別的日誌訊息，並可選擇性包含例外資訊。
        /// </summary>
        /// <param name="message">要記錄的訊息。</param>
        /// <param name="ex">可選的例外物件，包含詳細的錯誤資訊。</param>
        public static void Error(string message, Exception ex = null)
        {
            if (ex != null)
            {
                message = $"{message}\n{ex.StackTrace}";
            }
            string separator = new string('-', 100);
            message = $"{message}\n{separator}";
            _logger?.Error(message, ex);
            WriteLog(message);
        }

        /// <summary>
        /// 記錄警告級別的日誌訊息。
        /// </summary>
        /// <param name="message">要記錄的訊息。</param>
        public static void Warn(string message)
        {
            _logger?.Warn(message);
            WriteLog(message);
        }

        /// <summary>
        /// 記錄除錯級別的日誌訊息。
        /// </summary>
        /// <param name="message">要記錄的訊息。</param>
        public static void Debug(string message)
        {
            _logger?.Debug(message);
            WriteLog(message);
        }
    }
}
