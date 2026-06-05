using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCService
{
    /// <summary>
    /// 表示一個日誌詳細資訊的類別。
    /// </summary>
    public class LogDetail
    {
        /// <summary>
        /// 獲取當前的時間，格式為 "HH:mm:ss"。
        /// </summary>
        public string Time => DateTime.Now.ToString("HH:mm:ss");

        /// <summary>
        /// 獲取或設定日誌的訊息內容。
        /// </summary>
        public string Message { get; set; }

        /// <summary>
        /// 獲取或設定日誌的類型。
        /// </summary>
        public LogType Type { get; set; }
    }

    /// <summary>
    /// 定義日誌的類型。
    /// </summary>
    public enum LogType
    {
        /// <summary>
        /// 資訊類型的日誌。
        /// </summary>
        Info,

        /// <summary>
        /// 開啟操作的日誌。
        /// </summary>
        Open,

        /// <summary>
        /// 關閉操作的日誌。
        /// </summary>
        Close,

        /// <summary>
        /// 警告類型的日誌。
        /// </summary>
        Warn,

        /// <summary>
        /// 錯誤類型的日誌。
        /// </summary>
        Error
    }

}
