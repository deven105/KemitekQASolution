using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuModels
{
    /// <summary>
    /// 定義一個介面，用於輸出日誌訊息。
    /// </summary>
    public interface ILogOutput
    {
        /// <summary>
        /// 寫入一條日誌訊息。
        /// </summary>
        /// <param name="message">要寫入的日誌訊息。</param>
        void Write(string message);
    }

}
