using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Web.UI.WebControls;

namespace WeyuModels
{
    /// <summary>
    /// 實作 ILogOutput 介面的類別，用於將訊息輸出到主控台。
    /// </summary>
    public class ConsoleLogOutput : ILogOutput
    {
        /// <summary>
        /// 將訊息寫入主控台。
        /// </summary>
        /// <param name="message">要寫入的訊息。</param>
        public void Write(string message)
        {
            Console.WriteLine(message);
        }
    }

    /// <summary>
    /// 實作 ILogOutput 介面的類別，用於將訊息輸出到 TextBox 控制項。
    /// </summary>
    public class TextBoxLogOutput : ILogOutput
    {
        private readonly TextBox _textBox;

        /// <summary>
        /// 初始化 TextBoxLogOutput 類別的新執行個體。
        /// </summary>
        /// <param name="textBox">用於顯示訊息的 TextBox 控制項。</param>
        public TextBoxLogOutput(TextBox textBox)
        {
            _textBox = textBox;
        }

        /// <summary>
        /// 將訊息寫入 TextBox 控制項。
        /// </summary>
        /// <param name="message">要寫入的訊息。</param>
        public void Write(string message)
        {
            _textBox.Text += message + Environment.NewLine;
        }
    }

}
