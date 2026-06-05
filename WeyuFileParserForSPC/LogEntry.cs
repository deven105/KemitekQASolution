using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Linq;

namespace WeyuSPCService
{
    /// <summary>
    /// 表示一個日誌條目，包含檔案名稱、標題、子訊息集合及錯誤狀態。
    /// </summary>
    public class LogEntry : INotifyPropertyChanged
    {
        /// <summary>
        /// 初始化 <see cref="LogEntry"/> 類別的新執行個體。
        /// </summary>
        public LogEntry()
        {
            SubMessages.CollectionChanged += SubMessages_CollectionChanged;
        }

        /// <summary>
        /// 取得或設定日誌條目的檔案名稱。
        /// </summary>
        public string FileName { get; set; }

        /// <summary>
        /// 取得或設定日誌條目的標題。
        /// </summary>
        public string Title { get; set; }
        /// <summary>
        /// 取得或設定日誌條目的提示。
        /// </summary>
        public string Hint { get; set; }

        private bool _hasError;
        private bool _hasWarn;

        /// <summary>
        /// 取得一個值，指示日誌條目是否包含錯誤。
        /// </summary>
        public bool HasError
        {
            get => _hasError;
            private set
            {
                if (_hasError != value)
                {
                    _hasError = value;
                    OnPropertyChanged(nameof(HasError));
                }
            }
        }
        /// <summary>
        /// 取得一個值，指示日誌條目是否包含警告。
        /// </summary>
        public bool HasWarn
        {
            get => _hasWarn;
            private set
            {
                if (_hasWarn != value)
                {
                    _hasWarn = value;
                    OnPropertyChanged(nameof(_hasWarn));
                }
            }
        }

        /// <summary>
        /// 取得或設定日誌條目的子訊息集合。
        /// </summary>
        public ObservableCollection<LogDetail> SubMessages { get; set; } = new ObservableCollection<LogDetail>();

        /// <summary>
        /// 當 <see cref="SubMessages"/> 集合變更時觸發的事件處理方法。
        /// </summary>
        /// <param name="sender">事件的來源。</param>
        /// <param name="e">包含事件資料的 <see cref="NotifyCollectionChangedEventArgs"/>。</param>
        private void SubMessages_CollectionChanged(object sender, NotifyCollectionChangedEventArgs e)
        {
            HasError = SubMessages.Any(x => x.Type == LogType.Error);
            HasWarn = !HasError && SubMessages.Any(x => x.Type == LogType.Warn);

            if (HasError )
            {
                Hint = SubMessages.Last(x => x.Type == LogType.Error).Message;
            }
            else if (HasWarn)
            {
                Hint = SubMessages.Last(x => x.Type == LogType.Warn).Message;
            }
            else
            {
                Hint = string.Empty;
            }


        }

        /// <summary>
        /// 當屬性值變更時觸發的事件。
        /// </summary>
        public event PropertyChangedEventHandler PropertyChanged;

        /// <summary>
        /// 觸發 <see cref="PropertyChanged"/> 事件。
        /// </summary>
        /// <param name="propName">變更的屬性名稱。</param>
        protected void OnPropertyChanged(string propName)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propName));
    }
}
