using System;
using System.IO.Pipes;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Configuration;
using System.Collections.ObjectModel;
using System.Linq;
using WeyuSPCService;
using Newtonsoft.Json;
using System.ComponentModel;
using System.Threading;
using Microsoft.Extensions.DependencyInjection;
using WeyuCore_H5;
using WeyuModels;
using System.Collections.Concurrent;
using System.Windows.Controls;
using System.Collections.Generic;
using System.Windows.Input;

namespace WeyuSPCApp
{
    public partial class MainWindow : Window, INotifyPropertyChanged
    {
        private WeyuDBContext _dbContext;
        private System.Timers.Timer _uploadTimer;
        private System.Timers.Timer _refreshTimer;
        private bool _isWorkerRunning;
        private bool _isUploaderRunning;
        private bool _forceComplete;

        // 紀錄各種日誌的 ObservableCollection
        public ObservableCollection<LogEntry> LogEntries { get; set; } = new ObservableCollection<LogEntry>();
        public ObservableCollection<LogEntry> UploaderLogEntries { get; set; } = new ObservableCollection<LogEntry>();
        public ObservableCollection<FileProcessInfoViewModel> FileProcessEntries { get; set; } =
            new ObservableCollection<FileProcessInfoViewModel>();

        // 當前選擇的頁籤索引
        private int _selectedTabIndex;
        public int SelectedTabIndex
        {
            get { return _selectedTabIndex; }
            set
            {
                if (_selectedTabIndex != value)
                {
                    _selectedTabIndex = value;
                    OnPropertyChanged(nameof(SelectedTabIndex));
                }
            }
        }

        // 實現 INotifyPropertyChanged 接口
        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        // 添加狀態屬性
        public bool IsWorkerRunning
        {
            get { return _isWorkerRunning; }
            set
            {
                if (_isWorkerRunning != value)
                {
                    _isWorkerRunning = value;
                    OnPropertyChanged(nameof(IsWorkerRunning));
                }
            }
        }

        public bool IsUploaderRunning
        {
            get { return _isUploaderRunning; }
            set
            {
                if (_isUploaderRunning != value)
                {
                    _isUploaderRunning = value;
                    OnPropertyChanged(nameof(IsUploaderRunning));
                }
            }
        }

        public bool ForceComplete
        {
            get { return _forceComplete; }
            set
            {
                if (_forceComplete != value)
                {
                    _forceComplete = value;
                    OnPropertyChanged(nameof(ForceComplete));
                }
            }
        }

        public MainWindow()
        {
            try
            {
                InitializeComponent();
                this.DataContext = this;
                _dbContext = App.ServiceProvider.GetRequiredService<WeyuDBContext>();

                // 設定視窗標題，帶出 KemitekHost 的值
                string kemitekHost = ConfigurationManager.AppSettings["KemitekHost"] ?? "未設定";
                this.Title = $"Weyu SPC App - {kemitekHost}";

                // 訂閱檔案處理狀態變化事件
                // FileProcessingManager.FileProcessChanged += FileProcessingManager_FileProcessChanged;

                this.Loaded += MainWindow_Loaded;
            }
            catch (Exception ex)
            {
                WeyuLogger<MainWindow>.Error("MainWindow 初始化失敗", ex);
                MessageBox.Show("MainWindow 初始化失敗: " + ex.Message);
                throw;
            }
        }

        // 檔案處理狀態變化事件處理
        private void FileProcessingManager_FileProcessChanged(object sender, FileProcessEventArgs e)
        {
            Dispatcher.Invoke(() =>
            {
                // 刷新檔案處理清單 UI
                RefreshFileProcessList();

                // 記錄檔案處理狀態變化日誌
                if (e.Action == FileProcessAction.Started)
                {
                    AddLog($"開始處理檔案: {e.FileInfo.FileName}", LogType.Open);
                }
                else if (e.Action == FileProcessAction.Completed)
                {
                    AddLog($"完成處理檔案: {e.FileInfo.FileName}, 狀態: {e.FileInfo.Status}, 耗時: {e.FileInfo.ElapsedTime}",
                        e.FileInfo.Status == "完成" ? LogType.Info : LogType.Error);
                }
            });
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            InitializeSPCWorker();
            InitializeUploadTimer();

            // 定期刷新檔案處理清單
            _refreshTimer = new System.Timers.Timer(2000); // 每2秒刷新一次
            _refreshTimer.Elapsed += (s, args) =>
            {
                Dispatcher.Invoke(() =>
                {
                    RefreshFileProcessList();
                });
            };
            _refreshTimer.AutoReset = true;
            _refreshTimer.Start();
        }

        // 刷新檔案處理清單
        private void RefreshFileProcessList()
        {
            // 清除過期項目(超過30分鐘)
            FileProcessingManager.ClearExpiredEntries(TimeSpan.FromMinutes(30));

            // 更新UI清單
            var processingFiles = FileProcessingManager.GetAllProcessingFiles();

            // 根據檔案清單更新 UI
            Dispatcher.Invoke(() =>
            {
                // 創建當前清單中檔案路徑的集合，用於快速查找
                var currentFiles = new HashSet<string>(FileProcessEntries.Select(f => f.FilePath));

                // 添加新文件或更新現有文件
                foreach (var file in processingFiles)
                {
                    var existingItem = FileProcessEntries.FirstOrDefault(f => f.FilePath == file.FilePath);
                    if (existingItem != null)
                    {
                        // 更新現有項
                        existingItem.Status = file.Status;
                        existingItem.ElapsedTime = file.ElapsedTime;
                    }
                    else
                    {
                        // 添加新項
                        FileProcessEntries.Add(new FileProcessInfoViewModel(file));
                    }

                    // 從集合中移除已處理的文件
                    currentFiles.Remove(file.FilePath);
                }

                // 移除不再處理的文件
                foreach (var removePath in currentFiles)
                {
                    var itemToRemove = FileProcessEntries.FirstOrDefault(f => f.FilePath == removePath);
                    if (itemToRemove != null)
                    {
                        FileProcessEntries.Remove(itemToRemove);
                    }
                }

                // 按開始時間排序（最新的在前）
                var sorted = FileProcessEntries.OrderByDescending(x => x.StartTime).ToList();
                FileProcessEntries.Clear();
                foreach (var item in sorted)
                {
                    FileProcessEntries.Add(item);
                }
            });
        }

        private void InitializeSPCWorker()
        {
            // 取用服務開始執行邏輯
            var spcWorker = App.ServiceProvider.GetRequiredService<SpcWorker>();
            spcWorker.LogEvent += ProcessIncomingMessage;

            // 訂閱 SPC Worker 的開始執行和結束執行事件
            spcWorker.ProcessStarted += (s, e) =>
            {
                Dispatcher.Invoke(() => IsWorkerRunning = true);
            };

            spcWorker.ProcessCompleted += (s, e) =>
            {
                Dispatcher.Invoke(() => IsWorkerRunning = false);
            };

            spcWorker.Start();

            WeyuLogger<MainWindow>.Info("SPCWorker 啟動");
        }

        private void InitializeUploadTimer()
        {
            try
            {
                bool uploadSPC = Boolean.TryParse(ConfigurationManager.AppSettings["SPCUpload"], out bool uploadFlag) ? uploadFlag : true;

                if (!uploadSPC)
                {
                    WeyuLogger<MainWindow>.Info("SPCUpload 設定為 false，跳過上傳。");
                    return;
                }


                // 從設定檔中取得 SPCUploadTime，預設為 30 分鐘
                double uploadIntervalMin = double.TryParse(ConfigurationManager.AppSettings["SPCUploadTime"], out double result) ? result : 30;

                // 初始化並啟動定時器
                _uploadTimer = new System.Timers.Timer(uploadIntervalMin * 60 * 1000); // 根據設定的分鐘執行
                _uploadTimer.Elapsed += (s, args) =>
                {
                    Dispatcher.Invoke(() =>
                    {
                        if (!IsUploaderRunning) // 檢查是否正在執行
                        {
                            ExecuteSPCUpload();
                        }
                        else
                        {
                            WeyuLogger<MainWindow>.Warn("SPCUploader 已在執行中，跳過此次執行。");
                        }
                    });
                };
                _uploadTimer.AutoReset = true;
                _uploadTimer.Start();
                WeyuLogger<MainWindow>.Info($"SPCUploader 啟動，間隔時間: {uploadIntervalMin} 分");

                // 立即執行一次上傳
                Dispatcher.Invoke(() =>
                {
                    if (!IsUploaderRunning) // 檢查是否正在執行
                    {
                        ExecuteSPCUpload();
                    }
                    else
                    {
                        WeyuLogger<MainWindow>.Warn("SPCUploader 已在執行中，跳過立即執行。");
                    }
                });
            }
            catch (Exception ex)
            {
                WeyuLogger<MainWindow>.Error("初始化 SPCUploader 時發生錯誤", ex);
            }
        }

        private void ExecuteSPCUpload()
        {
            try
            {

                // 更新上傳狀態為執行中
                IsUploaderRunning = true;

                WeyuDBContext dbContext = App.ServiceProvider.GetRequiredService<WeyuDBContext>();
                var logEntry = new LogEntry { Title = DateTime.Now.ToString() + " SPC 上傳" };
                var spcUploader = new SpcUploader(dbContext, logEntry);

                // 將 SPC Uploader 的日誌事件特別處理，以便在對應頁籤顯示
                spcUploader.LogEvent += (s, e) =>
                {
                    if (e.LogEntry != null)
                    {
                        var log = e.LogEntry;
                        Dispatcher.Invoke(() =>
                        {
                            UploaderLogEntries.Insert(0, log);
                            if (UploaderLogEntries.Count > 1000)
                                UploaderLogEntries.RemoveAt(UploaderLogEntries.Count - 1);

                            // 刷新 Uploader 日誌區域
                            UploaderLogTree.InvalidateVisual();
                            UploaderLogTree.UpdateLayout();
                        });
                    }
                    else
                    {
                        // 基本日誌消息也添加到 UI
                        Dispatcher.Invoke(() =>
                        {
                            var now = DateTime.Now;
                            var parent = UploaderLogEntries.FirstOrDefault(x => x.FileName == now.Ticks.ToString());
                            if (parent == null)
                            {
                                parent = new LogEntry { Title = now.ToString() };
                                UploaderLogEntries.Insert(0, parent);
                                if (UploaderLogEntries.Count > 1000)
                                    UploaderLogEntries.RemoveAt(UploaderLogEntries.Count - 1);
                            }

                            parent.SubMessages.Insert(0, new LogDetail
                            {
                                Message = $"{e.Message}",
                                Type = e.LogType
                            });

                            // 刷新 Uploader 日誌區域
                            UploaderLogTree.InvalidateVisual();
                            UploaderLogTree.UpdateLayout();
                        });
                    }

                };

                // 訂閱上傳開始和完成事件
                spcUploader.UploadStarted += (s, e) =>
                {
                    Dispatcher.Invoke(() => IsUploaderRunning = true);
                };

                spcUploader.UploadCompleted += (s, e) =>
                {
                    Dispatcher.Invoke(() => IsUploaderRunning = false);
                };

                // 使用 Task 來執行上傳作業
                Task.Run(() =>
                {
                    try
                    {
                        // 將上傳操作登錄到檔案處理管理器
                        string processId = "SPC_Upload_" + Guid.NewGuid().ToString();

                        spcUploader.UploadSPC(null, ForceComplete);

                    }
                    catch (Exception ex)
                    {
                        WeyuLogger<MainWindow>.Error("UploadSPC 執行失敗", ex);
                        Dispatcher.Invoke(() => IsUploaderRunning = false);
                    }
                });
            }
            catch (Exception ex)
            {
                // 更新上傳狀態為停止
                IsUploaderRunning = false;
                WeyuLogger<MainWindow>.Error("SPCUploader.Upload 執行失敗", ex);
            }
        }

        private void UploadNowButton_Click(object sender, RoutedEventArgs e)
        {
            if (!IsUploaderRunning)
            {
                ExecuteSPCUpload();
            }
        }

        protected override void OnClosed(EventArgs e)
        {
            // 停止所有定時器
            _uploadTimer?.Stop();
            _uploadTimer?.Dispose();
            _refreshTimer?.Stop();
            _refreshTimer?.Dispose();

            // 取消訂閱事件
            FileProcessingManager.FileProcessChanged -= FileProcessingManager_FileProcessChanged;

            base.OnClosed(e);
        }

        public void AddLog(string message, LogType type)
        {
            Dispatcher.Invoke(() =>
            {
                var now = DateTime.Now;
                var parent = LogEntries.FirstOrDefault(x => x.FileName == now.Ticks.ToString());
                if (parent == null)
                {
                    parent = new LogEntry { Title = now.ToString() };
                    LogEntries.Insert(0, parent);
                    if (LogEntries.Count > 1000)
                        LogEntries.RemoveAt(LogEntries.Count - 1);
                }

                parent.SubMessages.Insert(0, new LogDetail
                {
                    Message = $"{message}",
                    Type = type
                });
                // ⬇️ 強制 TreeView 重繪
                LogTree.InvalidateVisual();
                LogTree.UpdateLayout();
            });
        }

        private void ProcessIncomingMessage(object sender, LogEventArgs e)
        {
            //先判斷message 是否為LogEntry
            if (e.LogEntry != null)
            {
                var log = e.LogEntry;
                Dispatcher.Invoke(() =>
                {
                    LogEntries.Insert(0, log);
                    if (LogEntries.Count > 1000)
                        LogEntries.RemoveAt(LogEntries.Count - 1);

                    // ⬇️ 強制 TreeView 重繪
                    LogTree.InvalidateVisual();
                    LogTree.UpdateLayout();
                });

                return;
            }

            AddLog(e.Message, e.LogType);
        }

        protected override void OnStateChanged(EventArgs e)
        {
            if (WindowState == WindowState.Minimized)
            {
                this.Hide();
            }
            base.OnStateChanged(e);
        }

        protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            // 攔截使用者手動關閉視窗，改為隱藏
            e.Cancel = true;
            this.Hide();
        }

        #region Copy Functionality

        /// <summary>
        /// Handle Ctrl+C key press for TreeView
        /// </summary>
        private void TreeView_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.C && Keyboard.Modifiers == ModifierKeys.Control)
            {
                CopySelectedTreeViewItem();
                e.Handled = true;
            }
        }

        /// <summary>
        /// Copy selected TreeView item context menu event
        /// </summary>
        private void CopySelectedItem_Click(object sender, RoutedEventArgs e)
        {
            CopySelectedTreeViewItem();
        }

        /// <summary>
        /// Copy all TreeView items context menu event
        /// </summary>
        private void CopyAllItems_Click(object sender, RoutedEventArgs e)
        {
            CopyAllTreeViewItems();
        }

        /// <summary>
        /// Copy the currently selected TreeView item to clipboard
        /// </summary>
        private void CopySelectedTreeViewItem()
        {
            try
            {
                TreeView activeTreeView = GetActiveTreeView();
                if (activeTreeView?.SelectedItem == null) return;

                string textToCopy = GetTreeViewItemText(activeTreeView.SelectedItem);

                if (!string.IsNullOrEmpty(textToCopy))
                {
                    Clipboard.SetText(textToCopy);
                    AddLog($"已複製選取項目到剪貼簿", LogType.Info);
                }
            }
            catch (Exception ex)
            {
                WeyuLogger<MainWindow>.Error("複製選取項目失敗", ex);
                AddLog($"複製選取項目失敗: {ex.Message}", LogType.Error);
            }
        }

        /// <summary>
        /// Copy all TreeView items to clipboard
        /// </summary>
        private void CopyAllTreeViewItems()
        {
            try
            {
                TreeView activeTreeView = GetActiveTreeView();
                if (activeTreeView?.ItemsSource == null) return;

                var allText = new StringBuilder();

                if (activeTreeView == LogTree)
                {
                    foreach (LogEntry entry in LogEntries)
                    {
                        allText.AppendLine($"=== {entry.Title} ===");

                        foreach (LogDetail detail in entry.SubMessages)
                        {
                            allText.AppendLine($"[{detail.Time}] {detail.Type}: {detail.Message}");
                        }

                        allText.AppendLine(); // Empty line between entries
                    }
                }
                else if (activeTreeView == UploaderLogTree)
                {
                    foreach (LogEntry entry in UploaderLogEntries)
                    {
                        allText.AppendLine($"=== {entry.Title} ===");

                        foreach (LogDetail detail in entry.SubMessages)
                        {
                            allText.AppendLine($"[{detail.Time}] {detail.Type}: {detail.Message}");
                        }

                        allText.AppendLine(); // Empty line between entries
                    }
                }

                if (allText.Length > 0)
                {
                    Clipboard.SetText(allText.ToString());
                    AddLog($"已複製所有項目到剪貼簿", LogType.Info);
                }
            }
            catch (Exception ex)
            {
                WeyuLogger<MainWindow>.Error("複製所有項目失敗", ex);
                AddLog($"複製所有項目失敗: {ex.Message}", LogType.Error);
            }
        }

        /// <summary>
        /// Get the currently active TreeView (based on selected tab)
        /// </summary>
        private TreeView GetActiveTreeView()
        {
            switch (SelectedTabIndex)
            {
                case 0: // SPCWorker 日誌
                    return LogTree;
                case 1: // SPCUploader 日誌
                    return UploaderLogTree;
                default:
                    return null;
            }
        }

        /// <summary>
        /// Extract text content from TreeView item
        /// </summary>
        private string GetTreeViewItemText(object item)
        {
            if (item is LogEntry logEntry)
            {
                var text = new StringBuilder();
                text.AppendLine($"=== {logEntry.Title} ===");

                if (logEntry.HasError)
                    text.AppendLine($"[包含錯誤] {logEntry.Hint}");
                else if (logEntry.HasWarn)
                    text.AppendLine($"[包含警告] {logEntry.Hint}");

                foreach (LogDetail detail in logEntry.SubMessages)
                {
                    text.AppendLine($"[{detail.Time}] {detail.Type}: {detail.Message}");
                }

                return text.ToString();
            }
            else if (item is LogDetail logDetail)
            {
                return $"[{logDetail.Time}] {logDetail.Type}: {logDetail.Message}";
            }

            return item?.ToString() ?? string.Empty;
        }

        #endregion
    }
}
