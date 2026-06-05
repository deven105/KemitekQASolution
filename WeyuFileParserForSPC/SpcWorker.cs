using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Threading.Tasks;
using WeyuCore_H5;
using WeyuFileParserForSPC;


namespace WeyuSPCService
{
    public static class AnalyzerConstants
    {
        /// <summary>
        /// 分析儀器倍率表（產品型號 ➜ 倍率）
        /// </summary>
        public static Dictionary<string, int> AnalyzerMultipliers { get; private set; } = new Dictionary<string, int>
        {
            { "CMS-W7", 16 },
            { "CMS-WA09", 16 },
            { "CMS-WC05", 2 },
            { "CMS-WG06", 4 },
            { "CMS-WA11", 4 },
            { "CMS-WG14", 8 },
            { "CMS-WA10", 8 },
            { "CMS-WG22", 8 },
            { "CMS-WG25", 16 },
            { "CMS-WG30", 4 },
            { "CMS-WG31", 8 },
            { "CMS-K1R", 64 },
            { "CMS-KD01", 64 },
            { "CMS-K1R-PLUS", 128 },
            { "CMS-SA03", 8 },
            { "CMS-SB10", 1 },
            { "CMS-WG32T", 4 },
            { "CMS-WG33T", 8 },
            { "CMS-SB11", 1 },
            { "CMS-WG34", 8 },
            { "CMS-SC10", 4 }
        };

        /// <summary>
        /// 嘗試從指定 JSON 檔案路徑載入倍率表
        /// </summary>
        public static bool LoadMultipliersFromFile(string jsonFilePath)
        {
            if (!File.Exists(jsonFilePath))
                return false;

            try
            {
                var json = File.ReadAllText(jsonFilePath);
                var loaded = JsonConvert.DeserializeObject<Dictionary<string, int>>(json);
                if (loaded != null)
                {
                    AnalyzerMultipliers = loaded;
                    return true;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("讀取倍率設定失敗: " + ex.Message);
            }

            return false;
        }
    }
    /// <summary>
    /// SPCWorker 類別負責監控指定目錄中的檔案變化，並對符合條件的檔案進行解析處理。
    /// </summary>
    public class SpcWorker
    {
        private readonly FileParseService _fileParser; // 用於解析檔案的服務
        private readonly WeyuDBContext _db; // 資料庫上下文
        private FileSystemWatcher _watcher; // 檔案系統監控器
        private readonly object _lockObject = new object(); // 用於同步處理的鎖定物件
        private bool _isProcessing = false; // 處理狀態標誌
        private System.Threading.Timer _connectionMonitorTimer; // NAS 連接監控計時器
        private string _monitoredPath; // 監控的路徑
        private DateTime _lastSuccessfulCheck = DateTime.Now; // 最後一次成功檢查的時間
        private bool _isConnected = true; // 連接狀態
        private int _reconnectAttempts = 0; // 重連嘗試次數
        private const int MAX_RECONNECT_ATTEMPTS = 5; // 最大重連次數
        private const int CONNECTION_CHECK_INTERVAL = 30000; // 連接檢查間隔（毫秒）
        private readonly string _jsrChannelId; // JSR 推送頻道 ID

        /// <summary>
        /// 當有日誌事件時觸發。
        /// </summary>
        public event EventHandler<LogEventArgs> LogEvent;

        /// <summary>
        /// 當開始處理檔案時觸發
        /// </summary>
        public event EventHandler ProcessStarted;

        /// <summary>
        /// 當完成處理檔案時觸發
        /// </summary>
        public event EventHandler ProcessCompleted;

        /// <summary>
        /// 初始化 SPCWorker 類別。
        /// </summary>
        /// <param name="fileParser">檔案解析服務</param>
        /// <param name="db">資料庫上下文</param>
        public SpcWorker(FileParseService fileParser, WeyuDBContext db)
        {
            _fileParser = fileParser;
            _db = db;
            _jsrChannelId = ConfigurationManager.AppSettings["AlertChannelId"] ?? "aqb3k5ciajgbmg1fgk5i8ykyzh";
        }

        /// <summary>
        /// 啟動檔案監控服務。
        /// </summary>
        public void Start()
        {
            string rootPath = ConfigurationManager.AppSettings["QARootPath"];
            string user = ConfigurationManager.AppSettings["WatcherUser"];
            string pass = ConfigurationManager.AppSettings["WatcherPassword"];

            _monitoredPath = rootPath;

            if (!string.IsNullOrEmpty(user) && !string.IsNullOrEmpty(pass))
            {
                try
                {
                    using (var context = ImpersonationHelper.Impersonate(user, pass))
                    {
                        StartWatcher(rootPath);
                    }
                }
                catch (Exception ex)
                {
                    OnLogEvent(new LogEventArgs(LogType.Error, $"⚠️ 模擬帳號失敗：{ex.Message}"));
                    SendMattermostAlert($"⚠️ SPC 服務啟動失敗 - 模擬帳號失敗：{ex.Message}");
                }
            }
            else
            {
                StartWatcher(rootPath); // 直接用目前服務帳號
            }

            // 啟動 NAS 連接監控計時器
            StartConnectionMonitor();
        }

        /// <summary>
        /// 啟動目錄監控器。
        /// </summary>
        /// <param name="path">要監控的目錄路徑</param>
        private void StartWatcher(string path)
        {
            if (!Directory.Exists(path))
                Directory.CreateDirectory(path);

            _watcher = new FileSystemWatcher
            {
                Path = path,
                Filter = "", // 空字串表示監控所有檔案
                IncludeSubdirectories = true,
                EnableRaisingEvents = true,
                NotifyFilter = NotifyFilters.FileName | NotifyFilters.CreationTime | NotifyFilters.LastWrite
            };

            _watcher.Created += OnNewFileDetected;
            _watcher.Error += OnWatcherError;

            _isConnected = true;
            _reconnectAttempts = 0;
            _lastSuccessfulCheck = DateTime.Now;

            OnLogEvent(new LogEventArgs(LogType.Info, $"✅ 已啟動監控目錄：{Path.GetFullPath(path)}"));
        }

        private void OnFileChanged(object sender, FileSystemEventArgs e)
        {
            // 檢查檔案名稱是否包含 adj 或 fill
            string fileName = Path.GetFileNameWithoutExtension(e.FullPath).ToLower();
            if (!fileName.Contains("adj") && !fileName.Contains("fill"))
            {
                return;
            }

            // 檢查檔案是否可用
            if (IsFileReady(e.FullPath))
            {
                OnNewFileDetected(sender, e);
            }





        }

        private bool IsFileReady(string filePath)
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    return true;
                }
            }
            catch (IOException)
            {
                return false;
            }
        }
        private readonly Dictionary<string, DateTime> _fileEventTracker = new Dictionary<string, DateTime>();
        private readonly object _lock = new object();
        /// <summary>
        /// 當檢測到新檔案時觸發的事件處理程序。
        /// </summary>
        /// <param name="sender">事件的來源</param>
        /// <param name="e">檔案系統事件參數</param>
        // 在 OnNewFileDetected 方法中添加檔案處理清單檢查
        // SPCWorker.cs 修改
        private void OnNewFileDetected(object sender, FileSystemEventArgs e)
        {
            lock (_lock)
            {
                var now = DateTime.Now;
                if (_fileEventTracker.TryGetValue(e.FullPath, out var lastTime))
                {
                    if ((now - lastTime).TotalMilliseconds < 1000)
                    {
                        OnLogEvent(new LogEventArgs(LogType.Info, $"✅ 忽略短時間內的重複：{Path.GetFullPath(e.FullPath)}"));

                        return; // 忽略短時間內的重複事件
                    }
                }

                _fileEventTracker[e.FullPath] = now;
            }
            // 檢查檔案副檔名
            string extension = Path.GetExtension(e.FullPath).ToLower();
            // 忽略以 ~$ 開頭的臨時文件
            if (Path.GetFileName(e.FullPath).StartsWith("~$"))
            {
                return;
            }
            // 只處理 Excel、TXTPDF 和 XPS 檔案
            if (!(extension.StartsWith(".xls") || extension == ".xlsx" || extension == ".xlsm" || extension == ".pdf" || extension == ".xps"|| extension == ".oxps"|| extension == ".txt"|| extension == ".csv"))
            {
                return;
            }
            var docDirectory = Path.GetDirectoryName(Path.GetFullPath(e.FullPath));
            var configFilePath = Path.Combine(docDirectory, "config.json");
            if (!File.Exists(configFilePath))
            {
                return;
            }

            string fullPath = Path.GetFullPath(e.FullPath);


            Task.Run(async () =>
            {
                lock (_lockObject) // 使用鎖定機制
                {
                    try
                    {
                        // 開始處理檔案，通知 UI
                        _isProcessing = true;
                        OnProcessStarted();

                        Task.Delay(2000); // 等檔案寫入完畢

                        LogEntry log = new LogEntry();
                        log.FileName = fullPath;
                        log.Title = $"{DateTime.Now.ToString()} 解析 {e.Name} ";
                        var pairedFileHint = "";

                        try
                        {
                            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
                            var tempPairedFilePath = "";
                            var rowCount = _fileParser.Parse(fullPath, log,ref tempPairedFilePath);
                            if (rowCount == -1)
                            {
                                if (tempPairedFilePath!="")
                                    pairedFileHint = tempPairedFilePath;
                                else
                                    pairedFileHint = fullPath;
                            }

                            stopwatch.Stop();

                            var elapsedMs = stopwatch.ElapsedMilliseconds;
                            log.SubMessages.Add(new LogDetail { Message = $"📄 檔案：{Path.GetFileName(fullPath)} 解析完成，共 {rowCount} 筆資料，耗時 {elapsedMs} 毫秒", Type = LogType.Info });
                            // Pseudocode 設計：
                            // 1. 在 finally 區塊（處理完成後）嘗試將檔案搬移到 Archive 子目錄
                            // 2. 檢查 Archive 目錄是否存在，不存在則建立
                            // 3. 若目標檔案已存在，則加上時間戳避免覆蓋
                            // 4. 捕捉搬移過程的例外，並寫入日誌

                            // 請將下列程式碼插入 OnNewFileDetected 方法的 finally 區塊 OnLogEvent(new LogEventArgs(log)); 之後

                            try
                            {
                                if (pairedFileHint != "")
                                {
                                    //代表本檔案是兩個一組，必須等到另一批處理完畢才能處理
                                    log.SubMessages.Add(new LogDetail { Message = $"📦 {pairedFileHint} 檔案為多檔保留處理", Type = LogType.Info });
                                }
                                else
                                {
                                
                                    // 檔案搬移邏輯 - 檢查是否為 adj 或 fill 檔案
                                    string fileName = Path.GetFileNameWithoutExtension(fullPath).ToLower();
                                    bool isAdjOrFillFile = fileName.Contains("adj") || fileName.Contains("fill");

                                    var archiveDir = Path.Combine(Path.GetDirectoryName(fullPath), "Archive");
                                    if (!Directory.Exists(archiveDir))
                                        Directory.CreateDirectory(archiveDir);

                                    var destFileName = Path.Combine(archiveDir, Path.GetFileName(fullPath));
                                    if (File.Exists(destFileName))
                                    {
                                        // 若已存在則加上時間戳
                                        var fileNameWithoutExt = Path.GetFileNameWithoutExtension(fullPath);
                                        var ext = Path.GetExtension(fullPath);
                                        var timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff");
                                        destFileName = Path.Combine(archiveDir, $"{fileNameWithoutExt}_{timestamp}{ext}");
                                    }

                                    if (isAdjOrFillFile)
                                    {
                                        File.Copy(fullPath, destFileName);
                                        log.SubMessages.Add(new LogDetail { Message = $"📦 檔案已複製至 Archive：{destFileName}", Type = LogType.Info });
                                    }
                                    else
                                    {
                                        File.Move(fullPath, destFileName);
                                        log.SubMessages.Add(new LogDetail { Message = $"📦 檔案已搬移至 Archive：{destFileName}", Type = LogType.Info });
                                    }

                                    var pairedFileToMove = _fileParser.PairedFilePath;
                                    if (pairedFileToMove != "" && _fileParser.oxpsFileChanged)
                                    {
                                        var pairedFileName = Path.GetFileNameWithoutExtension(_fileParser.PairedFilePath);
                                        var fullPathExt = Path.GetExtension(fullPath);
                                        pairedFileToMove = Path.Combine(Path.GetDirectoryName(fullPath), $"{pairedFileName}{fullPathExt}");
                                    }
                                    if (File.Exists(pairedFileToMove))
                                    {
                                        // 檢查配對檔案是否也是 adj 或 fill 檔案
                                        string pairedFileName = Path.GetFileNameWithoutExtension(pairedFileToMove).ToLower();
                                        bool isPairedAdjOrFillFile = pairedFileName.Contains("adj") || pairedFileName.Contains("fill");
    
                                        destFileName = Path.Combine(archiveDir, Path.GetFileName(pairedFileToMove));
                                        if (File.Exists(destFileName))
                                        {
                                            // 若已存在則加上時間戳
                                            var fileNameWithoutExt = Path.GetFileNameWithoutExtension(pairedFileToMove);
                                            var ext = Path.GetExtension(pairedFileToMove);
                                            var timestamp = DateTime.Now.ToString("yyyyMMddHHmmssfff");
                                            destFileName = Path.Combine(archiveDir, $"{fileNameWithoutExt}_{timestamp}{ext}");
                                        }
    
                                        if (isPairedAdjOrFillFile)
                                        {
                                            File.Copy(pairedFileToMove, destFileName);
                                            log.SubMessages.Add(new LogDetail { Message = $"📦 檔案已複製至 Archive：{destFileName}", Type = LogType.Info });
                                        }
                                        else
                                        {
                                            File.Move(pairedFileToMove, destFileName);
                                            log.SubMessages.Add(new LogDetail { Message = $"📦 檔案已搬移至 Archive：{destFileName}", Type = LogType.Info });
                                        }
                                    }

                                }
                            }
                            catch (Exception moveEx)
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"⚠️ 檔案搬移失敗：{moveEx.Message}", Type = LogType.Warn });
                            }

                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail { Message = $"❌ 處理失敗：{ex.Message}", Type = LogType.Error });

                            // 處理失敗，從清單移除，標記失敗 - 使用 FileProcessingManager 而不是 MainWindow
                            FileProcessingManager.RemoveFileFromProcessingList(fullPath, false);
                        }
                        finally
                        {
                            OnLogEvent(new LogEventArgs(log));

                            // 處理完成，通知 UI
                            _isProcessing = false;
                            OnProcessCompleted();
                        }
                    }
                    catch (Exception ex)
                    {
                        OnLogEvent(new LogEventArgs(LogType.Error, $"❌ 處理檔案時發生錯誤：{ex.Message}"));

                        // 確保檔案從處理清單移除 - 使用 FileProcessingManager 而不是 MainWindow
                        FileProcessingManager.RemoveFileFromProcessingList(fullPath, false);

                        _isProcessing = false;
                        OnProcessCompleted();
                    }
                }
            });
        }


        /// <summary>
        /// 觸發處理開始的事件
        /// </summary>
        protected virtual void OnProcessStarted()
        {
            ProcessStarted?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// 觸發處理完成的事件
        /// </summary>
        protected virtual void OnProcessCompleted()
        {
            ProcessCompleted?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// 觸發日誌事件。
        /// </summary>
        /// <param name="e">日誌事件參數</param>
        protected virtual void OnLogEvent(LogEventArgs e)
        {
            switch (e.LogType)
            {
                case LogType.Warn:
                    WeyuLogger<SpcWorker>.Warn(e.Message);
                    break;
                case LogType.Error:
                    WeyuLogger<SpcWorker>.Error(e.Message);
                    break;
                default:
                    WeyuLogger<SpcWorker>.Info(e.Message);
                    break;
            }

            if (e.LogEntry != null)
            {
                foreach (var detail in e.LogEntry.SubMessages)
                {
                    switch (detail.Type)
                    {
                        case LogType.Warn:
                            WeyuLogger<SpcWorker>.Warn(detail.Message);
                            break;
                        case LogType.Error:
                            WeyuLogger<SpcWorker>.Error(detail.Message);
                            break;
                        default:
                            WeyuLogger<SpcWorker>.Info(detail.Message);
                            break;
                    }
                }
            }

            LogEvent?.Invoke(this, e);
        }

        /// <summary>
        /// 啟動 NAS 連接監控計時器。
        /// </summary>
        private void StartConnectionMonitor()
        {
            _connectionMonitorTimer = new System.Threading.Timer(
                CheckNASConnection,
                null,
                CONNECTION_CHECK_INTERVAL,
                CONNECTION_CHECK_INTERVAL
            );
            OnLogEvent(new LogEventArgs(LogType.Info, $"✅ 已啟動 NAS 連接監控 (每 {CONNECTION_CHECK_INTERVAL / 1000} 秒檢查一次)"));
        }

        /// <summary>
        /// 檢查 NAS 連接狀態。
        /// </summary>
        private void CheckNASConnection(object state)
        {
            try
            {
                if (string.IsNullOrEmpty(_monitoredPath))
                    return;

                // 嘗試訪問目錄以檢查連接
                bool isAccessible = Directory.Exists(_monitoredPath);

                if (isAccessible)
                {
                    // 嘗試列出檔案以確認可以完整訪問
                    Directory.GetFiles(_monitoredPath, "*.*", SearchOption.TopDirectoryOnly);

                    if (!_isConnected)
                    {
                        // 從斷線狀態恢復
                        _isConnected = true;
                        _reconnectAttempts = 0;
                        var message = $"✅ NAS 連接已恢復：{_monitoredPath}";
                        OnLogEvent(new LogEventArgs(LogType.Info, message));
                        SendMattermostAlert(message);
                    }

                    _lastSuccessfulCheck = DateTime.Now;
                }
                else
                {
                    HandleConnectionLost("目錄不存在或無法訪問");
                }
            }
            catch (UnauthorizedAccessException ex)
            {
                HandleConnectionLost($"權限不足：{ex.Message}");
            }
            catch (IOException ex)
            {
                HandleConnectionLost($"IO 錯誤：{ex.Message}");
            }
            catch (Exception ex)
            {
                HandleConnectionLost($"未知錯誤：{ex.Message}");
            }
        }

        /// <summary>
        /// 處理連接丟失的情況。
        /// </summary>
        private void HandleConnectionLost(string reason)
        {
            if (_isConnected)
            {
                _isConnected = false;
                var message = $"⚠️ NAS 連接中斷：{_monitoredPath}\n原因：{reason}";
                OnLogEvent(new LogEventArgs(LogType.Error, message));
                SendMattermostAlert(message);
            }

            // 嘗試重新連接
            if (_reconnectAttempts < MAX_RECONNECT_ATTEMPTS)
            {
                _reconnectAttempts++;
                var reconnectMessage = $"🔄 正在嘗試重新連接 NAS (第 {_reconnectAttempts}/{MAX_RECONNECT_ATTEMPTS} 次)...";
                OnLogEvent(new LogEventArgs(LogType.Warn, reconnectMessage));

                Task.Run(() => AttemptReconnect());
            }
            else
            {
                var errorMessage = $"❌ NAS 重新連接失敗，已達到最大嘗試次數 ({MAX_RECONNECT_ATTEMPTS})";
                OnLogEvent(new LogEventArgs(LogType.Error, errorMessage));
                SendMattermostAlert(errorMessage);
            }
        }

        /// <summary>
        /// 嘗試重新連接。
        /// </summary>
        private void AttemptReconnect()
        {
            try
            {
                string user = ConfigurationManager.AppSettings["WatcherUser"];
                string pass = ConfigurationManager.AppSettings["WatcherPassword"];

                // 停止舊的監控器
                if (_watcher != null)
                {
                    _watcher.EnableRaisingEvents = false;
                    _watcher.Created -= OnNewFileDetected;
                    _watcher.Error -= OnWatcherError;
                    _watcher.Dispose();
                    _watcher = null;
                }

                // 等待一段時間再重連
                System.Threading.Thread.Sleep(5000);

                // 重新啟動監控
                if (!string.IsNullOrEmpty(user) && !string.IsNullOrEmpty(pass))
                {
                    using (var context = ImpersonationHelper.Impersonate(user, pass))
                    {
                        StartWatcher(_monitoredPath);
                    }
                }
                else
                {
                    StartWatcher(_monitoredPath);
                }

                var successMessage = $"✅ 成功重新建立 NAS 連接";
                OnLogEvent(new LogEventArgs(LogType.Info, successMessage));
                SendMattermostAlert(successMessage);
            }
            catch (Exception ex)
            {
                var errorMessage = $"❌ 重新連接失敗：{ex.Message}";
                OnLogEvent(new LogEventArgs(LogType.Error, errorMessage));
            }
        }

        /// <summary>
        /// FileSystemWatcher 錯誤事件處理。
        /// </summary>
        private void OnWatcherError(object sender, ErrorEventArgs e)
        {
            var exception = e.GetException();
            var errorMessage = $"⚠️ FileSystemWatcher 發生錯誤：{exception?.Message ?? "未知錯誤"}";
            OnLogEvent(new LogEventArgs(LogType.Error, errorMessage));
            SendMattermostAlert(errorMessage);

            // 標記為斷線並嘗試重連
            _isConnected = false;
            HandleConnectionLost(exception?.Message ?? "FileSystemWatcher 錯誤");
        }

        /// <summary>
        /// 發送 JSR 警告訊息。
        /// </summary>
        private void SendMattermostAlert(string message)
        {
            Task.Run(async () =>
            {
                try
                {
                    var serverUrl = ConfigurationManager.AppSettings["MattermostServerUrl"];
                    var token = ConfigurationManager.AppSettings["MattermostToken"];

                    if (string.IsNullOrWhiteSpace(serverUrl) || string.IsNullOrWhiteSpace(token))
                    {
                        OnLogEvent(new LogEventArgs(LogType.Warn, "Mattermost 設定不完整，無法發送 Mattermost SPC 通知"));
                        return;
                    }

                    var notifier = new MattermostNotifier(serverUrl, _jsrChannelId, token);
                    var fullMessage = $"**[SPC 檔案監控服務]**\n{message}\n時間：{DateTime.Now:yyyy-MM-dd HH:mm:ss}";
                    await notifier.SendAlertAsync(fullMessage);
                }
                catch (Exception ex)
                {
                    OnLogEvent(new LogEventArgs(LogType.Error, $"發送 Mattermost 通知失敗：{ex.Message}"));
                }
            });
        }

        /// <summary>
        /// 停止監控服務並釋放資源。
        /// </summary>
        public void Stop()
        {
            try
            {
                // 停止連接監控計時器
                if (_connectionMonitorTimer != null)
                {
                    _connectionMonitorTimer.Dispose();
                    _connectionMonitorTimer = null;
                }

                // 停止檔案監控器
                if (_watcher != null)
                {
                    _watcher.EnableRaisingEvents = false;
                    _watcher.Created -= OnNewFileDetected;
                    _watcher.Error -= OnWatcherError;
                    _watcher.Dispose();
                    _watcher = null;
                }

                OnLogEvent(new LogEventArgs(LogType.Info, "✅ SPC 監控服務已停止"));
            }
            catch (Exception ex)
            {
                OnLogEvent(new LogEventArgs(LogType.Error, $"停止服務時發生錯誤：{ex.Message}"));
            }
        }
    }

    /// <summary>
    /// LogEventArgs 類別用於封裝日誌事件的相關資訊。
    /// </summary>
    public class LogEventArgs : EventArgs
    {
        /// <summary>
        /// 取得日誌的類型（例如：Info、Warn、Error）。
        /// </summary>
        public LogType LogType { get; }

        /// <summary>
        /// 取得日誌的訊息內容。
        /// </summary>
        public string Message { get; }

        /// <summary>
        /// 取得日誌的詳細記錄（包含多個子訊息）。
        /// </summary>
        public LogEntry LogEntry { get; }

        /// <summary>
        /// 初始化 LogEventArgs 類別，並指定日誌類型與訊息。
        /// </summary>
        /// <param name="logType">日誌類型</param>
        /// <param name="message">日誌訊息</param>
        public LogEventArgs(LogType logType, string message)
        {
            LogType = logType;
            Message = message;
        }

        /// <summary>
        /// 初始化 LogEventArgs 類別，並指定日誌詳細記錄。
        /// </summary>
        /// <param name="logEntry">日誌詳細記錄</param>
        public LogEventArgs(LogEntry logEntry)
        {
            LogEntry = logEntry;
        }
    }
}