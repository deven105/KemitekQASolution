using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using NiceLabel.SDK;
using System.Drawing;
using System.IO;
using System.Drawing.Imaging;
using System.Data.SqlClient;
using System.Data;
using WeyuCore_H5;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;
using Microsoft.Extensions.DependencyInjection;
using System.Printing;
using System.Configuration;
using Path = System.IO.Path;
using System.Security.Principal;
using System.Runtime.InteropServices;
using System.Threading;
using Newtonsoft.Json;
using System.Windows.Interop;
using System.Web.UI.WebControls.WebParts;

namespace NiceLabelWPFClient
{
    /// <summary>
    /// MainWindow.xaml 的互動邏輯
    /// </summary>
    public partial class MainWindow : Window
    {
        private class PrintGroupSet
        {
            public List<PrintGroup> PrintGroups { get; set; }
        }   
        private class PrintGroup
        {
            public int PrintCount { get; set; }
            public Dictionary<string, string> Descriptions { get; set; }
        }
        
        private readonly WeyuDBContext _dbContext;
        private WorkOrderMaster _currentWO=null;
        private string _currentPartNoCategory="";
        private PrintGroupSet _printGroupSet = null;    
        public MainWindow(WeyuDBContext dbContext)
        { 
            InitializeComponent();
            _dbContext = dbContext;
            LoadPrinters();
            IPrintEngine printEngine = null;
            try
            {
                PrintEngineFactory.SDKFilesPath = @"C:\Program Files\NiceLabel\NiceLabel 10\bin.net\";
                printEngine = PrintEngineFactory.PrintEngine;
                printEngine.Initialize();
            }
            catch (Exception ex)
            {
              
            }
            finally
            {
                try { printEngine?.Shutdown(); } catch { /* swallow */ }
                
            }
            // 初始化時清除預設空段落
            txtMessages.Document.Blocks.Clear();
            
            if (ConfigurationManager.AppSettings["UsePartSpec"]?.ToUpper() == "TRUE")
                txtProductSpec.Background = System.Windows.Media.Brushes.LightGreen;
            else
                txtProductName.Background = System.Windows.Media.Brushes.LightGreen;

        }
        private CancellationTokenSource _debounceTokenSource;
        private bool _isBusy = false;

        private void SetBusy(bool busy, string message = "載入中...")
        {
            _isBusy = busy;
            LoadingOverlay.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            txtLoadingMessage.Text = message;
        }
        
     

        private async void txtWorkOrder_LostFocus(object sender, RoutedEventArgs e)
        {
            await HandleWorkOrderInputAsync();
        }

        private async void txtWorkOrder_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                // 移除焦點，避免重複觸發
                Keyboard.ClearFocus();
                await HandleWorkOrderInputAsync();
            }
        }

        private async Task HandleWorkOrderInputAsync()
        {
            // 取消前一次的 debounce（如果有）
            _debounceTokenSource?.Cancel();
            _debounceTokenSource = new CancellationTokenSource();
            var token = _debounceTokenSource.Token;

            try
            {
                // 這裡可以加一點點延遲（可選），但通常 LostFocus/Enter 不需要 debounce
                await FetchWorkOrderAndPreviewAsync(txtWorkOrder.Text.Trim());
            }
            catch (TaskCanceledException)
            {
                // 忽略被取消的操作
            }
        }
        
        public static string ToSafeDirectoryName(string name)
        {
            var invalidChars = Path.GetInvalidFileNameChars();
            foreach (var c in invalidChars)
            {
                name = name.Replace(c, '_'); // 你也可以選擇移除：name = name.Replace(c.ToString(), "");
            }
            return name;
        }
        private async Task FetchWorkOrderAndPreviewAsync(string wo)
        {
            if (string.IsNullOrWhiteSpace(wo)) return;

            SetBusy(true, "載入工單資料中...");
            ClearScreenData();
            UpdateLogMessages("查詢中...");
            btnPrint.IsEnabled = false;

            try
            {
                var dcMateService = App.ServiceProvider.GetRequiredService<DCMateService>();
                var jsrService = App.ServiceProvider.GetRequiredService<JSRService>();

                var result = await Task.Run(() =>
                {
                    var workOrder = dcMateService.GetWOByWO(wo);
                    var partNo = dcMateService.GetWOBasPartNo(wo);

                    if (workOrder == null)
                        throw new Exception($"找不到工單: {wo}");

                    var partCategoryNo = jsrService.GetPartNoCategorySetupByWO(workOrder.Wo);
                    if (partCategoryNo == null)
                        throw new Exception($"找不到料號類別: {workOrder.Wo}");
                    var createDate = jsrService.ConvertBatchNoToDate(workOrder["ZZ_TA_SFB05"].ToStringSafe());
                    string dirName=ToSafeDirectoryName(partCategoryNo);
                    //如果config中，有指定UsePartSpec，則用partspec當作資料夾名稱
                    if (ConfigurationManager.AppSettings["UsePartSpec"]?.ToUpper() == "TRUE")
                        dirName = ToSafeDirectoryName(partNo.PartSpec);
                    var labelFiles = CreateProductDirectoryAndFetchLabel(dirName);
                    
                    return new
                    {
                        WorkOrder = workOrder,
                        partCategoryNo = partCategoryNo,
                        PartSpec = partNo.PartSpec,
                        CreateDate = createDate,
                        LabelFiles = labelFiles,
                        DirNname= dirName
                    };
                });

                _currentWO = result.WorkOrder;
                _currentPartNoCategory = result.partCategoryNo;

                txtBatchNo.Text = _currentWO["ZZ_TA_SFB05"].ToStringSafe();
                string strMfgDate = "";
                var mfgDateObj = _currentWO["ZZ_SFBUD13"];
                if (DateTime.TryParse(mfgDateObj?.ToString(), out DateTime mfgDate))
                    strMfgDate = mfgDate.ToString("yyyy/MM/dd");
                else
                    strMfgDate = mfgDateObj?.ToStringSafe();
                if (strMfgDate!="")
                    txtCreateDate.Text = strMfgDate;
                else
                    txtCreateDate.Text = jsrService.ConvertBatchNoToDate(txtBatchNo.Text)?.ToShortDateString();

                txtPartNo.Text = _currentWO.PartNo;
                txtProductName.Text = _currentPartNoCategory;
                txtProductSpec.Text = result.PartSpec;
                txtLabelDir.Text = result.DirNname;
                // 設定 ItemsSource 並指定顯示與值
                cmbFileName.ItemsSource = result.LabelFiles
                    .OrderBy(f => System.IO.Path.GetFileName(f), StringComparer.CurrentCultureIgnoreCase)
                    .Select(f => new { Name = System.IO.Path.GetFileName(f), Path = f })
                    .ToList();
                cmbFileName.DisplayMemberPath = "Name";
                cmbFileName.SelectedValuePath = "Path";
                
                
                if (result.LabelFiles.Count>0)
                { 
                    cmbFileName.SelectedIndex = 0;
                    //await PrintPreviewAsync(cmbFileName.SelectedValue.ToString());
                }
                btnPrint.IsEnabled = true;

                UpdateLogMessages("查詢完成");
                var selectedFile = cmbFileName.SelectedValue as string;
                if (!string.IsNullOrEmpty(selectedFile))
                {
                    // 標籤內容
                    string configPath = Path.ChangeExtension(selectedFile, ".json");
                    LoadProductData(configPath);

                    // 產生 lbl 檔案的預覽圖，並顯示在 imgLabelPreview
                    if (!_isPreviewing)
                        await PrintPreviewAsync(selectedFile);
                }
                else
                {
                    imgLabelPreview.Source = null;
                }
               
            }
            catch (Exception ex)
            {
                WeyuLogger<MainWindow>.Error($"發生錯誤: {ex.Message}", ex);
                UpdateLogMessages($"發生錯誤: {ex.Message}", System.Windows.Media.Brushes.Red);
            }
            finally
            {
                SetBusy(false);
            }
        }
        private async void cmbFileName_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            string labelRootPath = ConfigurationManager.AppSettings["LabelRootPath"];
            #region 讀取設定資料
           

            string username = ConfigurationManager.AppSettings["WatcherUser"];
            string password = ConfigurationManager.AppSettings["WatcherPassword"];

            IntPtr userToken = IntPtr.Zero;
            WindowsImpersonationContext context = null;

            try
            {
                // 若帳號與密碼皆設定，使用 impersonation
                if (!string.IsNullOrEmpty(username) && !string.IsNullOrEmpty(password))
                {
                    if (!LogonUser(username, ".", password, 2, 0, ref userToken))
                    {
                        int errorCode = Marshal.GetLastWin32Error();
                        throw new Exception($"授權失敗，請檢查帳號和密碼。錯誤碼: {errorCode}");
                    }

                    var windowsIdentity = new WindowsIdentity(userToken);
                    context = windowsIdentity.Impersonate();
                }
                var selectedFile = cmbFileName.SelectedValue as string;
                if (!string.IsNullOrEmpty(selectedFile))
                {
                    // 標籤內容
                    string configPath = Path.ChangeExtension(selectedFile, ".json");
                    LoadProductData(configPath);

                    // 產生 lbl 檔案的預覽圖，並顯示在 imgLabelPreview  
                    await PrintPreviewAsync(selectedFile);
                }
                else
                {
                    imgLabelPreview.Source = null;
                }
                
            }
            finally
            {
                context?.Undo();
                if (userToken != IntPtr.Zero)
                    CloseHandle(userToken);
            }
            #endregion
            
        }

        private bool _isPreviewing = false;

        private async Task PrintPreviewAsync(string labelFileName)
        {
            if (_isPreviewing)
            {
                UpdateLogMessages("預覽產生中，請稍候...", System.Windows.Media.Brushes.Orange);
                return;
            }
            _isPreviewing = true;
            UpdateLogMessages("產生預覽開始", System.Windows.Media.Brushes.Orange);
            SetBusy(true, "預覽產生中...");
            Dispatcher.Invoke(() =>
            {
                txtPreviewStatus.Text = "預覽產生中...";
                txtPreviewStatus.Visibility = Visibility.Visible;
                imgLabelPreview.Source = null;
            });
            // 把 UI 的值先抓出來（避免跨執行緒錯誤）
            string mfg = txtCreateDate.Text;
            string lot = txtBatchNo.Text;
            string wo = txtWorkOrder.Text;
            string partNo = txtPartNo.Text;
            string partCtgr = txtProductName.Text;
            string partSpec = txtProductSpec.Text;

            await Task.Run(() =>
            {
                IPrintEngine printEngine = null;
                try
                {
                    PrintEngineFactory.SDKFilesPath = @"C:\Program Files\NiceLabel\NiceLabel 10\bin.net\";
                    printEngine = PrintEngineFactory.PrintEngine;
                    printEngine.Initialize();

                    using (ILabel label = printEngine.OpenLabel(labelFileName)) // ✅ using 確保資源釋放
                    {
                        label.Variables["WO"]?.SetValue(wo);
                        label.Variables["LOT"]?.SetValue(lot);
                        label.Variables["MFG"]?.SetValue(mfg);
                        label.Variables["PART_NO"]?.SetValue(partNo);
                        label.Variables["PART_CTGR"]?.SetValue(partCtgr);
                        label.Variables["PART_SPEC"]?.SetValue(partSpec);

                        if (_printGroupSet != null)
                        {
                            _printGroupSet.PrintGroups.ForEach(pg =>
                            {
                                pg.Descriptions.ToList().ForEach(kv =>
                                {
                                    label.Variables[kv.Key]?.SetValue(kv.Value);
                                });
                            });
                        }

                        ILabelPreviewSettings previewSettings = new LabelPreviewSettings
                        {
                            Width = 400,
                            Height = 300,
                            ImageFormat = "PNG"
                        };

                        byte[] labelPreview = (byte[])label.GetLabelPreview(previewSettings);
                        if (labelPreview != null)
                        {
                            Dispatcher.Invoke(() =>
                            {
                                txtPreviewStatus.Visibility = Visibility.Collapsed;
                                var ms = new MemoryStream(labelPreview);
                                var bitmap = new Bitmap(ms);
                                imgLabelPreview.Source = BitmapToImageSource(bitmap);
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    Dispatcher.Invoke(() =>
                    {
                        txtPreviewStatus.Text = "預覽失敗";
                        txtPreviewStatus.Visibility = Visibility.Visible;
                        imgLabelPreview.Source = null;
                        WeyuLogger<MainWindow>.Error($"預覽錯誤: {ex.Message}", ex);
                        UpdateLogMessages($"預覽錯誤: {ex.Message}", System.Windows.Media.Brushes.Red);
                    });
                }
                finally
                {
                    try { printEngine?.Shutdown(); } catch { /* swallow */ }
                    Dispatcher.Invoke(() => SetBusy(false)); // ✅ 確保釋放忙碌狀態
                    Dispatcher.Invoke(() => UpdateLogMessages("產生預覽結束", System.Windows.Media.Brushes.Orange)); // ✅ 確保釋放忙碌狀態
                    
                    _isPreviewing = false;
                }
            });
        }

        // 新增一個方法，讓部分訊息可變色顯示於 txtMessages（需將 txtMessages 型別由 TextBox 改為 RichTextBox）
        private void UpdateLogMessages(string message, System.Windows.Media.Brush color = null)
        {
            // 預設顏色為黑色
            color = color ?? System.Windows.Media.Brushes.Black;

            // 限制行數
            if (txtMessages.Document.Blocks.Count >= 200)
            {
                txtMessages.Document.Blocks.Remove(txtMessages.Document.Blocks.FirstBlock);
            }

            var paragraph = new Paragraph
            {
                Margin = new Thickness(0),      // 移除段落間距
                LineHeight = 16                 // 行高可依需求調整
            };
            var run = new Run($"{DateTime.Now.ToLongTimeString()} : {message}")
            {
                Foreground = color
            };
            paragraph.Inlines.Add(run);
            txtMessages.Document.Blocks.Add(paragraph);
            txtMessages.ScrollToEnd();
        }
        private void ClearScreenData()
        {
            txtBatchNo.Text = string.Empty;
            txtPartNo.Text = string.Empty;
            txtProductName.Text = string.Empty;
            txtProductSpec.Text = string.Empty;
         
            Dispatcher.Invoke(() =>
            {
                txtPreviewStatus.Text = "預覽區";
                txtPreviewStatus.Visibility = Visibility.Visible;
                imgLabelPreview.Source = null;
            });
        }

      

        private async void PrintButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(cmbFileName.SelectedValue.ToString()))
            {
                UpdateLogMessages("標籤檔案路徑為空，無法列印。", System.Windows.Media.Brushes.Red);
                return;
            }

            if (cmbPrinter.SelectedItem == null)
            {
                UpdateLogMessages("請選擇印表機。");
                return;
            }

            SetBusy(true, "載入標籤中...");
            await PrintLabelAsync(cmbFileName.SelectedValue.ToString(), cmbPrinter.SelectedItem.ToString());
            SetBusy(false); // 隱藏 loading
        }
        private async Task PrintLabelAsync(string labelFileName, string printerName)
        {
            string mfg = txtCreateDate.Text;
            string lot = txtBatchNo.Text;
            string wo = txtWorkOrder.Text;
            string partNo = txtPartNo.Text;
            string partCtgr = txtProductName.Text;
            string partSpec = txtProductSpec.Text; 
            string copies = txtCopies.Text;
            Dispatcher.Invoke(() =>
            {
                UpdateLogMessages($"列印開始");
            });
            SetBusy(true, "列印中...");

            await Task.Run(() =>
            {
                PrintEngineFactory.SDKFilesPath = @"C:\Program Files\NiceLabel\NiceLabel 10\bin.net\";
               
                IPrintEngine printEngine = PrintEngineFactory.PrintEngine;

                try
                {
                    printEngine.Initialize();
                    Thread.Sleep(500); // 確保初始化完成

                    // ✅ 使用 using 確保釋放 label 資源
                    using (ILabel label = printEngine.OpenLabel(labelFileName))
                    {
                        label.Variables["WO"]?.SetValue(wo);
                        label.Variables["LOT"]?.SetValue(lot);
                        label.Variables["MFG"]?.SetValue(mfg);
                        label.Variables["PART_NO"]?.SetValue(partNo);
                        label.Variables["PART_CTGR"]?.SetValue(partCtgr);
                        label.Variables["PART_SPEC"]?.SetValue(partSpec);
                        label.PrintSettings.PrinterName = printerName;

                        if (_printGroupSet != null)
                        {
                            int maxPrintIndex = Convert.ToInt16(copies);
                    
                            int index = 1;
                            int printIndex = 1;

                            _printGroupSet.PrintGroups.ForEach(pg =>
                            {
                                if (pg.PrintCount <= 0 || printIndex> maxPrintIndex)
                                {
                                    Dispatcher.Invoke(() =>
                                    {
                                        UpdateLogMessages($"跳過列印: {index}");
                                    });
                                    
                                    index++;
                                    return;
                                }

                                label.PrintSettings.JobName = $"LabelJob [{index}]- {lot} {mfg}";

                                pg.Descriptions.ToList().ForEach(kv =>
                                {
                                    label.Variables[kv.Key]?.SetValue(kv.Value);
                                });

                                IPrintRequest result = label.Print(pg.PrintCount);

                                if (result.PrintException != null)
                                {
                                    Dispatcher.Invoke(() =>
                                    {
                                        string errorMsg = $"列印失敗: {result.PrintException?.Message}";
                                        WeyuLogger<MainWindow>.Error(errorMsg);
                                        UpdateLogMessages(errorMsg);
                                    });
                                }
                                else
                                {
                                    Dispatcher.Invoke(() =>
                                    {
                                        UpdateLogMessages($"列印完成: {result.JobName}");
                                    });
                                }
                                printIndex += pg.PrintCount;
                                index++;
                            });
                        }
                    } // 👈 這裡自動釋放 label
                }
                catch (Exception ex)
                {
                    Dispatcher.Invoke(() =>
                    {
                        if (ex.GetType().FullName == "NiceLabel.SDK.DetailedSDKException")
                        {
                            var type = ex.GetType();
                            var message = type.GetProperty("Message")?.GetValue(ex)?.ToString();
                            var details = type.GetProperty("DetailedMessage")?.GetValue(ex)?.ToString();

                            WeyuLogger<MainWindow>.Error($"列印錯誤: {message}\r\n {details}", ex);
                            UpdateLogMessages($"列印錯誤:  {message}\r\n {details}", System.Windows.Media.Brushes.Red);
                        }
                        else
                        {
                            WeyuLogger<MainWindow>.Error($"列印錯誤: {ex.Message}", ex);
                            UpdateLogMessages($"列印錯誤: {ex.Message}", System.Windows.Media.Brushes.Red);
                        }
                    });
                }
                finally
                {
                   
                    printEngine.Shutdown();
                }
            });
            Dispatcher.Invoke(() =>
            {
                UpdateLogMessages($"列印結束");
            });
            SetBusy(false);

        }

        private BitmapImage BitmapToImageSource(Bitmap bitmap)
        {
            using (MemoryStream memory = new MemoryStream())
            {
                bitmap.Save(memory, ImageFormat.Png);
                memory.Position = 0;

                BitmapImage bitmapImage = new BitmapImage();
                bitmapImage.BeginInit();
                bitmapImage.StreamSource = memory;
                bitmapImage.CacheOption = BitmapCacheOption.OnLoad;
                bitmapImage.EndInit();
                return bitmapImage;
            }
        }

        private void LoadPrinters()
        {
            PrintServer printServer = new PrintServer();
            PrintQueueCollection printQueues = printServer.GetPrintQueues(new[] { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections });

            foreach (PrintQueue printer in printQueues)
            {
                cmbPrinter.Items.Add(printer.Name);
            }

            // 設定預設印表機
            PrintQueue defaultPrinter = LocalPrintServer.GetDefaultPrintQueue();
            PrintQueue tecPrinter = printQueues.FirstOrDefault(p => p.Name.ToUpper().Contains("TEC"));
            if (tecPrinter!=null)
                cmbPrinter.SelectedItem = tecPrinter.Name;
            else
                cmbPrinter.SelectedItem = defaultPrinter.Name;
        }

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern bool LogonUser(
            string lpszUsername,
            string lpszDomain,
            string lpszPassword,
            int dwLogonType,
            int dwLogonProvider,
            ref IntPtr phToken);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
        private static extern bool CloseHandle(IntPtr handle);

        /// <summary>
        /// 根據產品名稱建立目錄並取得標籤檔路徑。若設定檔有帳密則使用 impersonation，否則以目前登入者身分處理。
        /// </summary>
        /// <param name="productName">產品名稱</param>
        /// <returns>標籤檔案完整路徑</returns>
        /// <exception cref="Exception">當路徑或檔案不存在時拋出例外</exception>
        private List<string> CreateProductDirectoryAndFetchLabel(string productName)
        {
            var files=new List<string>();
            if (productName==String.Empty)
                return files;
            string labelRootPath = ConfigurationManager.AppSettings["LabelRootPath"];
            if (string.IsNullOrEmpty(labelRootPath))
                throw new Exception("設定檔中未找到 LabelRootPath 設定值。");

            string username = ConfigurationManager.AppSettings["WatcherUser"];
            string password = ConfigurationManager.AppSettings["WatcherPassword"];

            IntPtr userToken = IntPtr.Zero;
            WindowsImpersonationContext context = null;

            try
            {
                // 若帳號與密碼皆設定，使用 impersonation
                if (!string.IsNullOrEmpty(username) && !string.IsNullOrEmpty(password))
                {
                    if (!LogonUser(username, ".", password, 2, 0, ref userToken))
                    {
                        int errorCode = Marshal.GetLastWin32Error();
                        throw new Exception($"授權失敗，請檢查帳號和密碼。錯誤碼: {errorCode}");
                    }

                    var windowsIdentity = new WindowsIdentity(userToken);
                    context = windowsIdentity.Impersonate();
                }


                // 建立產品資料夾
                string productDirectory = Path.Combine(labelRootPath, productName);
                if (!Directory.Exists(productDirectory))
                    Directory.CreateDirectory(productDirectory);
                
             
                if (Directory.Exists(productDirectory))
                {
                    files = Directory.GetFiles(productDirectory, "*.*lbl")
                                         .Select(f => System.IO.Path.GetFullPath(f))
                                         .ToList();
                    if (files.Count==0)
                    {
                        Dispatcher.Invoke(() =>
                        {
                            WeyuLogger<MainWindow>.Error($"{productDirectory} 目錄下，找不到標籤檔案");
                            UpdateLogMessages($"{productDirectory} 目錄下，找不到標籤檔案", System.Windows.Media.Brushes.Red);
                        });
                    }
                        
                   
                }
                
                return files ;
            }
            finally
            {
                context?.Undo();
                if (userToken != IntPtr.Zero)
                    CloseHandle(userToken);
            }
        }
        // 定義一個描述用的類別，包含顯示文字與顏色
        public class DescriptionItem
        {
            public string Text { get; set; }
            public System.Windows.Media.Brush Foreground { get; set; }
        }
        private void LoadProductData(string fileName)
        {
            try
            {
                lstDescription.Items.Clear(); // 清除之前的描述項目
                string json = File.ReadAllText(fileName);
                _printGroupSet = JsonConvert.DeserializeObject<PrintGroupSet>(json);

                // 切回 UI 執行緒設定 UI 元件
                Dispatcher.Invoke(() =>
                {
                    if (_printGroupSet == null)
                    {
                        UpdateLogMessages($"載入產品資料失敗，請檢查 {fileName} 檔案格式", System.Windows.Media.Brushes.Red);
                        return;
                    }
                    int lineCount=0;
                    int printCount=0;
                    int groupCount=0;
                    _printGroupSet.PrintGroups.ForEach(pg =>
                    {
                        groupCount++;
                        printCount+=pg.PrintCount;
                        if (pg.Descriptions != null)
                        {
                            foreach (var kv in pg.Descriptions)
                            {
                                lineCount++;
                                if (!string.IsNullOrEmpty(kv.Key) && !string.IsNullOrEmpty(kv.Value))
                                {
                                     // 根據 groupCount 奇偶決定字色
                                    System.Windows.Media.Brush fg = (groupCount % 2 == 0) ? System.Windows.Media.Brushes.Blue :  System.Windows.Media.Brushes.Black;
                                    lstDescription.Items.Add(new DescriptionItem
                                    {
                                        Text = $"[{lineCount}] {kv.Key}: {kv.Value}",
                                        Foreground = fg
                                    });
                                }
                            }
                        }
                    });
                
                    txtCopies.Text = printCount.ToString();
                });
            }
            catch (Exception ex)
            {
                Dispatcher.Invoke(() =>
                {
                    WeyuLogger<MainWindow>.Error($"發生錯誤: {ex.Message}", ex);
                    UpdateLogMessages($"載入產品發生錯誤: {ex.Message}", System.Windows.Media.Brushes.Red);
               });
            }
        }

       
    }
}
