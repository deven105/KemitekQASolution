using iTextSharp.text.pdf;
using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data.Common;
using System.Diagnostics;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Transactions;
using System.Windows.Xps.Packaging;
using WeyuCore_H5;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;
using WeyuFileParserForSPC.Parsers.SPCPDF;
using static iTextSharp.text.pdf.AcroFields;

namespace WeyuSPCService
{

    /// <summary>
    /// 提供檔案解析服務的類別。
    /// </summary>
    public partial class FileParseService
    {
        /// <summary>
        /// 定義支援的檔案格式。
        /// </summary>
        private enum FileFormat
        {
            /// <summary>
            /// Excel 格式。
            /// </summary>
            Excel,
            /// <summary>
            /// PDF 格式。
            /// </summary>
            PDF,
            /// <summary>
            /// OXPS 格式。
            /// </summary>
            OXPS,
            /// <summary>
            /// XPS 格式。
            /// </summary>
            XPS,
            /// <summary>
            /// PDF_XPS 格式。
            /// </summary>
            PDF_XPS,
            /// <summary>
            /// Text 格式。
            /// </summary>
            Text,
            /// <summary>
            /// CSV 格式。
            /// </summary>
            Csv,
        }

        /// <summary>
        /// 表示檔案的設定資訊。
        /// </summary>
        private class FileConfig
        {
            /// <summary>
            /// 設備名稱。
            /// </summary>
            public string EquipmentName { get; set; }

            /// <summary>
            /// 檔案格式，預設為 Excel。
            /// </summary>
            public FileFormat FileFormat { get; set; } = FileFormat.Excel;

            /// <summary>
            /// 檔案量測的解析類型。
            /// </summary>
            public string DataParseType { get; set; }

            /// <summary>
            /// SPCGroup 的對應。
            /// </summary>
            public string SPCGroupName { get; set; } = "JSR-OQC(Analysis)";
            /// <summary>
            /// 是否多檔案解析。
            /// </summary>
            public bool IsMultiFile { get; set; } = false;
            /// <summary>
            /// 是否為金屬檔案。
            /// </summary>
            public bool IsMatel { get; set; } = false;

            /// <summary>
            /// 是否為HPLC檔案。
            /// </summary>
            public bool IsHPLC { get; set; } = false;
            /// <summary>
            /// 是否為ADJ檔案。
            /// </summary>
            public bool IsAdj { get; set; } = false;
            /// <summary>
            /// 是否為FILL檔案。
            /// </summary>
            public bool IsFill { get; set; } = false;

        }

        private readonly WeyuDBContext _dbContext;
        private DCMateService _dcMateService;
        private JSRService _jsrService;
        /// <summary>
        /// 多批處理的實際相依檔案，包含 oxps 對應產生的暫存檔。
        /// </summary>
        public string PairedFilePath { get; set; }
        /// <summary>
        /// 針對原始檔案 oxps 變更為 PDF。
        /// </summary>
        public bool oxpsFileChanged { get; set; }
        /// <summary>
        /// 初始化 <see cref="FileParseService"/> 類別的新執行個體。
        /// </summary>
        /// <param name="dbContext">資料庫上下文。</param>
        /// <param name="dcMateService">DCMate 服務。</param>
        /// <param name="jsrService">JSR 服務。</param>
        public FileParseService(WeyuDBContext dbContext, DCMateService dcMateService, JSRService jsrService)
        {
            _dbContext = dbContext;
            _dcMateService = dcMateService;
            _jsrService = jsrService;
        }

        /// <summary>
        /// 解析指定的檔案。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="log">記錄解析過程的日誌物件。</param>
        /// <param name="tempPairedFilePath">暫存的配對檔案路徑。</param>
        /// <returns>解析的行數。</returns>
        public int Parse(string filePath, LogEntry log ,ref string tempPairedFilePath)
        {
            
            var parsedRows = new List<ParseRowData>();
            IDocParseType docType = null;
            FileConfig fileConfig = null;
            try
            {
                // 假設設定檔是 JSON 格式，並且放置在文件目錄下
                var docDirectory = Path.GetDirectoryName(filePath);
                var configFilePath = Path.Combine(docDirectory, "config.json");
                if (File.Exists(configFilePath))
                {
                    // 檢查檔案是否在處理中
                    if (FileProcessingManager.IsFileProcessing(filePath))
                    {
                        log.SubMessages.Add(new LogDetail { Message = $"⚠️ 檔案 {Path.GetFileName(filePath)} 正在被處理中，跳過此次操作" });
                        return 0;
                    }

                    var configContent = File.ReadAllText(configFilePath);
                    fileConfig = JsonConvert.DeserializeObject<FileConfig>(configContent);
                    if (IsFileFormatMatch(filePath, fileConfig.FileFormat) == false)
                    {
                        log.SubMessages.Add(new LogDetail { Message = $"⚠️ 檔案格式不符合設定檔，跳過此次操作" });
                        return 0;
                    }
                    //單檔解析
                    if (fileConfig.IsMultiFile == false)
                    {
                        // 將檔案加入處理清單 - 使用 FileProcessingManager 而不是 MainWindow
                        FileProcessingManager.AddFileToProcessingList(filePath, "SPCWorker");
                        if (fileConfig.FileFormat == FileFormat.Excel)
                        {
                            Application excelApp = null;
                            Workbook workbook = null;
                            Process excelProcess = null;

                            int excelProcessId = -1;
                            try
                            {
                                // 根據設定檔決定載入的實體
                                docType = GetExcelParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    excelApp = new Application();

                                    // 取得新啟動的 Excel 進程
                                    excelProcess = Process.GetProcessesByName("EXCEL").OrderByDescending(p => p.StartTime).FirstOrDefault();

                                    if (excelProcess != null)
                                    {
                                        excelProcessId = excelProcess.Id;
                                    }
                                    log.SubMessages.Add(new LogDetail { Message = $"開啟 Excel Process ID: {excelProcessId} {filePath}", Type = LogType.Info });

                                    workbook = excelApp.Workbooks.Open(filePath);
                                    List<object> workbooks = new List<object>();
                                    workbooks.Add(workbook);
                                    parsedRows = docType.Parse((List<object>)workbooks, log, fileConfig.SPCGroupName);
                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.Lot} - {item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"未取得 ExcelParseType 設定，請檢查 config.json 檔案", Type = LogType.Info });
                                }
                            }
                            catch (Exception ex)
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"Parse Excel Process ID: {excelProcessId} {filePath} 失敗：{ex.Message}", Type = LogType.Error });
                            }
                            finally
                            {
                                // 清理 COM 資源，否則會殘留 Excel Process
                                workbook?.Close(false);
                                excelApp?.Quit();

                                if (workbook != null) Marshal.ReleaseComObject(workbook);
                                if (excelApp != null) Marshal.ReleaseComObject(excelApp);

                                GC.Collect();
                                GC.WaitForPendingFinalizers();
                                // 確保 Excel 完全關閉
                                if (excelProcess != null && !excelProcess.HasExited)
                                {
                                    excelProcess.Kill();
                                    excelProcess.WaitForExit();
                                }
                                log.SubMessages.Add(new LogDetail { Message = $"關閉 Excel Process ID: {excelProcessId} {filePath}", Type = LogType.Info });
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.PDF)
                        {
                            // 根據設定檔決定載入的實體
                            docType = GetPDFParseTypeFromConfig(filePath, fileConfig);
                            if (docType != null)
                            {
                                PdfReader pdfReader = new PdfReader(filePath);
                                List<object> pdfReaders = new List<object>();
                                try
                                {
                                    pdfReaders.Add(pdfReader);
                                    parsedRows = docType.Parse(pdfReaders, log, fileConfig.SPCGroupName);
                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                }
                                finally
                                {
                                    pdfReader?.Close();

                                    GC.Collect();
                                    GC.WaitForPendingFinalizers();
                                }
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.XPS)
                        {
                            string actualFilePath = filePath;
                            string tempPdfPath = null;

                            try
                            {
                                if (Path.GetExtension(filePath).Equals(".oxps", StringComparison.OrdinalIgnoreCase))
                                {
                                    log.SubMessages.Add(new LogDetail { Message = "偵測到 OXPS 檔案，進行 GhostXPS 轉換 PDF 處理", Type = LogType.Info });

                                    string tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
                                    Directory.CreateDirectory(tempDir);
                                    var sourceDir = Path.GetDirectoryName(filePath) ?? ".";
                                    foreach (var configFile in Directory.GetFiles(sourceDir, "*config.json", SearchOption.TopDirectoryOnly))
                                    {
                                        var destPath = Path.Combine(tempDir, Path.GetFileName(configFile));
                                        File.Copy(configFile, destPath, true);
                                        log.SubMessages.Add(new LogDetail { Message = $"已複製 {Path.GetFileName(configFile)} 到暫存目錄：{destPath}", Type = LogType.Info });
                                    }
                                    // 建立暫存 PDF 檔案路徑
                                    tempPdfPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(filePath) + ".pdf");

                                    actualFilePath = tempPdfPath;
                                    if (!File.Exists(filePath))
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"檔案不存在：{filePath}", Type = LogType.Error });
                                        return -1;
                                    }
                                    // 假設 gxps.exe 與應用程式在同一目錄
                                    string gxpsExePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gxps.exe");

                                    // 建立命令列參數
                                    string arguments = $"-sDEVICE=pdfwrite -o \"{tempPdfPath}\" \"{filePath}\"";

                                    // 執行 gxps
                                    var process = new Process
                                    {
                                        StartInfo = new ProcessStartInfo
                                        {
                                            FileName = gxpsExePath,
                                            Arguments = arguments,
                                            CreateNoWindow = true,
                                            UseShellExecute = false,
                                            RedirectStandardOutput = true,
                                            RedirectStandardError = true
                                        }
                                    };

                                    try
                                    {
                                        process.Start();
                                        string output = process.StandardOutput.ReadToEnd();
                                        string error = process.StandardError.ReadToEnd();
                                        process.WaitForExit();

                                        if (process.ExitCode == 0)
                                        {
                                            actualFilePath = tempPdfPath;
                                            log.SubMessages.Add(new LogDetail { Message = $"OXPS 轉為 PDF 完成：{tempPdfPath}", Type = LogType.Info });
                                            // 根據設定檔決定載入的pdf實體
                                            docType = GetPDFParseTypeFromConfig(actualFilePath, fileConfig);
                                            if (docType != null)
                                            {
                                                PdfReader pdfReader = new PdfReader(actualFilePath);
                                                List<object> pdfReaders = new List<object>();
                                                try
                                                {
                                                    pdfReaders.Add(pdfReader);
                                                    parsedRows = docType.Parse(pdfReaders, log, fileConfig.SPCGroupName);
                                                    foreach (var item in parsedRows)
                                                    {
                                                        log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                                    }
                                                }
                                                catch (Exception ex)
                                                {
                                                    log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                                }
                                                finally
                                                {
                                                    pdfReader?.Close();

                                                    GC.Collect();
                                                    GC.WaitForPendingFinalizers();
                                                }
                                            }

                                        }
                                        else
                                        {
                                            log.SubMessages.Add(new LogDetail { Message = $"GhostXPS 執行失敗，錯誤碼 {process.ExitCode}，訊息：{error}", Type = LogType.Error });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"執行 GhostXPS 轉換時發生例外：{ex.Message}", Type = LogType.Error });
                                    }

                                }
                                else
                                {
                                    // 根據設定檔決定載入的xps實體
                                    docType = GetXPSParseTypeFromConfig(actualFilePath, fileConfig);
                                    if (docType != null)
                                    {
                                        using (XpsDocument xpsReader = new XpsDocument(actualFilePath, FileAccess.Read))
                                        {
                                            List<object> xpsReaders = new List<object> { xpsReader };
                                            parsedRows = docType.Parse(xpsReaders, log, fileConfig.SPCGroupName);
                                            foreach (var item in parsedRows)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                            }
                                        }
                                    }
                                }
                            }
                            finally
                            {
                                // 自動清除暫存 PDF 檔
                                if (!string.IsNullOrEmpty(tempPdfPath))
                                {
                                    try
                                    {
                                        File.Delete(tempPdfPath);
                                        Directory.Delete(Path.GetDirectoryName(tempPdfPath), true);
                                        log.SubMessages.Add(new LogDetail { Message = $"已刪除暫存 PDF 檔案與目錄：{tempPdfPath}", Type = LogType.Info });
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"刪除暫存檔案失敗：{ex.Message}", Type = LogType.Warn });
                                    }
                                }
                            }

                        }
                        else if (fileConfig.FileFormat == FileFormat.OXPS)
                        {
                            string actualFilePath = filePath;
                            string tempPdfPath = null;

                            try
                            {
                                if (Path.GetExtension(filePath).Equals(".oxps", StringComparison.OrdinalIgnoreCase) || (Path.GetExtension(filePath).Equals(".xps", StringComparison.OrdinalIgnoreCase)))
                                {
                                    log.SubMessages.Add(new LogDetail { Message = "偵測到 OXPS 檔案，進行 GhostXPS 轉換 PDF 處理", Type = LogType.Info });

                                    string tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
                                    Directory.CreateDirectory(tempDir);
                                    var sourceDir = Path.GetDirectoryName(filePath) ?? ".";
                                    foreach (var configFile in Directory.GetFiles(sourceDir, "*config.json", SearchOption.TopDirectoryOnly))
                                    {
                                        var destPath = Path.Combine(tempDir, Path.GetFileName(configFile));
                                        File.Copy(configFile, destPath, true);
                                        log.SubMessages.Add(new LogDetail { Message = $"已複製 {Path.GetFileName(configFile)} 到暫存目錄：{destPath}", Type = LogType.Info });
                                    }
                                    // 建立暫存 PDF 檔案路徑
                                    tempPdfPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(filePath) + ".pdf");

                                    actualFilePath = tempPdfPath;
                                    if (!File.Exists(filePath))
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"檔案不存在：{filePath}", Type = LogType.Error });
                                        return -1;
                                    }
                                    // 假設 gxps.exe 與應用程式在同一目錄
                                    string gxpsExePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gxps.exe");

                                    // 建立命令列參數
                                    string arguments = $"-sDEVICE=pdfwrite -o \"{tempPdfPath}\" \"{filePath}\"";

                                    // 執行 gxps
                                    var process = new Process
                                    {
                                        StartInfo = new ProcessStartInfo
                                        {
                                            FileName = gxpsExePath,
                                            Arguments = arguments,
                                            CreateNoWindow = true,
                                            UseShellExecute = false,
                                            RedirectStandardOutput = true,
                                            RedirectStandardError = true
                                        }
                                    };

                                    try
                                    {
                                        process.Start();
                                        string output = process.StandardOutput.ReadToEnd();
                                        string error = process.StandardError.ReadToEnd();
                                        process.WaitForExit();

                                        if (process.ExitCode == 0)
                                        {
                                            actualFilePath = tempPdfPath;
                                            log.SubMessages.Add(new LogDetail { Message = $"OXPS 轉為 PDF 完成：{tempPdfPath}", Type = LogType.Info });
                                            // 根據設定檔決定載入的pdf實體
                                            docType = GetPDFParseTypeFromConfig(actualFilePath, fileConfig);
                                            if (docType != null)
                                            {
                                                PdfReader pdfReader = new PdfReader(actualFilePath);
                                                List<object> pdfReaders = new List<object>();
                                                try
                                                {
                                                    pdfReaders.Add(pdfReader);
                                                    parsedRows = docType.Parse(pdfReaders, log, fileConfig.SPCGroupName);
                                                    foreach (var item in parsedRows)
                                                    {
                                                        log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                                    }
                                                }
                                                catch (Exception ex)
                                                {
                                                    log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                                }
                                                finally
                                                {
                                                    pdfReader?.Close();

                                                    GC.Collect();
                                                    GC.WaitForPendingFinalizers();
                                                }
                                            }

                                        }
                                        else
                                        {
                                            log.SubMessages.Add(new LogDetail { Message = $"GhostXPS 執行失敗，錯誤碼 {process.ExitCode}，訊息：{error}", Type = LogType.Error });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"執行 GhostXPS 轉換時發生例外：{ex.Message}", Type = LogType.Error });
                                    }

                                }
                                else
                                {
                                    // 根據設定檔決定載入的xps實體
                                    docType = GetXPSParseTypeFromConfig(actualFilePath, fileConfig);
                                    if (docType != null)
                                    {
                                        using (XpsDocument xpsReader = new XpsDocument(actualFilePath, FileAccess.Read))
                                        {
                                            List<object> xpsReaders = new List<object> { xpsReader };
                                            parsedRows = docType.Parse(xpsReaders, log, fileConfig.SPCGroupName);
                                            foreach (var item in parsedRows)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                            }
                                        }
                                    }
                                }
                            }
                            finally
                            {
                                // 自動清除暫存 PDF 檔
                                if (!string.IsNullOrEmpty(tempPdfPath))
                                {
                                    try
                                    {
                                        File.Delete(tempPdfPath);
                                        Directory.Delete(Path.GetDirectoryName(tempPdfPath), true);
                                        log.SubMessages.Add(new LogDetail { Message = $"已刪除暫存 PDF 檔案與目錄：{tempPdfPath}", Type = LogType.Info });
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"刪除暫存檔案失敗：{ex.Message}", Type = LogType.Warn });
                                    }
                                }
                            }

                        }
                        else if (fileConfig.FileFormat == FileFormat.PDF_XPS)
                        {
                            // 根據設定檔決定載入的實體
                            string extension = Path.GetExtension(filePath);
                            if (extension.ToLower() == ".xps")
                            {
                                try
                                {
                                    // 根據設定檔決定載入的實體
                                    docType = GetXPSParseTypeFromConfig(filePath, fileConfig);
                                    if (docType != null)
                                    {
                                        using (XpsDocument xpsReader = new XpsDocument(filePath, FileAccess.Read))
                                        {
                                            List<object> xpsReaders = new List<object> { xpsReader };
                                            parsedRows = docType.Parse(xpsReaders, log, fileConfig.SPCGroupName);
                                            foreach (var item in parsedRows)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                            }
                                        }
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"Parse xps: {filePath} 失敗：{ex.Message}", Type = LogType.Error });
                                }

                                

                            }
                            if (extension.ToLower() == ".pdf")
                            {
                                // 根據設定檔決定載入的實體
                                docType = GetPDFParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    PdfReader pdfReader = new PdfReader(filePath);
                                    List<object> pdfReaders = new List<object>();
                                    pdfReaders.Add(pdfReader);
                                    parsedRows = docType.Parse((List<object>)pdfReaders, log, fileConfig.SPCGroupName);
                                    parsedRows = docType.Parse(pdfReaders, log, fileConfig.SPCGroupName);
                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                            }
                            if (extension.ToLower() == ".oxps")
                            {
                                string actualFilePath = filePath;
                                string tempPdfPath = null;
                                                              
                                log.SubMessages.Add(new LogDetail { Message = "偵測到 OXPS 檔案，進行 GhostXPS 轉換 PDF 處理", Type = LogType.Info });

                                string tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
                                Directory.CreateDirectory(tempDir);
                                var sourceDir = Path.GetDirectoryName(filePath) ?? ".";
                                foreach (var configFile in Directory.GetFiles(sourceDir, "*config.json", SearchOption.TopDirectoryOnly))
                                {
                                    var destPath = Path.Combine(tempDir, Path.GetFileName(configFile));
                                    File.Copy(configFile, destPath, true);
                                    log.SubMessages.Add(new LogDetail { Message = $"已複製 {Path.GetFileName(configFile)} 到暫存目錄：{destPath}", Type = LogType.Info });
                                }
                                // 建立暫存 PDF 檔案路徑
                                tempPdfPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(filePath) + ".pdf");

                                actualFilePath = tempPdfPath;
                                // 假設 gxps.exe 與應用程式在同一目錄
                                string gxpsExePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gxps.exe");

                                // 建立命令列參數
                                string arguments = $"-sDEVICE=pdfwrite -o \"{tempPdfPath}\" \"{filePath}\"";

                                // 執行 gxps
                                var process = new Process
                                {
                                    StartInfo = new ProcessStartInfo
                                    {
                                        FileName = gxpsExePath,
                                        Arguments = arguments,
                                        CreateNoWindow = true,
                                        UseShellExecute = false,
                                        RedirectStandardOutput = true,
                                        RedirectStandardError = true
                                    }
                                };

                                try
                                {
                                    process.Start();
                                    string output = process.StandardOutput.ReadToEnd();
                                    string error = process.StandardError.ReadToEnd();
                                    process.WaitForExit();

                                    if (process.ExitCode == 0)
                                    {
                                        actualFilePath = tempPdfPath;
                                        log.SubMessages.Add(new LogDetail { Message = $"OXPS 轉為 PDF 完成：{tempPdfPath}", Type = LogType.Info });
                                        // 根據設定檔決定載入的pdf實體
                                        docType = GetPDFParseTypeFromConfig(actualFilePath, fileConfig);
                                        if (docType != null)
                                        {
                                            PdfReader pdfReader = new PdfReader(actualFilePath);
                                            List<object> pdfReaders = new List<object>();
                                            try
                                            {
                                                pdfReaders.Add(pdfReader);
                                                parsedRows = docType.Parse(pdfReaders, log, fileConfig.SPCGroupName);
                                                foreach (var item in parsedRows)
                                                {
                                                    log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                            }
                                            finally
                                            {
                                                pdfReader?.Close();

                                                GC.Collect();
                                                GC.WaitForPendingFinalizers();
                                            }
                                        }

                                    }
                                    else
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"GhostXPS 執行失敗，錯誤碼 {process.ExitCode}，訊息：{error}", Type = LogType.Error });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"執行 GhostXPS 轉換時發生例外：{ex.Message}", Type = LogType.Error });
                                }
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.Text || fileConfig.FileFormat == FileFormat.Csv)
                        {
                            // 根據設定檔決定載入的實體
                            docType = GetTextParseTypeFromConfig(filePath, fileConfig);
                            if (docType != null)
                            {
                                try
                                {
                                    // 對於文字檔案，直接傳入檔案路徑
                                    List<object> textFiles = new List<object> { filePath };
                                    parsedRows = docType.Parse(textFiles, log, fileConfig.SPCGroupName);
                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.Lot} - {item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"Parse Text 失敗：{ex.Message}", Type = LogType.Error });
                                }
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"未取得 TextParseType 設定，請檢查 config.json 檔案", Type = LogType.Info });
                            }
                        }
                        // 處理完成，從清單移除，標記成功
                        FileProcessingManager.RemoveFileFromProcessingList(filePath, true);
                    }
                    else//多檔解析
                    {
                        if (fileConfig.FileFormat == FileFormat.Excel)
                        {
                            List<Application> excelApps = new List<Application>();
                            List<Workbook> workbooks = new List<Workbook>();
                            List<Process> excelProcesses = new List<Process>();

                            try
                            {
                                // 根據設定檔決定載入的實體
                                docType = GetExcelParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    string dir = Path.GetDirectoryName(filePath) ?? ".";
                                    string fileName = Path.GetFileName(filePath);

                                    var match = Regex.Match(fileName,
                                   @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xls|xlsx)$",
                                    RegexOptions.IgnoreCase);

                                    if (match.Success)
                                    {
                                        string prefix = match.Groups["prefix"].Value;
                                        string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                        string version = match.Groups["ver"].Value;

                                        var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                            .Select(f => Path.GetFileName(f).Trim())
                                            .Where(f =>
                                            {
                                                var m = Regex.Match(f,
                                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xls|xlsx)$",
                                                    RegexOptions.IgnoreCase);
                                                return m.Success
                                                    && m.Groups["prefix"].Value == prefix
                                                    && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                    && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                            })
                                            .ToList();

                                        if (matchedFiles.Count < 1)
                                            return -1;

                                        var allFiles = new[] { fileName }
                                           .Concat(matchedFiles)
                                           .Select(f => new FileInfo(Path.Combine(dir, f)))
                                           .OrderBy(f =>
                                           {
                                               var name = Path.GetFileName(f.FullName);
                                               var m = Regex.Match(name,
                                                   @"[.-](?<ver>n?\d+)\.(xls|xlsx)$", RegexOptions.IgnoreCase);
                                               if (m.Success)
                                               {
                                                   string verStr = m.Groups["ver"].Value;
                                                   if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                       int.TryParse(verStr.Substring(1), out int nVer))
                                                   {
                                                       return 1000 + nVer;
                                                   }
                                                   else if (int.TryParse(verStr, out int ver))
                                                   {
                                                       return ver;
                                                   }
                                               }
                                               return int.MaxValue;
                                           });


                                        docType.Files.Clear();
                                        docType.Files.AddRange(allFiles);
                                        this.PairedFilePath = allFiles
                                            .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                    }
                                    else
                                    {
                                        Console.WriteLine("檔名格式不符合預期。");
                                    }
                                    // 將檔案加入處理清單
                                    docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));


                                    foreach (var fileInfo in docType.Files)
                                    {

                                        var excelApp = new Application();
                                        excelApps.Add(excelApp);

                                        // 取得新啟動的 Excel 進程
                                        var excelProcess = Process.GetProcessesByName("EXCEL").OrderByDescending(p => p.StartTime).FirstOrDefault();
                                        if (excelProcess != null)
                                        {
                                            excelProcesses.Add(excelProcess);
                                            log.SubMessages.Add(new LogDetail { Message = $"開啟 Excel Process ID: {excelProcess.Id} {fileInfo.FullName}", Type = LogType.Info });
                                        }

                                        var workbook = excelApp.Workbooks.Open(fileInfo.FullName);
                                        workbooks.Add(workbook);
                                    }

                                    // 將所有 Workbooks 傳入進行解析
                                    parsedRows = docType.Parse(workbooks.Cast<object>().ToList(), log, fileConfig.SPCGroupName);
                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.Lot} - {item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"未取得 ExcelParseType 設定，請檢查 config.json 檔案", Type = LogType.Info });
                                }
                            }
                            catch (Exception ex)
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"Parse Excel 失敗：{ex.Message}", Type = LogType.Error });
                            }
                            finally
                            {
                                // 清理 COM 資源，否則會殘留 Excel Process
                                foreach (var workbook in workbooks)
                                {
                                    workbook?.Close(false);
                                    if (workbook != null) Marshal.ReleaseComObject(workbook);
                                }

                                foreach (var excelApp in excelApps)
                                {
                                    excelApp?.Quit();
                                    if (excelApp != null) Marshal.ReleaseComObject(excelApp);
                                }

                                GC.Collect();
                                GC.WaitForPendingFinalizers();

                                // 確保所有 Excel 完全關閉
                                foreach (var excelProcess in excelProcesses)
                                {
                                    if (excelProcess != null && !excelProcess.HasExited)
                                    {
                                        excelProcess.Kill();
                                        excelProcess.WaitForExit();
                                        log.SubMessages.Add(new LogDetail { Message = $"關閉 Excel Process ID: {excelProcess.Id}", Type = LogType.Info });
                                    }
                                }

                                // 處理完成，從清單移除，標記成功
                                docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));

                            }

                        }
                        else if (fileConfig.FileFormat == FileFormat.PDF)
                        {
                            // 根據設定檔決定載入的實體
                            docType = GetPDFParseTypeFromConfig(filePath, fileConfig);
                            if (docType != null)
                            {
                                string dir = Path.GetDirectoryName(filePath) ?? ".";
                                string fileName = Path.GetFileName(filePath);

                                var match = Regex.Match(fileName,
                                    // 將 "-填充口" 視為可忽略，正則表達式需允許此段可選
                                    @"^(?<prefix>[A-Z0-9]+)(?:-填充口)?(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                RegexOptions.IgnoreCase);

                                if (match.Success)
                                {

                                    string prefix = match.Groups["prefix"].Value;
                                    string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                    string version = match.Groups["ver"].Value;

                                    var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                        .Select(f => Path.GetFileName(f).Trim())
                                        .Where(f =>
                                        {
                                            var m = Regex.Match(f,
                                                @"^(?<prefix>[A-Z0-9]+)(?:-填充口)?(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                RegexOptions.IgnoreCase);
                                            return m.Success
                                                && m.Groups["prefix"].Value == prefix
                                                && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                        })
                                        .ToList();

                                    if (matchedFiles.Count < 1)
                                        return -1;
                                    //foreach (var f in matchedFiles)
                                    //{
                                    //    // 比較 f 檔名是否小於 fileName（字典序）
                                    //    if (String.Compare(Path.GetFileName(f), fileName, StringComparison.OrdinalIgnoreCase) < 0)
                                    //    {
                                    //        // 若 f 檔名小於 fileName，則直接退出 Parse
                                    //        this.PairedFilePath = f;
                                    //    }
                                    //}
                                    var allFiles = new[] { fileName }
                                       .Concat(matchedFiles)
                                       .Select(f => new FileInfo(Path.Combine(dir, f)))
                                       .OrderBy(f =>
                                       {
                                           var name = Path.GetFileName(f.FullName);
                                           var m = Regex.Match(name,
                                               @"[.-](?<ver>n?\d+)\.(pdf)$", RegexOptions.IgnoreCase);
                                           if (m.Success)
                                           {
                                               string verStr = m.Groups["ver"].Value;
                                               if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                   int.TryParse(verStr.Substring(1), out int nVer))
                                               {
                                                   return 1000 + nVer;
                                               }
                                               else if (int.TryParse(verStr, out int ver))
                                               {
                                                   return ver;
                                               }
                                           }
                                           return int.MaxValue;
                                       });


                                    docType.Files.Clear();
                                    docType.Files.AddRange(allFiles);
                                    this.PairedFilePath = allFiles
                                        .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                }
                                else
                                {
                                    Console.WriteLine("檔名格式不符合預期。");
                                }
                                // 將檔案加入處理清單
                                docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                List<PdfReader> pdfReaders = new List<PdfReader>();
                                try
                                {
                                    foreach (var fileInfo in docType.Files)
                                    {
                                        pdfReaders.Add(new PdfReader(fileInfo.FullName));
                                    }

                                    parsedRows = docType.Parse(pdfReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);

                                    foreach (var item in parsedRows)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                }
                                finally
                                {
                                    // 確保釋放 PdfReader 資源
                                    foreach (var reader in pdfReaders)
                                    {
                                        reader.Close();
                                    }
                                    // 處理完成，從清單移除，標記成功
                                    docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));
                                }
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.XPS)
                        {
                            string actualFilePath = filePath;
                            string tempPdfPath = null;
                            if (Path.GetExtension(filePath).Equals(".oxps", StringComparison.OrdinalIgnoreCase))
                            {
                                log.SubMessages.Add(new LogDetail { Message = "偵測到 OXPS 檔案，進行 GhostXPS 轉換 PDF 處理", Type = LogType.Info });

                                var lotName = Path.GetFileNameWithoutExtension(filePath).Split('-').FirstOrDefault();
                                string tempDir = Path.Combine(Path.GetTempPath(), lotName);
                                Directory.CreateDirectory(tempDir);
                                var sourceDir = Path.GetDirectoryName(filePath) ?? ".";
                                foreach (var configFile in Directory.GetFiles(sourceDir, "*config.json", SearchOption.TopDirectoryOnly))
                                {
                                    var destPath = Path.Combine(tempDir, Path.GetFileName(configFile));
                                    File.Copy(configFile, destPath, true);
                                    log.SubMessages.Add(new LogDetail { Message = $"已複製 {Path.GetFileName(configFile)} 到暫存目錄：{destPath}", Type = LogType.Info });
                                }
                                // 我要把actualFilePath 目錄下的AnalyzerMultipliers.json複製到 tempDir

                                var analyzerMultipliersPath = Path.Combine(sourceDir, "AnalyzerMultipliers.json");
                                if (File.Exists(analyzerMultipliersPath))
                                {
                                    string destPath = Path.Combine(tempDir, "AnalyzerMultipliers.json");
                                    File.Copy(analyzerMultipliersPath, destPath, true);
                                    log.SubMessages.Add(new LogDetail { Message = $"已複製 AnalyzerMultipliers.json 到暫存目錄：{destPath}", Type = LogType.Info });
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"找不到 AnalyzerMultipliers.json 檔案，無法複製到暫存目錄", Type = LogType.Warn });
                                }
                                // 建立暫存 PDF 檔案路徑
                                tempPdfPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(filePath) + ".pdf");
                                //通知外部，裡面已經產生暫存檔案目錄
                                tempPairedFilePath = tempPdfPath;

                                // 假設 gxps.exe 與應用程式在同一目錄
                                string gxpsExePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gxps.exe");

                                // 建立命令列參數
                                string arguments = $"-sDEVICE=pdfwrite -o \"{tempPdfPath}\" \"{filePath}\"";

                                // 執行 gxps
                                var process = new Process
                                {
                                    StartInfo = new ProcessStartInfo
                                    {
                                        FileName = gxpsExePath,
                                        Arguments = arguments,
                                        CreateNoWindow = true,
                                        UseShellExecute = false,
                                        RedirectStandardOutput = true,
                                        RedirectStandardError = true
                                    }
                                };

                                try
                                {
                                    process.Start();
                                    string output = process.StandardOutput.ReadToEnd();
                                    string error = process.StandardError.ReadToEnd();
                                    process.WaitForExit();

                                    if (process.ExitCode == 0)
                                    {
                                        actualFilePath = tempPdfPath;
                                        tempPairedFilePath = tempPdfPath;
                                        log.SubMessages.Add(new LogDetail { Message = $"OXPS 轉為 PDF 完成：{tempPdfPath}", Type = LogType.Info });
                                        // 根據設定檔決定載入的pdf實體
                                        docType = GetPDFParseTypeFromConfig(actualFilePath, fileConfig);
                                        if (docType != null)
                                        {
                                            string dir = Path.GetDirectoryName(actualFilePath) ?? ".";
                                            string fileName = Path.GetFileName(actualFilePath);

                                            var match = Regex.Match(fileName,
                                            @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                RegexOptions.IgnoreCase);

                                            if (match.Success)
                                            {

                                                string prefix = match.Groups["prefix"].Value;
                                                string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                                string version = match.Groups["ver"].Value;

                                                var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                                    .Select(f => Path.GetFileName(f).Trim())
                                                    .Where(f =>
                                                    {
                                                        var m = Regex.Match(f,
                                                            @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                            RegexOptions.IgnoreCase);
                                                        return m.Success
                                                            && m.Groups["prefix"].Value == prefix
                                                            && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                            && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                                    })
                                                    .ToList();

                                                if (matchedFiles.Count < 1)
                                                    return -1;
                                                //取得相同路徑下，檔名結構相同的 Sample 1，與 Sample 2 檔案 
                                                var allFiles = new[] { fileName }
                                                    .Concat(matchedFiles)
                                                    .Select(f => new FileInfo(Path.Combine(dir, f)))
                                                    .OrderBy(f =>
                                                    {
                                                        var name = Path.GetFileName(f.FullName);
                                                        var m = Regex.Match(name,
                                                            @"[.-](?<ver>n?\d+)\.(pdf)$", RegexOptions.IgnoreCase);
                                                        if (m.Success)
                                                        {
                                                            string verStr = m.Groups["ver"].Value;
                                                            if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                                int.TryParse(verStr.Substring(1), out int nVer))
                                                            {
                                                                return 1000 + nVer;
                                                            }
                                                            else if (int.TryParse(verStr, out int ver))
                                                            {
                                                                return ver;
                                                            }
                                                        }
                                                        return int.MaxValue;
                                                    });


                                                docType.Files.Clear();
                                                docType.Files.AddRange(allFiles);//加入批次檔案處理的清單

                                                this.PairedFilePath = allFiles//紀錄與本次檔案處理，成對的檔案
                                                    .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;
                                                this.oxpsFileChanged = true;
                                            }
                                            else
                                            {
                                                Console.WriteLine("檔名格式不符合預期。");
                                            }
                                            // 將檔案加入畫面處理清單
                                            docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                            List<PdfReader> pdfReaders = new List<PdfReader>();
                                            try
                                            {
                                                foreach (var fileInfo in docType.Files)
                                                {
                                                    pdfReaders.Add(new PdfReader(fileInfo.FullName));
                                                }

                                                parsedRows = docType.Parse(pdfReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);
                                                foreach (var item in parsedRows)
                                                {
                                                    log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                            }
                                            finally
                                            {
                                                // 確保釋放 PdfReader 資源
                                                foreach (var reader in pdfReaders)
                                                {
                                                    reader.Close();
                                                }
                                                // 處理完成，從清單移除，標記成功
                                                docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));

                                                GC.Collect();
                                                GC.WaitForPendingFinalizers();

                                                // 自動清除暫存 PDF 檔
                                                if (!string.IsNullOrEmpty(tempPdfPath))
                                                {
                                                    try
                                                    {

                                                        docType.Files.ForEach(p => File.Delete(p.FullName));
                                                        if (Directory.GetFiles(tempDir).Length == 0)
                                                        {
                                                            Directory.Delete(tempDir, true);
                                                            log.SubMessages.Add(new LogDetail { Message = $"已刪除暫存 PDF 檔案與目錄：{tempPdfPath}", Type = LogType.Info });
                                                        }
                                                        else
                                                        {
                                                            log.SubMessages.Add(new LogDetail { Message = $"暫存目錄仍有檔案，未刪除：{tempDir}", Type = LogType.Info });
                                                        }

                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        log.SubMessages.Add(new LogDetail { Message = $"刪除暫存檔案失敗：{ex.Message}", Type = LogType.Warn });
                                                    }
                                                }
                                            }
                                        }

                                    }
                                    else
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"GhostXPS 執行失敗，錯誤碼 {process.ExitCode}，訊息：{error}", Type = LogType.Error });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"執行 GhostXPS 轉換時發生例外：{ex.Message}", Type = LogType.Error });
                                }

                            }
                            else
                            {
                                // XPS 處理邏輯
                                // 根據設定檔決定載入的實體
                                docType = GetXPSParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    string dir = Path.GetDirectoryName(filePath) ?? ".";
                                    string fileName = Path.GetFileName(filePath);

                                    var match = Regex.Match(fileName,
                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                        RegexOptions.IgnoreCase);

                                    if (match.Success)
                                    {

                                        string prefix = match.Groups["prefix"].Value;
                                        string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                        string version = match.Groups["ver"].Value;

                                        var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                            .Select(f => Path.GetFileName(f).Trim())
                                            .Where(f =>
                                            {
                                                var m = Regex.Match(f,
                                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                                    RegexOptions.IgnoreCase);
                                                return m.Success
                                                    && m.Groups["prefix"].Value == prefix
                                                    && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                    && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                            })
                                            .ToList();

                                        if (matchedFiles.Count < 1)
                                            return -1;
                                        //foreach (var f in matchedFiles)
                                        //{
                                        //    // 比較 f 檔名是否小於 fileName（字典序）
                                        //    if (String.Compare(Path.GetFileName(f), fileName, StringComparison.OrdinalIgnoreCase) < 0)
                                        //    {
                                        //        // 若 f 檔名小於 fileName，則直接退出 Parse
                                        //        this.PairedFilePath = f;
                                        //        return -1;
                                        //    }
                                        //}
                                        var allFiles = new[] { fileName }
                                            .Concat(matchedFiles)
                                            .Select(f => new FileInfo(Path.Combine(dir, f)))
                                            .OrderBy(f =>
                                            {
                                                var name = Path.GetFileName(f.FullName);
                                                var m = Regex.Match(name,
                                                    @"[.-](?<ver>n?\d+)\.(xps|oxps)$", RegexOptions.IgnoreCase);
                                                if (m.Success)
                                                {
                                                    string verStr = m.Groups["ver"].Value;
                                                    if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                        int.TryParse(verStr.Substring(1), out int nVer))
                                                    {
                                                        return 1000 + nVer;
                                                    }
                                                    else if (int.TryParse(verStr, out int ver))
                                                    {
                                                        return ver;
                                                    }
                                                }
                                                return int.MaxValue;
                                            });


                                        docType.Files.Clear();
                                        docType.Files.AddRange(allFiles);
                                        this.PairedFilePath = allFiles
                                            .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                    }
                                    else
                                    {
                                        Console.WriteLine("檔名格式不符合預期。");
                                    }
                                    // 將檔案加入處理清單
                                    docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                    List<XpsDocument> xpsReaders = new List<XpsDocument>();
                                    try
                                    {
                                        foreach (var fileInfo in docType.Files)
                                        {
                                            xpsReaders.Add(new XpsDocument(fileInfo.FullName, FileAccess.Read));
                                        }

                                        parsedRows = docType.Parse(xpsReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);

                                        foreach (var item in parsedRows)
                                        {
                                            log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                    }
                                    finally
                                    {
                                        // 確保釋放 PdfReader 資源
                                        foreach (var reader in xpsReaders)
                                        {
                                            reader.Close();
                                        }
                                        // 處理完成，從清單移除，標記成功
                                        docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));

                                    }
                                }
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.OXPS)
                        {
                            string actualFilePath = filePath;
                            string tempPdfPath = null;
                            if (Path.GetExtension(filePath).Equals(".oxps", StringComparison.OrdinalIgnoreCase)|| Path.GetExtension(filePath).Equals(".xps", StringComparison.OrdinalIgnoreCase))
                            {
                                log.SubMessages.Add(new LogDetail { Message = "偵測到 OXPS 檔案，進行 GhostXPS 轉換 PDF 處理", Type = LogType.Info });

                                var lotName = Path.GetFileNameWithoutExtension(filePath).Split('-').FirstOrDefault();
                                string tempDir = Path.Combine(Path.GetTempPath(), lotName);
                                Directory.CreateDirectory(tempDir);
                                var sourceDir = Path.GetDirectoryName(filePath) ?? ".";
                                foreach (var configFile in Directory.GetFiles(sourceDir, "*config.json", SearchOption.TopDirectoryOnly))
                                {
                                    var destPath = Path.Combine(tempDir, Path.GetFileName(configFile));
                                    File.Copy(configFile, destPath, true);
                                    log.SubMessages.Add(new LogDetail { Message = $"已複製 {Path.GetFileName(configFile)} 到暫存目錄：{destPath}", Type = LogType.Info });
                                }
                                // 我要把actualFilePath 目錄下的AnalyzerMultipliers.json複製到 tempDir

                                var analyzerMultipliersPath = Path.Combine(sourceDir, "AnalyzerMultipliers.json");
                                if (File.Exists(analyzerMultipliersPath))
                                {
                                    string destPath = Path.Combine(tempDir, "AnalyzerMultipliers.json");
                                    File.Copy(analyzerMultipliersPath, destPath, true);
                                    log.SubMessages.Add(new LogDetail { Message = $"已複製 AnalyzerMultipliers.json 到暫存目錄：{destPath}", Type = LogType.Info });
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"找不到 AnalyzerMultipliers.json 檔案，無法複製到暫存目錄", Type = LogType.Warn });
                                }
                                // 建立暫存 PDF 檔案路徑
                                tempPdfPath = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(filePath) + ".pdf");
                                //通知外部，裡面已經產生暫存檔案目錄
                                tempPairedFilePath = tempPdfPath;

                                // 假設 gxps.exe 與應用程式在同一目錄
                                string gxpsExePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gxps.exe");

                                // 建立命令列參數
                                string arguments = $"-sDEVICE=pdfwrite -o \"{tempPdfPath}\" \"{filePath}\"";

                                // 執行 gxps
                                var process = new Process
                                {
                                    StartInfo = new ProcessStartInfo
                                    {
                                        FileName = gxpsExePath,
                                        Arguments = arguments,
                                        CreateNoWindow = true,
                                        UseShellExecute = false,
                                        RedirectStandardOutput = true,
                                        RedirectStandardError = true
                                    }
                                };

                                try
                                {
                                    process.Start();
                                    string output = process.StandardOutput.ReadToEnd();
                                    string error = process.StandardError.ReadToEnd();
                                    process.WaitForExit();

                                    if (process.ExitCode == 0)
                                    {
                                        actualFilePath = tempPdfPath;
                                        tempPairedFilePath = tempPdfPath;
                                        log.SubMessages.Add(new LogDetail { Message = $"OXPS 轉為 PDF 完成：{tempPdfPath}", Type = LogType.Info });
                                        // 根據設定檔決定載入的pdf實體
                                        docType = GetPDFParseTypeFromConfig(actualFilePath, fileConfig);
                                        if (docType != null)
                                        {
                                            string dir = Path.GetDirectoryName(actualFilePath) ?? ".";
                                            string fileName = Path.GetFileName(actualFilePath);

                                            var match = Regex.Match(fileName,
                                            @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                RegexOptions.IgnoreCase);

                                            if (match.Success)
                                            {

                                                string prefix = match.Groups["prefix"].Value;
                                                string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                                string version = match.Groups["ver"].Value;

                                                var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                                    .Select(f => Path.GetFileName(f).Trim())
                                                    .Where(f =>
                                                    {
                                                        var m = Regex.Match(f,
                                                            @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                            RegexOptions.IgnoreCase);
                                                        return m.Success
                                                            && m.Groups["prefix"].Value == prefix
                                                            && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                            && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                                    })
                                                    .ToList();

                                                if (matchedFiles.Count < 1)
                                                    return -1;
                                                //取得相同路徑下，檔名結構相同的 Sample 1，與 Sample 2 檔案 
                                                var allFiles = new[] { fileName }
                                                    .Concat(matchedFiles)
                                                    .Select(f => new FileInfo(Path.Combine(dir, f)))
                                                    .OrderBy(f =>
                                                    {
                                                        var name = Path.GetFileName(f.FullName);
                                                        var m = Regex.Match(name,
                                                            @"[.-](?<ver>n?\d+)\.(pdf)$", RegexOptions.IgnoreCase);
                                                        if (m.Success)
                                                        {
                                                            string verStr = m.Groups["ver"].Value;
                                                            if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                                int.TryParse(verStr.Substring(1), out int nVer))
                                                            {
                                                                return 1000 + nVer;
                                                            }
                                                            else if (int.TryParse(verStr, out int ver))
                                                            {
                                                                return ver;
                                                            }
                                                        }
                                                        return int.MaxValue;
                                                    });


                                                docType.Files.Clear();
                                                docType.Files.AddRange(allFiles);//加入批次檔案處理的清單

                                                this.PairedFilePath = allFiles//紀錄與本次檔案處理，成對的檔案
                                                    .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;
                                                this.oxpsFileChanged = true;
                                            }
                                            else
                                            {
                                                Console.WriteLine("檔名格式不符合預期。");
                                            }
                                            // 將檔案加入畫面處理清單
                                            docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                            List<PdfReader> pdfReaders = new List<PdfReader>();
                                            try
                                            {
                                                foreach (var fileInfo in docType.Files)
                                                {
                                                    pdfReaders.Add(new PdfReader(fileInfo.FullName));
                                                }

                                                parsedRows = docType.Parse(pdfReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);
                                                foreach (var item in parsedRows)
                                                {
                                                    log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                                log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                            }
                                            finally
                                            {
                                                // 確保釋放 PdfReader 資源
                                                foreach (var reader in pdfReaders)
                                                {
                                                    reader.Close();
                                                }
                                                // 處理完成，從清單移除，標記成功
                                                docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));

                                                GC.Collect();
                                                GC.WaitForPendingFinalizers();

                                                // 自動清除暫存 PDF 檔
                                                if (!string.IsNullOrEmpty(tempPdfPath))
                                                {
                                                    try
                                                    {

                                                        docType.Files.ForEach(p => File.Delete(p.FullName));
                                                        if (Directory.GetFiles(tempDir).Length == 0)
                                                        {
                                                            Directory.Delete(tempDir, true);
                                                            log.SubMessages.Add(new LogDetail { Message = $"已刪除暫存 PDF 檔案與目錄：{tempPdfPath}", Type = LogType.Info });
                                                        }
                                                        else
                                                        {
                                                            log.SubMessages.Add(new LogDetail { Message = $"暫存目錄仍有檔案，未刪除：{tempDir}", Type = LogType.Info });
                                                        }

                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        log.SubMessages.Add(new LogDetail { Message = $"刪除暫存檔案失敗：{ex.Message}", Type = LogType.Warn });
                                                    }
                                                }
                                            }
                                        }

                                    }
                                    else
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"GhostXPS 執行失敗，錯誤碼 {process.ExitCode}，訊息：{error}", Type = LogType.Error });
                                    }
                                }
                                catch (Exception ex)
                                {
                                    log.SubMessages.Add(new LogDetail { Message = $"執行 GhostXPS 轉換時發生例外：{ex.Message}", Type = LogType.Error });
                                }

                            }
                            else
                            {
                                // XPS 處理邏輯
                                // 根據設定檔決定載入的實體
                                docType = GetXPSParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    string dir = Path.GetDirectoryName(filePath) ?? ".";
                                    string fileName = Path.GetFileName(filePath);

                                    var match = Regex.Match(fileName,
                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                        RegexOptions.IgnoreCase);

                                    if (match.Success)
                                    {

                                        string prefix = match.Groups["prefix"].Value;
                                        string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                        string version = match.Groups["ver"].Value;

                                        var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                            .Select(f => Path.GetFileName(f).Trim())
                                            .Where(f =>
                                            {
                                                var m = Regex.Match(f,
                                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                                    RegexOptions.IgnoreCase);
                                                return m.Success
                                                    && m.Groups["prefix"].Value == prefix
                                                    && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                    && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                            })
                                            .ToList();

                                        if (matchedFiles.Count < 1)
                                            return -1;
                                        //foreach (var f in matchedFiles)
                                        //{
                                        //    // 比較 f 檔名是否小於 fileName（字典序）
                                        //    if (String.Compare(Path.GetFileName(f), fileName, StringComparison.OrdinalIgnoreCase) < 0)
                                        //    {
                                        //        // 若 f 檔名小於 fileName，則直接退出 Parse
                                        //        this.PairedFilePath = f;
                                        //        return -1;
                                        //    }
                                        //}
                                        var allFiles = new[] { fileName }
                                            .Concat(matchedFiles)
                                            .Select(f => new FileInfo(Path.Combine(dir, f)))
                                            .OrderBy(f =>
                                            {
                                                var name = Path.GetFileName(f.FullName);
                                                var m = Regex.Match(name,
                                                    @"[.-](?<ver>n?\d+)\.(xps|oxps)$", RegexOptions.IgnoreCase);
                                                if (m.Success)
                                                {
                                                    string verStr = m.Groups["ver"].Value;
                                                    if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                        int.TryParse(verStr.Substring(1), out int nVer))
                                                    {
                                                        return 1000 + nVer;
                                                    }
                                                    else if (int.TryParse(verStr, out int ver))
                                                    {
                                                        return ver;
                                                    }
                                                }
                                                return int.MaxValue;
                                            });


                                        docType.Files.Clear();
                                        docType.Files.AddRange(allFiles);
                                        this.PairedFilePath = allFiles
                                            .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                    }
                                    else
                                    {
                                        Console.WriteLine("檔名格式不符合預期。");
                                    }
                                    // 將檔案加入處理清單
                                    docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                    List<XpsDocument> xpsReaders = new List<XpsDocument>();
                                    try
                                    {
                                        foreach (var fileInfo in docType.Files)
                                        {
                                            xpsReaders.Add(new XpsDocument(fileInfo.FullName, FileAccess.Read));
                                        }

                                        parsedRows = docType.Parse(xpsReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);

                                        foreach (var item in parsedRows)
                                        {
                                            log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                    }
                                    finally
                                    {
                                        // 確保釋放 PdfReader 資源
                                        foreach (var reader in xpsReaders)
                                        {
                                            reader.Close();
                                        }
                                        // 處理完成，從清單移除，標記成功
                                        docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));

                                    }
                                }
                            }
                        }
                        else if (fileConfig.FileFormat == FileFormat.PDF_XPS)
                        {
                            // 根據設定檔決定載入的實體
                            string extension = Path.GetExtension(filePath);
                            if (extension.ToLower() == ".xps")
                            {
                                // XPS 處理邏輯    
                                // 根據設定檔決定載入的實體
                                docType = GetXPSParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    string dir = Path.GetDirectoryName(filePath) ?? ".";
                                    string fileName = Path.GetFileName(filePath);

                                    var match = Regex.Match(fileName,
                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                        RegexOptions.IgnoreCase);

                                    if (match.Success)
                                    {

                                        string prefix = match.Groups["prefix"].Value;
                                        string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                        string version = match.Groups["ver"].Value;

                                        var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                            .Select(f => Path.GetFileName(f).Trim())
                                            .Where(f =>
                                            {
                                                var m = Regex.Match(f,
                                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>xps|oxps)$",
                                                    RegexOptions.IgnoreCase);
                                                return m.Success
                                                    && m.Groups["prefix"].Value == prefix
                                                    && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                    && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                            })
                                            .ToList();

                                        if (matchedFiles.Count < 1)
                                            return -1;

                                        var allFiles = new[] { fileName }
                                            .Concat(matchedFiles)
                                            .Select(f => new FileInfo(Path.Combine(dir, f)))
                                            .OrderBy(f =>
                                            {
                                                var name = Path.GetFileName(f.FullName);
                                                var m = Regex.Match(name,
                                                    @"[.-](?<ver>n?\d+)\.(xps|oxps)$", RegexOptions.IgnoreCase);
                                                if (m.Success)
                                                {
                                                    string verStr = m.Groups["ver"].Value;
                                                    if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                        int.TryParse(verStr.Substring(1), out int nVer))
                                                    {
                                                        return 1000 + nVer;
                                                    }
                                                    else if (int.TryParse(verStr, out int ver))
                                                    {
                                                        return ver;
                                                    }
                                                }
                                                return int.MaxValue;
                                            });


                                        docType.Files.Clear();
                                        docType.Files.AddRange(allFiles);
                                        this.PairedFilePath = allFiles
                                            .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                    }
                                    else
                                    {
                                        Console.WriteLine("檔名格式不符合預期。");
                                    }
                                    // 將檔案加入處理清單
                                    docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                    List<XpsDocument> xpsReaders = new List<XpsDocument>();

                                    List<string> tempFiles = new List<string>(); // 儲存轉換後的 .xps 暫存檔

                                    try
                                    {
                                        foreach (var fileInfo in docType.Files)
                                        {
                                            xpsReaders.Add(new XpsDocument(fileInfo.FullName, FileAccess.Read));
                                        }

                                        parsedRows = docType.Parse(xpsReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);

                                        foreach (var item in parsedRows)
                                        {
                                            log.SubMessages.Add(new LogDetail
                                            {
                                                Message = $"{item.ParameterName}: {item.Value}",
                                                Type = LogType.Info
                                            });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"Parse XPS 失敗：{ex.Message}",
                                            Type = LogType.Error
                                        });
                                    }
                                    finally
                                    {
                                        foreach (var reader in xpsReaders)
                                        {
                                            reader.Close();
                                        }


                                        docType.Files.ForEach(file =>
                                            FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));
                                    }

                                }
                            }
                            else if (extension.ToLower() == ".pdf")
                            {
                                // 根據設定檔決定載入的實體
                                docType = GetPDFParseTypeFromConfig(filePath, fileConfig);
                                if (docType != null)
                                {
                                    string dir = Path.GetDirectoryName(filePath) ?? ".";
                                    string fileName = Path.GetFileName(filePath);

                                    var match = Regex.Match(fileName,
                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                        RegexOptions.IgnoreCase);

                                    if (match.Success)
                                    {

                                        string prefix = match.Groups["prefix"].Value;
                                        string type = match.Groups["type"].Success ? match.Groups["type"].Value : ""; // 可空
                                        string version = match.Groups["ver"].Value;

                                        var matchedFiles = Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                                            .Select(f => Path.GetFileName(f).Trim())
                                            .Where(f =>
                                            {
                                                var m = Regex.Match(f,
                                                    @"^(?<prefix>[A-Z0-9]+)(?:-(?<type>[A-Z]|\d+))?[.-](?<ver>n?\d+)\.(?<ext>pdf)$",
                                                RegexOptions.IgnoreCase);
                                                return m.Success
                                                    && m.Groups["prefix"].Value == prefix
                                                    && (m.Groups["type"].Success ? m.Groups["type"].Value : "") == type
                                                    && !m.Groups["ver"].Value.Equals(version, StringComparison.OrdinalIgnoreCase);
                                            })
                                            .ToList();

                                        if (matchedFiles.Count < 1)
                                            return -1;
                                        //foreach (var f in matchedFiles)
                                        //{
                                        //    // 比較 f 檔名是否小於 fileName（字典序）
                                        //    if (String.Compare(Path.GetFileName(f), fileName, StringComparison.OrdinalIgnoreCase) < 0)
                                        //    {
                                        //        // 若 f 檔名小於 fileName，則直接退出 Parse
                                        //        this.PairedFilePath = f;
                                        //    }
                                        //}
                                        var allFiles = new[] { fileName }
                                           .Concat(matchedFiles)
                                           .Select(f => new FileInfo(Path.Combine(dir, f)))
                                           .OrderBy(f =>
                                           {
                                               var name = Path.GetFileName(f.FullName);
                                                var m = Regex.Match(name,
                                                   @"[.-](?<ver>n?\d+)\.(pdf)$", RegexOptions.IgnoreCase);
                                               if (m.Success)
                                               {
                                                   string verStr = m.Groups["ver"].Value;
                                                   if (verStr.StartsWith("n", StringComparison.OrdinalIgnoreCase) &&
                                                       int.TryParse(verStr.Substring(1), out int nVer))
                                                   {
                                                       return 1000 + nVer;
                                                   }
                                                   else if (int.TryParse(verStr, out int ver))
                                                   {
                                                       return ver;
                                                   }
                                               }
                                               return int.MaxValue;
                                           });


                                        docType.Files.Clear();
                                        docType.Files.AddRange(allFiles);
                                        this.PairedFilePath = allFiles
                                            .FirstOrDefault(f => !f.Name.Equals(fileName, StringComparison.OrdinalIgnoreCase)).FullName;

                                    }
                                    else
                                    {
                                        Console.WriteLine("檔名格式不符合預期。");
                                    }
                                    // 將檔案加入處理清單
                                    docType.Files.ForEach(file => FileProcessingManager.AddFileToProcessingList(file.FullName, "SPCWorker"));

                                    List<PdfReader> pdfReaders = new List<PdfReader>();
                                    try
                                    {
                                        foreach (var fileInfo in docType.Files)
                                        {
                                            pdfReaders.Add(new PdfReader(fileInfo.FullName));
                                        }

                                        parsedRows = docType.Parse(pdfReaders.Cast<object>().ToList(), log, fileConfig.SPCGroupName);

                                        foreach (var item in parsedRows)
                                        {
                                            log.SubMessages.Add(new LogDetail { Message = $"{item.ParameterName}: {item.Value}", Type = LogType.Info });
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"Parse PDF 失敗：{ex.Message}", Type = LogType.Error });
                                    }
                                    finally
                                    {
                                        // 確保釋放 PdfReader 資源
                                        foreach (var reader in pdfReaders)
                                        {
                                            reader.Close();
                                        }
                                        // 處理完成，從清單移除，標記成功
                                        docType.Files.ForEach(file => FileProcessingManager.RemoveFileFromProcessingList(file.FullName, true));
                                    }
                                }
                            }

                        }

                    }

                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"Parse : {filePath} 失敗：{ex.Message}", Type = LogType.Error });
            }

            try
            {
                if (parsedRows.Count > 0)
                {

                    // 不啟用分散式交易
                    HandleResult(fileConfig, docType, parsedRows, log);
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"Handle Excel Data 失敗：{ex.Message}", Type = LogType.Error });
            }
            return parsedRows.Count;
        }

        /// <summary>
        /// 根據設定檔取得 Excel 的解析類型。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="config">檔案設定。</param>
        /// <returns>對應的 Excel 解析類型。</returns>
        private IDocParseType GetExcelParseTypeFromConfig(string filePath, FileConfig config)
        {
            var excelFileName = Path.GetFileName(filePath);
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(filePath).Trim();
            string lot, sampleName;

            if (fileNameWithoutExtension.Contains("-"))
            {
                var parts = fileNameWithoutExtension.Split('-');
                lot = parts[0];
             
                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";

                   
            }
            else if (fileNameWithoutExtension.Contains("."))// 檔名中包含點號，可能是版本號或其他資訊
            {    
                var parts = fileNameWithoutExtension.Split('.'); 
                lot = parts[0];

                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else
            {
                lot = fileNameWithoutExtension;
                sampleName = "NA";
            }
            string model = string.Empty;
            var basPartNo = _jsrService.GetLotBasPartNo(lot);
            #region MyRegion
            if (basPartNo != null)
                model = basPartNo.PartCategory;
            IDocParseType excelParseType = null; 
            #endregion

            switch (config.DataParseType)
            {
                case "Alkalinity":
                    {
                        excelParseType = new ParseAlkalinityExcel();
                        break;
                    }
                case "COMPB":
                    {
                        excelParseType = new ParseCompBAGCExcel();
                        break;
                    }
                case "CPS":
                    {
                        excelParseType = new ParseCPSExcel();
                        break;
                    }
                case "HPLC":
                    {
                        excelParseType = new ParseHPLCExcel();
                        break;
                    }
               
                case "Metal":
                    {
                        excelParseType = new ParseMetalExcel();
                        break;
                    }
                case "MetalAGC":
                    {
                        excelParseType = new ParseMetalAGCExcel();
                        break;
                    }
                case "Surface Tension":
                    {
                        excelParseType = new ParseSurface_TensionExcel();
                        break;
                    }
                case "SZ":
                    {
                        excelParseType = new ParseSZExcel();
                        break;
                    }
                case "TOC":
                    {
                        excelParseType = new ParseTOCExcel();
                        break;
                    }
                case "Viscosity":
                    {
                        excelParseType = new ParseViscosityExcel();
                        break;
                    }
                case "MultipleViscosity":
                    {
                        excelParseType = new ParseViscosityExcelMutipleLot();
                        break;
                    }
                case "ViscosityDensity":
                    {
                        excelParseType = new ParseViscosityDensityExcel();
                        break;
                    }
                case "Zeta":
                    {
                        excelParseType = new ParseZetaExcel();
                        break;
                    }
                case "ZetaAGC":
                    {
                        excelParseType = new ParseZetaAGCExcel(_jsrService);
                        break;
                    }
                // 中方excel解析 2026-04-15 leo
                case "SPC_Excel":
                    {
                        excelParseType = new ParseSPC_Excel();
                        break;
                    }
                default:
                    throw new InvalidOperationException("未知的 ExcelParseType 設定");
            }
            excelParseType.EquipmentName = config.EquipmentName;
            excelParseType.Lot = lot;
            excelParseType.Files = new List<FileInfo> { new FileInfo(filePath) };
            excelParseType.SampleName = sampleName;
            excelParseType.ConvertRatio = -1;

            return excelParseType;
        }

        /// <summary>
        /// 根據設定檔取得 PDF 的解析類型。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="config">檔案設定。</param>
        /// <returns>對應的 PDF 解析類型。</returns>
        private IDocParseType GetPDFParseTypeFromConfig(string filePath, FileConfig config)
        {
            
            var directory = Path.GetDirectoryName(filePath);
            var multipliersPath = Path.Combine(directory, "AnalyzerMultipliers.json");
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(filePath).Trim();
            string lot, sampleName;
            bool isDIW=false;
            if (fileNameWithoutExtension.Contains("-填充口"))
            { 
                isDIW=true;
                fileNameWithoutExtension=fileNameWithoutExtension.Replace("-填充口", "");
                var parts = fileNameWithoutExtension.Split('-');
                lot = parts[0];
                sampleName = "NA";
            }
            else if (fileNameWithoutExtension.Contains("-"))
            {
                var parts = fileNameWithoutExtension.Split('-');
                lot = parts[0];
             
                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else if (fileNameWithoutExtension.Contains("."))// 檔名中包含點號，可能是版本號或其他資訊
            {    
                var parts = fileNameWithoutExtension.Split('.'); 
                lot = parts[0];

                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else
            {
                lot = fileNameWithoutExtension;
                sampleName = "NA";
            }

            string model = string.Empty;
            var basPartNo = _jsrService.GetLotBasPartNo(lot);
            if (basPartNo != null)
                model = basPartNo.PartCategory;

            IDocParseType pdfParseType = null;
            switch (config.DataParseType)
            {
                case "ELSZ_2000":
                    {
                        pdfParseType = new ParseZeta_ELSZ_2000PDF();
                        break;
                    }
                case "Particle":
                    {
                        pdfParseType = new ParseParticlePDF();
                        break;
                    }
                case "ParticleLaser":
                    {
                        pdfParseType = new ParseParticleLaserPDF(_jsrService);
                        break;
                    }
                case "ParticleAGC":
                    {
                        pdfParseType = new ParseParticleAGCPDF(_jsrService);
                        ((ParseParticleAGCPDF)pdfParseType).IsDIWater = isDIW;
                        break;
                    }
                case "Particle_NanoAGC":
                {
                    pdfParseType = new ParseParticle_NanoAGCPDF(_jsrService);
                    int multiplier = 1;
                    pdfParseType.ConvertRatio=1; 
                    // 嘗試從預設倍率設定讀取倍率設定
                    if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                        pdfParseType.ConvertRatio = multiplier;
                    if (AnalyzerConstants.LoadMultipliersFromFile(multipliersPath))
                    {
                        // 嘗試從檔案讀取倍率設定
                        if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                            pdfParseType.ConvertRatio = multiplier;
                    }
                    break;
                }
                case "Particle_Nano":
                {
                    pdfParseType = new ParseParticle_NanoPDF();
                    int multiplier = 1;
                    // 嘗試從預設倍率設定讀取倍率設定
                    if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                        pdfParseType.ConvertRatio = multiplier;
                    if (AnalyzerConstants.LoadMultipliersFromFile(multipliersPath))
                    {
                        // 嘗試從檔案讀取倍率設定
                        if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                            pdfParseType.ConvertRatio = multiplier;
                    }
                    break;
                }
                case "SPC_PDF":
                    pdfParseType = new ReadPDF(config.SPCGroupName);
                    break;
                default:
                    throw new InvalidOperationException("未知的 PDFParseType 設定");
            }

            pdfParseType.EquipmentName = config.EquipmentName;
            pdfParseType.Lot = lot;
            pdfParseType.Files = new List<FileInfo> { new FileInfo(filePath) };
            pdfParseType.SampleName = sampleName;
         

            return pdfParseType;
        }

        /// <summary>
        /// 檢查樣本名稱是否為有效的樣本編號 (AGCSampleList中的數字) 或特定樣本類型 (I, M, F)
        /// </summary>
        /// <param name="sampleName">樣本名稱</param>
        /// <returns>是否為有效的樣本名稱</returns>
        private bool IsValidSampleName(string sampleName)
        {
            var AGCSampleList = new List<string> { "1", "2", "5", "6", "10", "49" };
            // 檢查是否為特定樣本類型
            if (sampleName == "I" || sampleName == "M" || sampleName == "F")
                return true;

            // 檢查是否為AGCSampleList 的數字
            if (int.TryParse(sampleName, out int number))
            {
                return AGCSampleList.Contains(sampleName);
            }

            return false;
        }
        /// <summary>
        /// 根據設定檔取得 XPS 的解析類型。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="config">檔案設定。</param>
        /// <returns>對應的 PDF 解析類型。</returns>
        private IDocParseType GetXPSParseTypeFromConfig(string filePath, FileConfig config)
        {
            var pdfFileName = Path.GetFileName(filePath);
            var directory = Path.GetDirectoryName(filePath);
            var multipliersPath = Path.Combine(directory, "AnalyzerMultipliers.json");
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(filePath).Trim();
            string lot, sampleName;

            if (fileNameWithoutExtension.Contains("-"))
            {
                var parts = fileNameWithoutExtension.Split('-');
                lot = parts[0];
             
                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else if (fileNameWithoutExtension.Contains("."))// 檔名中包含點號，可能是版本號或其他資訊
            {    
                var parts = fileNameWithoutExtension.Split('.'); 
                lot = parts[0];

                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else
            {
                lot = fileNameWithoutExtension;
                sampleName = "NA";
            }

            string model = string.Empty;
            var basPartNo = _jsrService.GetLotBasPartNo(lot);
            if (basPartNo != null)
                model = basPartNo.PartCategory;
            IDocParseType xpsParseType = null;
            switch (config.DataParseType)
            {
                case "Particle":
                    {
                        xpsParseType = new ParseParticleXPS();
                        break;
                    }
                case "ParticleAGC":
                    {
                        xpsParseType = new ParseParticleAGCXPS(_jsrService);
                        break;
                    }
                case "Particle_Nano":
                    {
                        xpsParseType = new ParseParticle_NanoXPS();
                        int multiplier = 1;
                        // 嘗試從預設倍率設定讀取倍率設定
                        if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                            xpsParseType.ConvertRatio = multiplier;
                        if (AnalyzerConstants.LoadMultipliersFromFile(multipliersPath))
                        {
                            // 嘗試從檔案讀取倍率設定
                            if (AnalyzerConstants.AnalyzerMultipliers.TryGetValue(model, out multiplier))
                                xpsParseType.ConvertRatio = multiplier;
                        }
                        break;
                    }
                default:
                    throw new InvalidOperationException("未知的 PDFParseType 設定");
            }

            xpsParseType.EquipmentName = config.EquipmentName;
            xpsParseType.Lot = lot;
            xpsParseType.Files = new List<FileInfo> { new FileInfo(filePath) };
            xpsParseType.SampleName = sampleName;

            return xpsParseType;
        }
        /// <summary>
        /// 根據設定檔取得 Text 的解析類型。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="config">檔案設定。</param>
        /// <returns>對應的 Text 解析類型。</returns>
        private IDocParseType GetTextParseTypeFromConfig(string filePath, FileConfig config)
        {
            var textFileName = Path.GetFileName(filePath);
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(filePath).Trim();
            string lot, sampleName;

            if (fileNameWithoutExtension.Contains("-"))
            {
                var parts = fileNameWithoutExtension.Split('-');
                lot = parts[0];
                
                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
                   
            }
            else if (fileNameWithoutExtension.Contains("."))// 檔名中包含點號，可能是版本號或其他資訊
            {    
                var parts = fileNameWithoutExtension.Split('.'); 
                lot = parts[0];

                sampleName = parts.Length > 1 ? parts[1].Split('.')[0].Split('-')[0] : "NA";
                if (!IsValidSampleName(sampleName))
                    sampleName = "NA";
            }
            else
            {
                lot = fileNameWithoutExtension;
                sampleName = "NA";
            }
            lot=lot.ToUpper().Replace("_ADJ","").Replace("_FILL","").Trim();
            string model = string.Empty;
            var basPartNo = _jsrService.GetLotBasPartNo(lot);
            if (basPartNo != null)
                model = basPartNo.PartCategory;
            IDocParseType textParseType = null;

            switch (config.DataParseType)
            {
                case "HPLCAGC":
                    {
                        textParseType = new ParseHPLCAGCText();
                        break;
                    }
                case "MapAGC":
                    {
                        textParseType = new ParseMapAGCCsv();
                        break;
                    }
                default:
                    throw new InvalidOperationException("未知的 TextParseType 設定");
            }
            textParseType.EquipmentName = config.EquipmentName;
            textParseType.Lot = lot;
            textParseType.Files = new List<FileInfo> { new FileInfo(filePath) };
            textParseType.SampleName = sampleName;
            textParseType.ConvertRatio = -1;

            return textParseType;
        }
        /// <summary>
        /// 比對 fileConfig.FileFormat 與檔案路徑副檔名是否相符。
        /// </summary>
        /// <param name="filePath">檔案路徑。</param>
        /// <param name="fileFormat">設定的檔案格式。</param>
        /// <returns>是否相符。</returns>
        private bool IsFileFormatMatch(string filePath, FileFormat fileFormat)
        {
            var ext = Path.GetExtension(filePath)?.ToLowerInvariant();
            switch (fileFormat)
            {
                case FileFormat.Excel:
                    return ext == ".xls" || ext == ".xlsx" || ext == ".xlsm";
                case FileFormat.PDF:
                    return ext == ".pdf";
                case FileFormat.XPS:
                case FileFormat.OXPS:
                    return ext == ".xps" || ext == ".oxps";
                case FileFormat.PDF_XPS:
                    return ext == ".xps" || ext == ".oxps" || ext == ".pdf";
                case FileFormat.Text:
                    return ext == ".txt";
                case FileFormat.Csv:
                    return ext == ".csv";
                default:
                    return false;
            }
        }
    }
}
