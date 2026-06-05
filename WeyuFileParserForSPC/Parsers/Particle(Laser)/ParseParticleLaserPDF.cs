using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using WeyuCore_H5.Models.JSR;

namespace WeyuSPCService
{
    internal class ParseParticleLaserPDF : IDocParseType
    {
        private readonly JSRService _jsrService;

        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        /// <summary>
        /// 建構函式
        /// </summary>
        /// <param name="jsrService">JSR服務實例</param>
        public ParseParticleLaserPDF(JSRService jsrService = null)
        {
            _jsrService = jsrService;
            Files = new List<FileInfo>();
        }

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 檢查是否有兩個 PDF 檔案傳入
                if (docObjs == null || docObjs.Count < 2)
                {
                    log.SubMessages.Add(new LogDetail { Message = "需要傳入兩個 PDF 檔案進行解析和比較", Type = LogType.Error });
                    return result;
                }

                // 從外部傳入的 docObj 獲取第一個 PdfReader 對象
                PdfReader pdfReader1 = docObjs[0] as PdfReader;
                if (pdfReader1 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第一個 docObj 無法轉換為 PdfReader 物件", Type = LogType.Error });
                    return result;
                }

                // 從外部傳入的 docObj 獲取第二個 PdfReader 對象
                PdfReader pdfReader2 = docObjs[1] as PdfReader;
                if (pdfReader2 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第二個 docObj 無法轉換為 PdfReader 物件", Type = LogType.Error });
                    return result;
                }

                log.SubMessages.Add(new LogDetail { Message = "開始解析第一個粒徑分析 PDF 文件", Type = LogType.Info });
                string pdfText1 = ExtractTextFromPDF(pdfReader1);

                log.SubMessages.Add(new LogDetail { Message = "開始解析第二個粒徑分析 PDF 文件", Type = LogType.Info });
                string pdfText2 = ExtractTextFromPDF(pdfReader2);

                // 提取第一個文件的數據
                var data1 = ExtractParticleData(pdfText1, log, "PDF 1");

                // 提取第二個文件的數據
                var data2 = ExtractParticleData(pdfText2, log, "PDF 2");

                // 進行比較並生成結果
                CompareAndGenerateResults(data1, data2, result, log);

                log.SubMessages.Add(new LogDetail { Message = $"成功產生 {result.Count} 筆分析結果", Type = LogType.Info });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"PDF 解析失敗: {ex.Message}", Type = LogType.Error });
                log.SubMessages.Add(new LogDetail { Message = $"錯誤詳情: {ex.StackTrace}", Type = LogType.Error });
            }

            return result;
        }

        /// <summary>
        /// 從 PDF 中提取文字內容
        /// </summary>
        private string ExtractTextFromPDF(PdfReader reader)
        {
            StringBuilder text = new StringBuilder();

            for (int page = 1; page <= reader.NumberOfPages; page++)
            {
                text.Append(PdfTextExtractor.GetTextFromPage(reader, page));
            }

            return text.ToString();
        }

        /// <summary>
        /// 從 PDF 文字中提取粒徑數據
        /// </summary>
        private ParticleAnalysisData ExtractParticleData(string pdfText, LogEntry log, string pdfIdentifier)
        {
            var data = new ParticleAnalysisData();

            try
            {
                // 提取 Data name (批號)
                string dataName = ExtractDataName(pdfText, log, pdfIdentifier);
                if (!string.IsNullOrEmpty(dataName))
                {
                    // 解析批號和 SampleName
                    var parsedInfo = ParseLotAndSampleName(dataName, log, pdfIdentifier);
                    data.DataName = dataName;
                    data.LotNumber =Lot;
                    data.SampleName = SampleName;
                    
                    // 設定全局的 Lot 和 SampleName
                    if (string.IsNullOrEmpty(Lot))
                    {
                        Lot = parsedInfo.LotNumber;
                    }
                    if (SampleName == "NA")
                    {
                        SampleName = parsedInfo.SampleName;
                    }
                }

                // 提取所有 Diameter on cumulative % 項目
                data.CumulativePercentiles = ExtractCumulativePercentiles(pdfText, log, pdfIdentifier);

                // 提取 DMAX 數值
                data.DMAX = ExtractDMAXValue(pdfText, log, pdfIdentifier);

                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 成功提取批號: {data.LotNumber}, SampleName: {data.SampleName}, {data.CumulativePercentiles.Count} 個百分位數據和 DMAX", 
                    Type = LogType.Info 
                });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 解析數據時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
            }

            return data;
        }

        /// <summary>
        /// 解析批號和 SampleName
        /// 格式: 2508131V-10-2 → 批號: 2508131V, SampleName: 10, 檔案Index: 2
        /// </summary>
        private (string LotNumber, string SampleName) ParseLotAndSampleName(string dataName, LogEntry log, string pdfIdentifier)
        {
            try
            {
                if (string.IsNullOrEmpty(dataName))
                {
                    return ("", "NA");
                }

                // 按 "-" 分割
                var parts = dataName.Split('-');
                
                if (parts.Length >= 3)
                {
                    // 第一個 "-" 前的是批號
                    string lotNumber = parts[0].Trim();
                    // 有可能有8M料號描述 2505221W.8M-1
                    lotNumber = parts[0].Trim().Split('.')[0];
                    // 中間的是 SampleName
                    string sampleName = parts[1].Trim();
                    
                    // 最後一個是檔案 index（不需要使用，但記錄下來）
                    string fileIndex = parts[parts.Length - 1].Trim();
                    
                    // 驗證 SampleName 是否在允許的範圍內
                    var validSampleNames = Enumerable.Range(1, 50).Select(i => i.ToString()).ToArray();
                    if (!validSampleNames.Contains(sampleName))
                    {
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"{pdfIdentifier} - SampleName '{sampleName}' 不在有效範圍內 (1,2,5,10,49)，設為 NA", 
                            Type = LogType.Warn 
                        });
                        sampleName = "NA";
                    }
                    
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"{pdfIdentifier} - 解析批號: '{lotNumber}', SampleName: '{sampleName}', 檔案Index: '{fileIndex}' (來源: {dataName})", 
                        Type = LogType.Info 
                    });
                    
                    return (lotNumber, sampleName);
                }
                else if (parts.Length == 2)
                {
                    // 如果只有一個 "-"，格式可能是 批號-SampleName
                    string lotNumber = parts[0].Trim();
                    // 有可能有8M料號描述 2505221W.8M-1
                    lotNumber = parts[0].Trim().Split('.')[0];
                    string sampleName = parts[1].Trim();
                    
                    // 驗證 SampleName
                    var validSampleNames = Enumerable.Range(1, 50).Select(i => i.ToString()).ToArray();
                    if (!validSampleNames.Contains(sampleName))
                    {
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"{pdfIdentifier} - SampleName '{sampleName}' 不在有效範圍內，設為 NA", 
                            Type = LogType.Warn 
                        });
                        sampleName = "NA";
                    }
                    
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"{pdfIdentifier} - 解析批號: '{lotNumber}', SampleName: '{sampleName}' (兩段格式，來源: {dataName})", 
                        Type = LogType.Info 
                    });
                    
                    return (lotNumber, sampleName);
                }
                else
                {
                    // 如果沒有 "-"，整個字串當作批號
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"{pdfIdentifier} - 無法從 '{dataName}' 中分離批號和 SampleName，整個當作批號", 
                        Type = LogType.Warn 
                    });
                    return (dataName.Trim(), "NA");
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 解析批號和 SampleName 時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
                return (dataName ?? "", "NA");
            }
        }

        /// <summary>
        /// 提取 Data name (批號)
        /// </summary>
        private string ExtractDataName(string pdfText, LogEntry log, string pdfIdentifier)
        {
            try
            {
                // 多種模式嘗試提取 Data name
                var patterns = new[]
                {
                    // 原始模式：Data name 後面跟著 St. Dev.
                    @"Data\s+name\s*:\s*([^St\r\n]+?)(?:\s+St\.\s+Dev\.|\r|\n|$)",
    
                    // 修正模式：Data name 後面跟著完整的 Mode size 字樣
                    @"Data\s+name\s*:\s*([^\r\n]+?)(?:\s+Mode\s+size\s*:|\r|\n|$)",
    
                    // 通用模式：Data name 後面跟著任何以大寫字母開始的詞
                    @"Data\s+name\s*:\s*([^\r\n]+?)(?:\s+[A-Z][a-z]*\.\s+[A-Z][a-z]*\.|\r|\n|$)",
    
                    // 簡化模式：Data name 直到換行或特定分隔符
                    @"Data\s+name\s*:\s*([^\r\n]+?)(?:\s{2,}|\r|\n|$)",
    
                    // 最寬鬆模式：Data name 後的所有非空白字符直到遇到多個空格或換行
                    @"Data\s+name\s*:\s*(\S+(?:\s+\S+)*?)(?:\s{3,}|\r|\n|$)"
                };

                foreach (var pattern in patterns)
                {
                    var match = Regex.Match(pdfText, pattern, RegexOptions.IgnoreCase);
    
                    if (match.Success)
                    {
                        string dataName = match.Groups[1].Value.Trim();
        
                        // 驗證提取的 Data name 是否合理
                        if (!string.IsNullOrWhiteSpace(dataName) && dataName.Length > 0)
                        {
                            log.SubMessages.Add(new LogDetail 
                            { 
                                Message = $"{pdfIdentifier} - 使用模式 '{pattern}' 找到 Data name: {dataName}", 
                                Type = LogType.Info 
                            });
                            return dataName;
                        }
                    }
                }

                // 如果所有模式都失敗，嘗試更激進的方法
                var fallbackPattern = @"Data\s+name\s*:\s*([^\r\n]+)";
                var fallbackMatch = Regex.Match(pdfText, fallbackPattern, RegexOptions.IgnoreCase);

                if (fallbackMatch.Success)
                {
                    string rawDataName = fallbackMatch.Groups[1].Value.Trim();
    
                    // 手動清理常見的後綴
                    var suffixesToRemove = new[] { "St. Dev.", "Mode. Dev.", "Mode size", "Standard", "Deviation" };
    
                    foreach (var suffix in suffixesToRemove)
                    {
                        int index = rawDataName.IndexOf(suffix, StringComparison.OrdinalIgnoreCase);
                        if (index > 0)
                        {
                            rawDataName = rawDataName.Substring(0, index).Trim();
                            break;
                        }
                    }
    
                    if (!string.IsNullOrWhiteSpace(rawDataName))
                    {
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"{pdfIdentifier} - 使用後備方法找到 Data name: {rawDataName}", 
                            Type = LogType.Info 
                        });
                        return rawDataName;
                    }
                }

                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 未找到 Data name", 
                    Type = LogType.Warn 
                });
                return null;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 提取 Data name 時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
                return null;
            }
        }
        /// <summary>
        /// 提取所有 Diameter on cumulative % 項目
        /// </summary>
        private Dictionary<string, double> ExtractCumulativePercentiles(string pdfText, LogEntry log, string pdfIdentifier)
        {
            var percentiles = new Dictionary<string, double>();

            try
            {
                // 定義所有需要提取的百分位數
                var targetPercentiles = new Dictionary<string, string>
                {
                    { "D10", @"\(\d+\)\s*10\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D25", @"\(\d+\)\s*25\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D50", @"\(\d+\)\s*50\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D75", @"\(\d+\)\s*75\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D80", @"\(\d+\)\s*80\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D90", @"\(\d+\)\s*90\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D99", @"\(\d+\)\s*99\.00\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" },
                    { "D99.99", @"\(\d+\)\s*99\.99\s*\(%\)\s*-\s*([\d.]+)\s*\([^)]+\)" }
                };

                foreach (var kvp in targetPercentiles)
                {
                    string paramName = kvp.Key;
                    string pattern = kvp.Value; // 直接使用完整的模式，不再串接
    
                    var match = Regex.Match(pdfText, pattern);
                    if (match.Success)
                    {
                        string valueStr = match.Groups[1].Value;
                        if (double.TryParse(valueStr, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
                        {
                            percentiles[paramName] = value;
                            log.SubMessages.Add(new LogDetail 
                            { 
                                Message = $"{pdfIdentifier} - 找到 {paramName}: {value} μm", 
                                Type = LogType.Info 
                            });
                        }
                    }
   

                    else
                    {
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"{pdfIdentifier} - 未找到 {paramName} 數值", 
                            Type = LogType.Warn 
                        });
                    }
                }

                return percentiles;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 提取百分位數據時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
                return percentiles;
            }
        }

        /// <summary>
        /// 提取 DMAX 數值 - 找到第一個 Undersize = 100% 的 Diameter 值
        /// 先檢查第一個 Undersize 欄位的所有行，再檢查第二個 Undersize 欄位的所有行，以此類推
        /// </summary>
        private double? ExtractDMAXValue(string pdfText, LogEntry log, string pdfIdentifier)
        {
            try
            {
                // 分析表格數據，尋找第一個 Undersize = 100.000 的 Diameter
                var lines = pdfText.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                
                bool inTable = false;
                List<TableRow> tableRows = new List<TableRow>();
                int maxUndersizeColumns = 0;
                
                // 先收集所有表格數據
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    
                    // 檢查是否開始進入表格區域
                    if (line.Contains("Diameter") && line.Contains("Undersize"))
                    {
                        inTable = true;
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"{pdfIdentifier} - 找到表格開始", 
                            Type = LogType.Info 
                        });
                        continue;
                    }
                    
                    if (inTable)
                    {
                        // 將行分割成欄位
                        var parts = line.Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                        
                        if (parts.Length >= 3) // 至少要有 No., Diameter, 和一個 Undersize 欄位
                        {
                            // 嘗試解析序號和直徑
                            if (int.TryParse(parts[0], out int rowNumber) &&
                                double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double diameter))
                            {
                                var undersizeValues = new List<double>();
                                
                                // 收集所有 Undersize 值
                                for (int colIndex = 2; colIndex < parts.Length; colIndex++)
                                {
                                    if (double.TryParse(parts[colIndex], NumberStyles.Float, CultureInfo.InvariantCulture, out double undersize))
                                    {
                                        undersizeValues.Add(undersize);
                                    }
                                }
                                
                                if (undersizeValues.Count > 0)
                                {
                                    tableRows.Add(new TableRow
                                    {
                                        RowNumber = rowNumber,
                                        Diameter = diameter,
                                        UndersizeValues = undersizeValues
                                    });
                                    
                                    maxUndersizeColumns = Math.Max(maxUndersizeColumns, undersizeValues.Count);
                                }
                            }
                        }
                        else
                        {
                            // 嘗試彈性解析
                            if (!string.IsNullOrWhiteSpace(line) && 
                                !line.Contains("Diameter") && 
                                !line.Contains("No."))
                            {
                                var flexiblePattern = @"(\d+)\s+([\d.]+)\s+([\d.]+(?:\s+[\d.]+)*)";
                                var match = Regex.Match(line, flexiblePattern);
                                
                                if (match.Success)
                                {
                                    if (int.TryParse(match.Groups[1].Value, out int rowNum) &&
                                        double.TryParse(match.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double diam))
                                    {
                                        string undersizeValues = match.Groups[3].Value;
                                        var undersizeParts = undersizeValues.Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                                        
                                        var undersizeList = new List<double>();
                                        foreach (var part in undersizeParts)
                                        {
                                            if (double.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out double undersize))
                                            {
                                                undersizeList.Add(undersize);
                                            }
                                        }
                                        
                                        if (undersizeList.Count > 0)
                                        {
                                            tableRows.Add(new TableRow
                                            {
                                                RowNumber = rowNum,
                                                Diameter = diam,
                                                UndersizeValues = undersizeList
                                            });
                                            
                                            maxUndersizeColumns = Math.Max(maxUndersizeColumns, undersizeList.Count);
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 收集到 {tableRows.Count} 行表格數據，最多 {maxUndersizeColumns} 個 Undersize 欄位", 
                    Type = LogType.Info 
                });
                
                // 按照要求的順序搜尋：先檢查第一個 Undersize 欄位的所有行，再檢查第二個欄位的所有行，以此類推
                for (int columnIndex = 0; columnIndex < maxUndersizeColumns; columnIndex++)
                {
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"{pdfIdentifier} - 檢查第 {columnIndex + 1} 個 Undersize 欄位", 
                        Type = LogType.Info 
                    });
                    
                    // 由上到下檢查當前欄位的所有行
                    foreach (var row in tableRows.OrderBy(r => r.RowNumber))
                    {
                        if (columnIndex < row.UndersizeValues.Count)
                        {
                            double undersizeValue = row.UndersizeValues[columnIndex];
                            
                            // 檢查是否為 100.000%
                            if (Math.Abs(undersizeValue - 100.0) < 0.001)
                            {
                                log.SubMessages.Add(new LogDetail 
                                { 
                                    Message = $"{pdfIdentifier} - 找到第一個 Undersize=100% 的 Diameter: {row.Diameter} μm (第 {row.RowNumber} 行, 第 {columnIndex + 1} 個 Undersize 欄位)", 
                                    Type = LogType.Info 
                                });
                                return row.Diameter;
                            }
                        }
                    }
                }

                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 未找到 DMAX 數值", 
                    Type = LogType.Warn 
                });
                return null;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{pdfIdentifier} - 提取 DMAX 數值時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
                return null;
            }
        }

        /// <summary>
        /// 比較兩個 PDF 的數據並生成結果
        /// </summary>
        private void CompareAndGenerateResults(ParticleAnalysisData data1, ParticleAnalysisData data2, 
            List<ParseRowData> result, LogEntry log)
        {
            // 使用第二個檔案的批號和 SampleName 作為主要結果
            string finalLot = !string.IsNullOrEmpty(data2.LotNumber) ? data2.LotNumber : 
                             (!string.IsNullOrEmpty(data1.LotNumber) ? data1.LotNumber : Lot);
            
            string finalSampleName = data2.SampleName != "NA" ? data2.SampleName : 
                                   (data1.SampleName != "NA" ? data1.SampleName : SampleName);

            // 準備補正計算的原始數據
            var rawData1 = new Dictionary<string, double>(data1.CumulativePercentiles);
            var rawData2 = new Dictionary<string, double>(data2.CumulativePercentiles);
            
            // 添加 DMAX 到原始數據
            if (data1.DMAX.HasValue) rawData1["DMAX"] = data1.DMAX.Value;
            if (data2.DMAX.HasValue) rawData2["DMAX"] = data2.DMAX.Value;

            // 從檔案目錄載入補正設定
            if (Files != null && Files.Count > 0)
            {
                string fileDirectory = System.IO.Path.GetDirectoryName(Files[0].FullName);
                if (!string.IsNullOrEmpty(fileDirectory))
                {
                    try
                    {
                        LaserDataCorrection.LoadConfigFromDirectory(fileDirectory);
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"從目錄 {fileDirectory} 載入補正設定", 
                            Type = LogType.Info 
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"載入補正設定檔失敗: {ex.Message}，使用預設設定", 
                            Type = LogType.Warn 
                        });
                    }
                }
            }

            // 嘗試取得料號進行補正計算
            string partNumber = GetPartNumberFromLot(finalLot, log);
            Dictionary<string, double> finalData = null;

            if (!string.IsNullOrEmpty(partNumber) && LaserDataCorrection.HasCorrectionSettings(partNumber))
            {
                try
                {
                    // 執行補正計算
                    finalData = LaserDataCorrection.CorrectParticleData(rawData1, rawData2, partNumber);
                    
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"成功執行料號 {partNumber} 的補正計算，處理 {finalData.Count} 個參數", 
                        Type = LogType.Info 
                    });
                }
                catch (Exception ex)
                {
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"補正計算失敗: {ex.Message}，使用原始比較邏輯", 
                        Type = LogType.Error 
                    });
                    finalData = null;
                }
            }
            else
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"批號 {finalLot} 對應的料號 {partNumber ?? "未知"} 沒有補正設定，使用原始比較邏輯", 
                    Type = LogType.Info 
                });
            }

            if (finalData != null)
            {
                // 使用補正後的數據生成結果
                GenerateResultsFromCorrectedData(finalData, rawData1, rawData2, result, finalLot, finalSampleName, log);
            }
            else
            {
                // 使用原始比較邏輯
                GenerateResultsFromRawData(data1, data2, result, finalLot, finalSampleName, log);
            }
        }

        /// <summary>
        /// 從批號取得料號
        /// </summary>
        private string GetPartNumberFromLot(string lot, LogEntry log)
        {
            try
            {
                // 使用您現有的 JSR 服務來取得料號
                var partInfo = _jsrService?.GetLotBasPartNo(lot);
                if (partInfo != null)
                {
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"從批號 {lot} 取得料號: {partInfo.PartCategory}", 
                        Type = LogType.Info 
                    });
                    return partInfo.PartCategory;
                }
                
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"無法從批號 {lot} 取得料號資訊", 
                    Type = LogType.Warn 
                });
                return null;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"從批號 {lot} 取得料號時發生錯誤: {ex.Message}", 
                    Type = LogType.Error 
                });
                return null;
            }
        }
        private string GetAGCRawSampleName()
        {
            if (SampleName == "1" || SampleName == "49")
                return "-I";
            else
                return "-F";
        }
        /// <summary>
        /// 從補正後的數據生成結果
        /// </summary>
        private void GenerateResultsFromCorrectedData(Dictionary<string, double> correctedData, 
            Dictionary<string, double> rawData1, Dictionary<string, double> rawData2,
            List<ParseRowData> result, string finalLot, string finalSampleName, LogEntry log)
        {
            foreach (var kvp in correctedData)
            {
                string paramName = kvp.Key ;
                double correctedValue = kvp.Value;
                
                // 特別處理 D50 的比較驗證
                string resultStatus = "PASS";
                if (paramName == "D50" && rawData1.ContainsKey("D50") && rawData2.ContainsKey("D50"))
                {
                    double difference = Math.Abs(rawData1["D50"] - rawData2["D50"]);
                    bool isWithinTolerance = difference <= 0.005;
                    
                    if (!isWithinTolerance)
                    {
                        resultStatus = $"FAIL - 原始差異 {difference:F6} > 0.005";
                    }
                    
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"D50 原始比較: PDF1={rawData1["D50"]:F6}, PDF2={rawData2["D50"]:F6}, 差異={difference:F6}, 補正後值={correctedValue:F6}", 
                        Type = isWithinTolerance ? LogType.Info : LogType.Warn 
                    });
                }

                var parseRowData= new ParseRowData
                {
                    ParameterName = paramName + GetAGCRawSampleName(),
                    Value = Math.Floor(correctedValue * 1000) / 1000,
                    Unit = "μm",
                    Lot = finalLot,
                    SampleName = finalSampleName,
                    Result = resultStatus
                };
                //parseRowData.SourceDataList.Add(new SourceData
                //{
                //    SPCFileName= "PSD N1"+ GetAGCRawSampleName(),
                //    ParameterName=paramName,
                //    OriginalValue =  rawData1[paramName]
                //});
                //parseRowData.SourceDataList.Add(new SourceData
                //{
                //    SPCFileName= "PSD N2" + GetAGCRawSampleName(),
                //    ParameterName =paramName,
                //    OriginalValue =  rawData2[paramName]
                //});

                result.Add(parseRowData);
                
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"{paramName}: 補正後值 = {correctedValue} μm", 
                    Type = LogType.Info 
                });
            }
        }

        /// <summary>
        /// 從原始數據生成結果（原有的邏輯）
        /// </summary>
        private void GenerateResultsFromRawData(ParticleAnalysisData data1, ParticleAnalysisData data2,
            List<ParseRowData> result, string finalLot, string finalSampleName, LogEntry log)
        {
            // 處理所有百分位數據
            var allPercentileKeys = data1.CumulativePercentiles.Keys
                .Union(data2.CumulativePercentiles.Keys)
                .ToList();

            foreach (var key in allPercentileKeys)
            {
                if (data1.CumulativePercentiles.ContainsKey(key) && data2.CumulativePercentiles.ContainsKey(key))
                {
                    double value1 = data1.CumulativePercentiles[key];
                    double value2 = data2.CumulativePercentiles[key];
                    
                    // 特別處理 D50 的比較
                    string resultStatus = "PASS";
                    if (key == "D50")
                    {
                        double difference = Math.Abs(value1 - value2);
                        bool isWithinTolerance = difference <= 0.005;
                        
                        if (!isWithinTolerance)
                        {
                            resultStatus = $"FAIL - 差異 {difference:F6} > 0.005";
                        }
                        
                        log.SubMessages.Add(new LogDetail 
                        { 
                            Message = $"D50 比較: PDF1={value1:F6}, PDF2={value2:F6}, 差異={difference:F6}, 結果={resultStatus}", 
                            Type = isWithinTolerance ? LogType.Info : LogType.Warn 
                        });
                    }

                    // 使用 PDF2 的數值作為最終結果
                    result.Add(new ParseRowData
                    {
                        ParameterName = key + GetAGCRawSampleName(),
                        Value = value2,
                        Unit = "μm",
                        Lot = finalLot,
                        SampleName = finalSampleName,
                        Result = resultStatus
                    });
                }
                else
                {
                    // 處理只有其中一個 PDF 有數據的情況
                    if (data2.CumulativePercentiles.ContainsKey(key))
                    {
                        result.Add(new ParseRowData
                        {
                            ParameterName = key + GetAGCRawSampleName(),
                            Value = data2.CumulativePercentiles[key],
                            Unit = "μm",
                            Lot = finalLot,
                            SampleName = finalSampleName,
                            Result = "PARTIAL - 僅 PDF2 有數據"
                        });
                    }
                    else if (data1.CumulativePercentiles.ContainsKey(key))
                    {
                        result.Add(new ParseRowData
                        {
                            ParameterName = key + GetAGCRawSampleName(),
                            Value = data1.CumulativePercentiles[key],
                            Unit = "μm",
                            Lot = finalLot,
                            SampleName = finalSampleName,
                            Result = "PARTIAL - 僅 PDF1 有數據"
                        });
                    }

                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"{key} - 數據不完整，無法進行完整比較", 
                        Type = LogType.Warn 
                    });
                }
            }

            // 處理 DMAX
            if (data2.DMAX.HasValue)
            {
                result.Add(new ParseRowData
                {
                    ParameterName = "DMAX" + GetAGCRawSampleName(),
                    Value = data2.DMAX.Value,
                    Unit = "μm",
                    Lot = finalLot,
                    SampleName = finalSampleName,
                    Result = "PASS"
                });
                
                log.SubMessages.Add(new LogDetail 
                { 
                    Message = $"DMAX: {data2.DMAX.Value:F6} μm", 
                    Type = LogType.Info 
                });
            }
            else if (data1.DMAX.HasValue)
            {
                result.Add(new ParseRowData
                {
                    ParameterName = "DMAX" + GetAGCRawSampleName(),
                    Value = data1.DMAX.Value,
                    Unit = "μm",
                    Lot = finalLot,
                    SampleName = finalSampleName,
                    Result = "PARTIAL - 僅 PDF1 有數據"
                });
            }
        }

        /// <summary>
        /// 表格行數據結構
        /// </summary>
        private class TableRow
        {
            public int RowNumber { get; set; }
            public double Diameter { get; set; }
            public List<double> UndersizeValues { get; set; } = new List<double>();
        }

        /// <summary>
        /// 粒徑分析數據類別
        /// </summary>
        private class ParticleAnalysisData
        {
            public string DataName { get; set; }
            public string LotNumber { get; set; }
            public string SampleName { get; set; } = "NA";
            public Dictionary<string, double> CumulativePercentiles { get; set; } = new Dictionary<string, double>();
            public double? DMAX { get; set; }
        }
    }
}