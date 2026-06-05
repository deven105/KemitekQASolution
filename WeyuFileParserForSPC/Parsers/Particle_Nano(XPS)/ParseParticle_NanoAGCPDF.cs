using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using System.Text;
using System.Linq;
using System.Windows.Documents;
using System.Windows.Xps.Packaging;
using System.Windows.Markup;
using System.Xml;
using System.IO.Packaging;
using System.Threading;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using WeyuCore_H5.Models.JSR;
//單位記得改 5/5
namespace WeyuSPCService
{
    internal class ParseParticle_NanoAGCPDF : IDocParseType
    {
        private readonly JSRService _jsrService;

        public ParseParticle_NanoAGCPDF() : this(null) { }

        public ParseParticle_NanoAGCPDF(JSRService jsrService)
        {
            _jsrService = jsrService;
        }

        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        // 要處理的目標直徑
        private readonly List<double> targetDiameters = new List<double> { 0.20, 0.29, 0.43, 0.77, 1.03 };

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 解析批號和樣品名稱
                // 例如 "5A253Z-I-2 (Q27-4 n2)" -> 批號="5A253Z", 樣品="I"(初)
                string lotCode = ExtractLotCode(Lot, log);
             
                string sampleDesc = SampleName;

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析批號: {lotCode}, 樣品代碼: {SampleName}, 樣品名稱: {sampleDesc}",
                    Type = LogType.Info
                });

                // 檢查是否有兩個 PDF 檔案傳入
                if (docObjs == null || docObjs.Count < 2)
                {
                    log.SubMessages.Add(new LogDetail { Message = "需要傳入兩個 PDF 檔案進行解析", Type = LogType.Error });
                    return result;
                }

                // 取得 PDF 檔案路徑或 Stream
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

                log.SubMessages.Add(new LogDetail { Message = $"開始解析第一個 PDF 文件", Type = LogType.Info });
                string pdfText1 = ExtractTextFromPDF(pdfReader1, log);

                log.SubMessages.Add(new LogDetail { Message = $"開始解析第二個 PDF 文件", Type = LogType.Info });
                string pdfText2 = ExtractTextFromPDF(pdfReader2, log);

                // 處理第一個 PDF 的數據
                List<ParticleData> particleDataList1 = ExtractSpecificParticleData(pdfText1, log, "PDF 1");

                // 處理第二個 PDF 的數據
                List<ParticleData> particleDataList2 = ExtractSpecificParticleData(pdfText2, log, "PDF 2");
                
                // 應用 ConvertRatio 轉換
                // ApplyConvertRatio(particleDataList1, particleDataList2, log);


                // 進行新邏輯比較並生成結果
                CompareAndGenerateResults(particleDataList1, particleDataList2, result, lotCode, sampleDesc, log);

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
        /// 從 Lot 編號中提取主要批號
        /// 例如從 "5A253Z-I-2 (Q27-4 n2)" 提取 "5A253Z"
        /// </summary>
        private string ExtractLotCode(string lot, LogEntry log)
        {
            if (string.IsNullOrEmpty(lot))
                return string.Empty;

            try
            {
                // 正則表達式匹配批號部分 (通常是破折號前的部分)
                Match match = Regex.Match(lot, @"^([^-]+)");
                if (match.Success && match.Groups.Count > 1)
                {
                    return match.Groups[1].Value.Trim();
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"提取批號時發生錯誤: {ex.Message}",
                    Type = LogType.Warn
                });
            }

            // 如果無法提取，返回原始值
            return lot;
        }

        

     
        /// <summary>
        /// 應用 ConvertRatio 到粒子數據
        /// </summary>
        private void ApplyConvertRatio(List<ParticleData> dataList1, List<ParticleData> dataList2, LogEntry log)
        {
            decimal ratio = ConvertRatio;

            log.SubMessages.Add(new LogDetail
            {
                Message = $"應用轉換比率: {ratio}",
                Type = LogType.Info
            });

            // 應用轉換比率到第一個列表
            foreach (var data in dataList1)
            {
                double originalValue = data.Value;
                data.Value = (double)(ratio * (decimal)data.Value);
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"XPS 1 - 直徑 {data.Diameter} μm: 原始值 = {originalValue}, 轉換後 = {data.Value}",
                    Type = LogType.Info
                });
            }

            // 應用轉換比率到第二個列表
            foreach (var data in dataList2)
            {
                double originalValue = data.Value;
                data.Value = (double)(ratio * (decimal)data.Value);
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"XPS 2 - 直徑 {data.Diameter} μm: 原始值 = {originalValue}, 轉換後 = {data.Value}",
                    Type = LogType.Info
                });
            }
        }

        /// <summary>
        /// 從 PDF 檔案提取文字內容
        /// </summary>
        private string ExtractTextFromPDF(PdfReader reader, LogEntry log)
        {
            StringBuilder text = new StringBuilder();
            try
            {
              
                for (int i = 1; i <= reader.NumberOfPages; i++)
                {
                    text.Append(PdfTextExtractor.GetTextFromPage(reader, i));
                    text.Append("\n");
                }
                log.SubMessages.Add(new LogDetail { Message = $"PDF 文字提取完成，長度: {text.Length}", Type = LogType.Info });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"PDF 文字提取失敗: {ex.Message}", Type = LogType.Error });
            }
            return text.ToString();
        }

        /// <summary>
        /// 從 PDF 文字中提取特定粒徑的數據，適應新的數據格式
        /// </summary>
        private List<ParticleData> ExtractSpecificParticleData(string xpsText, LogEntry log, string xpsIdentifier)
        {
            List<ParticleData> results = new List<ParticleData>();
            HashSet<double> foundDiameters = new HashSet<double>();

            log.SubMessages.Add(new LogDetail { 
                Message = $"{xpsIdentifier} - 開始提取粒子數據，文字長度: {xpsText?.Length ?? 0} 字符", 
                Type = LogType.Info 
            });

            try
            {
                // 先檢查是否包含報表表格標記
                if (xpsText.Contains("Report Table") && xpsText.Contains("Diameter") && xpsText.Contains("#/mL"))
                {
                    // 使用更精確的正則表達式匹配報表表格中的數據行
                    // 尋找像 "0.20 --- 0.29 *   6432 2.85E6 3.14E6 0.23 10.4" 這樣的行
                    string diameterRangePattern = @"(\d+\.\d+)\s+---\s+(\d+\.\d+)\s+\*\s+(\d+)\s+([0-9.E+-]+)\s+";
                    var matches = Regex.Matches(xpsText, diameterRangePattern);
                    
                    log.SubMessages.Add(new LogDetail { 
                        Message = $"{xpsIdentifier} - 找到 {matches.Count} 個直徑範圍匹配", 
                        Type = LogType.Info 
                    });

                    // 如果沒有找到匹配，嘗試另一種格式
                    if (matches.Count == 0)
                    {
                        diameterRangePattern = @"(\d+\.\d+)\s+---\s+(\d+\.\d+)[\s*]+(\d+)\s+([0-9.E+-]+)\s+";
                        matches = Regex.Matches(xpsText, diameterRangePattern);
                        log.SubMessages.Add(new LogDetail { 
                            Message = $"{xpsIdentifier} - 使用備用格式找到 {matches.Count} 個直徑範圍匹配", 
                            Type = LogType.Info 
                        });
                    }

                    foreach (Match match in matches)
                    {
                        if (match.Groups.Count >= 5)
                        {
                            // 提取直徑範圍的下限作為標示直徑
                            string lowerDiameter = match.Groups[1].Value;
                            string upperDiameter = match.Groups[2].Value;
                            string particleCount = match.Groups[3].Value; // 可能不需要
                            string partPerMl = match.Groups[4].Value;

                            double lowerDiameterValue, upperDiameterValue, partPerMlValue;
                            
                            if (double.TryParse(lowerDiameter, System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out lowerDiameterValue) &&
                                double.TryParse(upperDiameter, System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out upperDiameterValue))
                            {
                                // 檢查直徑範圍的下限是否與目標直徑接近
                                var matchedDiameter = targetDiameters.FirstOrDefault(d => 
                                    Math.Abs(d - lowerDiameterValue) < 0.02);
                                
                                if (matchedDiameter != 0 && !foundDiameters.Contains(matchedDiameter))
                                {
                                    // 處理科學計數法格式 (如 2.85E6)
                                    if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                        System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                    {
                                        // 如果值為0，記錄但仍然添加到結果
                                        if (partPerMlValue == 0)
                                        {
                                            log.SubMessages.Add(new LogDetail
                                            {
                                                Message = $"{xpsIdentifier} - 直徑 {matchedDiameter} μm (範圍 {lowerDiameterValue}-{upperDiameterValue}) 的 #/mL 值為 0",
                                                Type = LogType.Warn
                                            });
                                        }

                                        results.Add(new ParticleData
                                        {
                                            Diameter = matchedDiameter, // 使用標準直徑值
                                            DiameterDescr = $"{lowerDiameterValue:0.00}~{upperDiameterValue:0.00}", // 使用標準直徑值
                                            Value = partPerMlValue,
                                            Unit = "#/mL"
                                        });

                                        // 標記此直徑已經處理過
                                        foundDiameters.Add(matchedDiameter);

                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"{xpsIdentifier} - 找到直徑 {matchedDiameter} μm (範圍 {lowerDiameterValue}-{upperDiameterValue}) 的 #/mL 值: {partPerMlValue}",
                                            Type = LogType.Info
                                        });
                                    }
                                    else
                                    {
                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"{xpsIdentifier} - 無法解析直徑 {lowerDiameterValue}-{upperDiameterValue} μm 的 #/mL 值: '{partPerMl}'",
                                            Type = LogType.Warn
                                        });
                                    }
                                }
                            }
                        }
                    }

                    // 檢查是否有遺漏的目標直徑
                    foreach (var targetDiameter in targetDiameters)
                    {
                        if (!foundDiameters.Contains(targetDiameter))
                        {
                            // 嘗試使用區間匹配
                            bool rangeMatched = false;
                            
                            foreach (Match match in matches)
                            {
                                if (match.Groups.Count >= 3)
                                {
                                    double lowerDiameterValue, upperDiameterValue;
                                    if (double.TryParse(match.Groups[1].Value, System.Globalization.NumberStyles.Float,
                                        System.Globalization.CultureInfo.InvariantCulture, out lowerDiameterValue) &&
                                        double.TryParse(match.Groups[2].Value, System.Globalization.NumberStyles.Float,
                                        System.Globalization.CultureInfo.InvariantCulture, out upperDiameterValue))
                                    {
                                        // 檢查目標直徑是否在此範圍內
                                        if (targetDiameter >= lowerDiameterValue && targetDiameter < upperDiameterValue)
                                        {
                                            string partPerMl = match.Groups[4].Value;
                                            double partPerMlValue;
                                            
                                            if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                                System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                            {
                                                results.Add(new ParticleData
                                                {
                                                    Diameter = targetDiameter,
                                                    DiameterDescr = $"{lowerDiameterValue:0.00}~{upperDiameterValue:0.00}", // 使用標準直徑值
                                                    Value = partPerMlValue,
                                                    Unit = "#/mL"
                                                });
                                                
                                                foundDiameters.Add(targetDiameter);
                                                rangeMatched = true;
                                                
                                                log.SubMessages.Add(new LogDetail
                                                {
                                                    Message = $"{xpsIdentifier} - 通過範圍匹配找到直徑 {targetDiameter} μm (在 {lowerDiameterValue}-{upperDiameterValue} 範圍內) 的 #/mL 值: {partPerMlValue}",
                                                    Type = LogType.Info
                                                });
                                                
                                                break;
                                            }
                                        }
                                    }
                                }
                            }
                            
                            if (!rangeMatched)
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"{xpsIdentifier} - 未找到直徑 {targetDiameter} μm 的數據",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                }
                else
                {
                    // 如果沒有找到報表表格標記，嘗試使用通用表格格式
                    var tablePattern = @"([0-9.]+)\s+([0-9]+)\s+([0-9.E+-]+)\s+([0-9.E+-]+)";
                    var tableMatches = Regex.Matches(xpsText, tablePattern);

                    log.SubMessages.Add(new LogDetail { 
                        Message = $"{xpsIdentifier} - 使用通用格式找到 {tableMatches.Count} 個表格數據匹配", 
                        Type = LogType.Info 
                    });

                    foreach (Match match in tableMatches)
                    {
                        // 處理類似 "0.56 123 456 789" 格式的行
                        if (match.Groups.Count >= 5)
                        {
                            string diameter = match.Groups[1].Value;
                            string partPerMl = match.Groups[3].Value; // 假設第三個值是 #/mL

                            double diameterValue;
                            if (double.TryParse(diameter, System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out diameterValue))
                            {
                                // 檢查是否與目標直徑接近（允許一定範圍的誤差）
                                var matchedDiameter = targetDiameters.FirstOrDefault(d => Math.Abs(d - diameterValue) < 0.02);
                                
                                if (matchedDiameter != 0 && !foundDiameters.Contains(matchedDiameter))
                                {
                                    double partPerMlValue;
                                    if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                        System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                    {
                                        results.Add(new ParticleData
                                        {
                                            Diameter = matchedDiameter, // 使用標準直徑值
                                            DiameterDescr = $"{matchedDiameter:0.00}", // 使用標準直徑值
                                            Value = partPerMlValue,
                                            Unit = "#/mL"
                                        });

                                        // 標記此直徑已經處理過
                                        foundDiameters.Add(matchedDiameter);

                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"{xpsIdentifier} - 找到直徑 {matchedDiameter} μm 的 #/mL 值: {partPerMlValue}",
                                            Type = LogType.Info
                                        });
                                    }
                                }
                            }
                        }
                    }
                }

                // 記錄成功提取的數據數量
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"{xpsIdentifier} - 成功提取 {results.Count} 筆數據",
                    Type = LogType.Info
                });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"{xpsIdentifier} - 解析數據時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return results;
        }
        private string GetAGCRawSampleName()
        {
            if (SampleName == "1" || SampleName == "49")
                return "-I";
            else
                return "-F";
        }
        /// <summary>
        /// 使用新標準比較兩個 PDF 的數據並生成結果
        /// </summary>
        private void CompareAndGenerateResults(List<ParticleData> dataList1, List<ParticleData> dataList2,
            List<ParseRowData> result, string lotCode, string sampleDesc, LogEntry log)
        {
            if (Files != null && Files.Count > 0)
            {
                string fileDirectory = System.IO.Path.GetDirectoryName(Files[0].FullName);
                if (!string.IsNullOrEmpty(fileDirectory))
                {
                    try
                    {
                        AccusizerNanoDataCorrection.LoadConfigFromDirectory(fileDirectory);
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"從目錄 {fileDirectory} 載入 Nano 補正設定",
                            Type = LogType.Info
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"載入 Nano 補正設定檔失敗: {ex.Message}，使用預設設定",
                            Type = LogType.Warn
                        });
                    }
                }
            }

            var rawData1 = dataList1.ToDictionary(d => $"{d.DiameterDescr}", d => d.Value);
            var rawData2 = dataList2.ToDictionary(d => $"{d.DiameterDescr}", d => d.Value);
            
            Dictionary<string, double> correctedData = null;
            string partNumber = GetPartNumberFromLot(Lot, log);
            if (!string.IsNullOrEmpty(partNumber) && AccusizerNanoDataCorrection.HasCorrectionSettings(partNumber))
            {
                try
                {
                    correctedData = AccusizerNanoDataCorrection.CorrectParticleData(rawData1, rawData2, partNumber);
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"成功執行料號 {partNumber} 的 Nano 補正計算，處理 {correctedData.Count} 個參數",
                        Type = LogType.Info
                    });

                    foreach (var correctedItem in correctedData)
                    {
                        string paramKey = correctedItem.Key;
                        double correctedValue = correctedItem.Value;
                            
                        // 取得原始值
                        double originalValue1 = rawData1.TryGetValue(paramKey, out double val1) ? val1 : 0;
                        double originalValue2 = rawData2.TryGetValue(paramKey, out double val2) ? val2 : 0;
                        double originalAverage = (originalValue1 + originalValue2) / 2.0;
                            
                        // 取得補正公式資訊
                        string formula = "未提供";
                        try
                        {
                            // 嘗試從 AccusizerNanoDataCorrection 取得補正公式
                            formula = AccusizerNanoDataCorrection.GetCorrectionFormula(partNumber, paramKey) ?? "未提供";
                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"取得補正公式失敗 - 參數: {paramKey}, 錯誤: {ex.Message}",
                                Type = LogType.Warn
                            });
                        }
                            
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"Nano 補正詳情 - 參數: {paramKey}, 原始值1: {originalValue1:F0}, 原始值2: {originalValue2:F0}, 原始平均: {originalAverage:F0}, 補正後: {correctedValue:F0}, 補正公式: {formula}",
                            Type = LogType.Info
                        });
                    }
                }
                catch (Exception ex)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"Nano 補正計算失敗: {ex.Message}，使用原始數據",
                        Type = LogType.Error
                    });
                    correctedData = null;
                }
            }
            else
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {Lot} 對應的料號 {partNumber ?? "未知"} 沒有 Nano 補正設定，使用原始數據",
                    Type = LogType.Info
                });
            }
            // 收集每個直徑的結果
            Dictionary<double, ParseRowData> resultDict = new Dictionary<double, ParseRowData>();

            foreach (var diameter in targetDiameters)
            {
                // 找到對應直徑的數據
                var data1 = dataList1.FirstOrDefault(d => Math.Abs(d.Diameter - diameter) < 0.02);
                var data2 = dataList2.FirstOrDefault(d => Math.Abs(d.Diameter - diameter) < 0.02);

                if (data1 != null && data2 != null)
                {
                    double originalValue1 = dataList1.Find(p => (p.Diameter == diameter))?.Value ?? 0;
                    
                    double originalValue2 = dataList2.Find(p => (p.Diameter == diameter))?.Value ?? 0;

                    // 計算較大和較小的值
                    double maxValue = Math.Max(data1.Value, data2.Value);
                    double minValue = Math.Min(data1.Value, data2.Value);

                    // 計算差值
                    double diff = maxValue - minValue;

                    // 計算平均值
                    double average = (data1.Value + data2.Value) / 2.0;

                    // 計算比例 MAX/MIN                    
                    double ratio = Math.Round(maxValue / minValue, 2);

                    var paraName = $"{data1.DiameterDescr}μm".Replace("~", "-") + GetAGCRawSampleName();

                   // var paraName = sampleDesc == "NA" ? $"{data1.DiameterDescr}" : $"{data1.DiameterDescr}-{sampleDesc}";

                    double finalValue = average;
                    
                    if (correctedData != null && correctedData.TryGetValue(data1.DiameterDescr, out double corrected))
                    {
                        finalValue = corrected;
                    }


                    var parseRowData = new ParseRowData
                    {
                        ParameterName = paraName,
                        Value = finalValue,
                        Unit = "#/mL",
                        Lot = lotCode,
                        SampleName = SampleName,
                        Result = "PASS" 
                    };
      
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName= "LPC(5點) N1" + GetAGCRawSampleName(),
                    //    ParameterName= $"{data1.DiameterDescr}μm".Replace("~","-"),
                    //    OriginalValue =  originalValue1
                    //});
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName= "LPC(5點) N2" + GetAGCRawSampleName(),
                    //    ParameterName= $"{data2.DiameterDescr}μm".Replace("~","-"),
                    //    OriginalValue = originalValue2
                    //});

                    // 為該直徑創建結果
                    resultDict[diameter] = parseRowData;

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"直徑 {diameter} μm: XPS1={data1.Value}, XPS2={data2.Value}, " +
                                 $"差異={diff}, 平均={average}, 比例={ratio:F2}, 結果={resultDict[diameter].Result}",
                        Type =LogType.Info 
                    });
                }
                else
                {
                    // 缺少數據
                    string errorMessage = string.Empty;

                    if (data1 == null && data2 == null)
                    {
                        errorMessage = $"兩個 XPS 都缺少直徑 {diameter} μm 的數據";
                    }
                    else if (data1 == null)
                    {
                        errorMessage = $"XPS1 缺少直徑 {diameter} μm 的數據";
                    }
                    else
                    {
                        errorMessage = $"XPS2 缺少直徑 {diameter} μm 的數據";
                    }

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = errorMessage,
                        Type = LogType.Warn
                    });

                    // 為該直徑創建結果
                    resultDict[diameter] = new ParseRowData
                    {
                        ParameterName = $"{diameter}μm",
                        Value = null,
                        Unit = "#/mL",
                        Lot = lotCode,
                        SampleName = SampleName,
                        Result = $"FAIL - {errorMessage}"
                    };
                }
            }
            
            // 生成最終結果
            foreach (var diameter in targetDiameters)
            {
                if (resultDict.ContainsKey(diameter))
                {
                    // 將結果加入到列表中
                    result.Add(resultDict[diameter]);
                }
            }
        }

        private string GetPartNumberFromLot(string lot, LogEntry log)
        {
            try
            {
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

        /// <summary>
        /// 粒子數據類別
        /// </summary>
        private class ParticleData
        {
            public double Diameter { get; set; }
            public string DiameterDescr { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
        }
    }
}

