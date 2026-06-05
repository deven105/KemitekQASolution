using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using WeyuCore_H5;
using WeyuCore_H5.Models.JSR;

namespace WeyuSPCService
{
    /// <summary>
    /// 針對 AGC 粒子分析報告的 PDF 解析器。
    /// 功能與 ParseParticleAGCXPS 相同，但資料來源為 PDF 檔案。
    /// </summary>
    internal class ParseParticleAGCPDF : IDocParseType
    {
        private readonly JSRService _jsrService;

        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";
        public bool IsDIWater { get; set; } =false;

        public ParseParticleAGCPDF(JSRService jsrService = null)
        {
            _jsrService = jsrService;
            Files = new List<FileInfo>();
        }

        /// <summary>
        /// 解析兩個 PDF 檔案並回傳結果。
        /// </summary>
        public List<ParseRowData> Parse(List<object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 檢查是否有兩個 PDF 檔案傳入
                if (docObjs == null || docObjs.Count < 2)
                {
                    log.SubMessages.Add(new LogDetail { Message = "需要傳入兩個 PDF 檔案進行解析", Type = LogType.Error });
                    return result;
                }

                // 從外部傳入的 docObj 取得 PdfReader 物件
                PdfReader pdfReader1 = docObjs[0] as PdfReader;
                if (pdfReader1 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第一個 docObj 無法轉換為 PdfReader 物件", Type = LogType.Error });
                    return result;
                }

                PdfReader pdfReader2 = docObjs[1] as PdfReader;
                if (pdfReader2 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第二個 docObj 無法轉換為 PdfReader 物件", Type = LogType.Error });
                    return result;
                }

                log.SubMessages.Add(new LogDetail { Message = "開始解析第一個 PDF 文件", Type = LogType.Info });
                string pdfText1 = ExtractTextFromPDF(pdfReader1);

                log.SubMessages.Add(new LogDetail { Message = "開始解析第二個 PDF 文件", Type = LogType.Info });
                string pdfText2 = ExtractTextFromPDF(pdfReader2);

                // 解析各自的粒徑資料
                List<ParticleData> particleDataList1 = ExtractSpecificParticleData(pdfText1, log, "PDF 1");
                List<ParticleData> particleDataList2 = ExtractSpecificParticleData(pdfText2, log, "PDF 2");

                // 進行比較並生成結果
                CompareAndGenerateResults(particleDataList1, particleDataList2, result, log, spcGroup);
                //將result value為 null的項目移除
                result.RemoveAll(r => r.Value == null);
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
        /// 從 PDF 檔案提取文字內容。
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
        /// 從 PDF 文字中提取特定粒徑的 Part/mL 資料。
        /// </summary>
        private List<ParticleData> ExtractSpecificParticleData(string pdfText, LogEntry log, string pdfIdentifier)
        {
            List<ParticleData> results = new List<ParticleData>();

            // 目標直徑值
            // 原需求僅處理 0.56 與 0.97 μm，後續需求新增了 0.57 及 0.93 μm
            // 此處一併列出所有需要比對的直徑
            List<double> targetDiameters = new List<double> {0.57, 0.93, 0.56, 0.97, 0.20, 0.29, 0.80, 0.95};
            HashSet<double> foundDiameters = new HashSet<double>();

            try
            {
                // 提取粒徑分布表格數據 - 支援科學符號
                var tablePattern = @"([0-9.]+)\s+([0-9]+)\s+([0-9]+)\s+([0-9.]+[Ee][+-]?[0-9]+|[0-9.]+)";
                var tableMatches = Regex.Matches(pdfText, tablePattern);

                foreach (Match match in tableMatches)
                {
                    // 只需要 4 個欄位（直徑、# Part.、Cum Num、# Part./ml）
                    if (match.Groups.Count >= 5)
                    {
                        string diameter = match.Groups[1].Value;
                        string partPerMl = match.Groups[4].Value;

                        double diameterValue;
                        if (double.TryParse(diameter, System.Globalization.NumberStyles.Float,
                            System.Globalization.CultureInfo.InvariantCulture, out diameterValue))
                        {
                            // 檢查是否為目標直徑且尚未記錄
                            if (targetDiameters.Contains(diameterValue) && !foundDiameters.Contains(diameterValue))
                            {
                                double partPerMlValue;
                                if (double.TryParse(partPerMl,
                                    System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowExponent,
                                    System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                {
                                    results.Add(new ParticleData
                                    {
                                        Diameter = diameterValue,
                                        Value = partPerMlValue,
                                        Unit = "Part/mL"
                                    });

                                    foundDiameters.Add(diameterValue);

                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{pdfIdentifier} - 找到直徑 {diameterValue} μm 的 Part/mL 值: {partPerMlValue:E2} (原始值: {partPerMl})",
                                        Type = LogType.Info
                                    });
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{pdfIdentifier} - 無法解析直徑 {diameterValue} μm 的 Part/mL 值: {partPerMl}",
                                        Type = LogType.Warn
                                    });
                                }
                            }
                        }
                    }
                }

                // 記錄成功提取的數據數量
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"{pdfIdentifier} - 成功提取 {results.Count} 筆數據",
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
        /// 比較兩個 PDF 的數據並生成結果。
        /// </summary>
        private void CompareAndGenerateResults(List<ParticleData> dataList1, List<ParticleData> dataList2, List<ParseRowData> result, LogEntry log, string spcGroup)
        {
            // 與資料擷取相同，需比對的直徑集合
            List<double> targetDiameters = new List<double> {0.57, 0.93, 0.56, 0.97, 0.20, 0.29, 0.80, 0.95};
            string sampleDesc = SampleName;

            // 準備原始數據字典供補正使用
            var rawData1 = dataList1.ToDictionary(d => $"≧{d.Diameter}", d => d.Value);
            var rawData2 = dataList2.ToDictionary(d => $"≧{d.Diameter}", d => d.Value);

            Dictionary<string, double> correctedData = null;

            // 從檔案目錄載入補正設定
            if (Files != null && Files.Count > 0)
            {
                string fileDirectory = System.IO.Path.GetDirectoryName(Files[0].FullName);
                if (!string.IsNullOrEmpty(fileDirectory))
                {
                    try
                    {
                        AccusizerDataCorrection.LoadAGCConfigFromDirectory(fileDirectory);
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"從目錄 {fileDirectory} 載入 AGC 補正設定",
                            Type = LogType.Info
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"載入 AGC 補正設定檔失敗: {ex.Message}，使用預設設定",
                            Type = LogType.Warn
                        });
                    }
                }
            }

            // 嘗試取得料號並執行補正
            string partNumber = GetPartNumberFromLot(Lot, log);
            if (!string.IsNullOrEmpty(partNumber) && AccusizerDataCorrection.HasAGCCorrectionSettings(partNumber))
            {
                try
                {
                    correctedData = AccusizerDataCorrection.CorrectAGCParticleData(rawData1, rawData2, partNumber);
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"成功執行料號 {partNumber} 的 AGC 補正計算，處理 {correctedData.Count} 個參數",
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
                            // 嘗試從 AccusizerDataCorrection 取得補正公式
                            formula = AccusizerDataCorrection.GetCorrectionFormula(partNumber, paramKey) ?? "未提供";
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
                        Message = $"AGC 補正計算失敗: {ex.Message}，使用原始數據",
                        Type = LogType.Error
                    });
                    correctedData = null;
                }
            }
            else
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {Lot} 對應的料號 {partNumber ?? "未知"} 沒有 AGC 補正設定，使用原始數據",
                    Type = LogType.Info
                });
            }

            bool allPassed = true;
            string failReason = string.Empty;
            Dictionary<double, ParseRowData> resultDict = new Dictionary<double, ParseRowData>();

            foreach (var diameter in targetDiameters)
            {
                if (spcGroup.Contains("洗槽水") && diameter != 0.56)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"直徑 {diameter} μm : 如果是洗槽水組別，僅處理 0.56 μm 的數據",
                        Type = LogType.Info
                    });
                    continue;
                }
                double originalValue1 = rawData1.TryGetValue("≧"+diameter.ToString(), out double val1) ? val1 : 0;
                double originalValue2 = rawData2.TryGetValue("≧"+diameter.ToString(), out double val2) ? val2 : 0;
                 
                var data1 = dataList1.FirstOrDefault(d => d.Diameter == diameter);
                var data2 = dataList2.FirstOrDefault(d => d.Diameter == diameter);

                if (data1 != null && data2 != null)
                {
                    double diff = Math.Abs(data1.Value - data2.Value);
                    double average = (data1.Value + data2.Value) / 2.0;
                    double ratio = (diff / average) * 100;
                    // 目前僅對 0.56 套用 20% 差異判定，其餘直徑僅進行資料記錄
                    bool isPassed =
                        (diameter == 0.56)
                            ? (ratio <= 20.0 || spcGroup.Contains("洗槽水"))
                            : true;
                    //驗證中
                    var diameterAlias = diameter.ToString();
                    if (diameter <= 0.2)
                        diameterAlias = $"0.2";
                    else if (diameter <= 0.3)
                        diameterAlias = $"0.29";
                    else if (diameter <= 0.6)
                        diameterAlias = $"0.57";
                    else if (diameter <= 0.8)
                        diameterAlias = $"0.79";
                    else if (diameter <= 1)
                        diameterAlias = $"0.98";
                    var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}μm{GetAGCRawSampleName()}";
                    if (IsDIWater)
                        paraName= "DIW-" + diameter;
                    double finalValue = data2.Value;
                    string paramKey = $"≧{diameter}";
                    if (correctedData != null && correctedData.ContainsKey(paramKey))
                    {
                        finalValue = correctedData[paramKey];
                    }
                    if (EquipmentName == "Q27-5" || EquipmentName == "Q27-7")
                    {
                        paraName = (diameter < 0.6 ? "≧0.57um" : "≧0.98um")+ GetAGCRawSampleName();
                    }
                    else if (EquipmentName == "Q27-10")
                    {
                        var diameterName = $">={diameter}μm";
                        
                        
                        if (diameter <= 0.2)
                            diameterName = $">=0.2μm";
                        else if (diameter <= 0.3)
                            diameterName = $">=0.29μm";
                        else if (diameter <= 0.6)
                            diameterName = $">=0.57μm";
                        else if (diameter <= 0.8)
                            diameterName = $">=0.79μm";
                        else if (diameter <= 1)
                            diameterName = $">=0.98μm";

                        paraName = diameterName + GetAGCRawSampleName();

                    }
                    var parseRowData = new ParseRowData
                    {
                        ParameterName = paraName,
                        Value = finalValue,
                        Unit = "Part./ml",
                        Lot = Lot,
                        SampleName = SampleName,
                        Result = isPassed ? "PASS" : $"FAIL - 數據差異 ({ratio:F2}%) 大於 20%"
                    };
                    /*
                    if (EquipmentName=="Q27-5" || EquipmentName=="Q27-7")
                    { 
                        parseRowData.SourceDataList.Add(new SourceData
                        {
                            SPCFileName= "LPC(2點) N1" + GetAGCRawSampleName(),
                            ParameterName= diameter < 0.6 ? "≧0.56um" : "≧0.97um",
                            OriginalValue =  originalValue1
                        });
                        parseRowData.SourceDataList.Add(new SourceData
                        {
                            SPCFileName= "LPC(2點) N2" + GetAGCRawSampleName(),
                            ParameterName= diameter < 0.6 ? "≧0.56um" : "≧0.97um",
                            OriginalValue = originalValue2
                        });
                    }
                    else if (EquipmentName=="Q27-10")
                    { 
                        var diameterName= $">={diameter}μm";
                        if (diameter<=0.2)
                            diameterName= $">=0.2μm";
                        else if (diameter<=0.3)
                            diameterName= $">=0.29μm";
                        else if (diameter<=0.6)
                            diameterName= $">=0.57μm";
                        else if (diameter<=0.8)
                            diameterName= $">=0.79μm";
                        else if (diameter<=1)
                            diameterName= $">=0.98μm";
                        parseRowData.SourceDataList.Add(new SourceData
                        {
                            SPCFileName= "LPC(A9000) N1" + GetAGCRawSampleName(),
                            ParameterName= diameterName,
                            OriginalValue =  originalValue1
                        });
                        parseRowData.SourceDataList.Add(new SourceData
                        {
                            SPCFileName= "LPC(A9000) N2" + GetAGCRawSampleName(),
                            ParameterName=diameterName,
                            OriginalValue = originalValue2
                        });
                    }
                    */
                    resultDict[diameter] = parseRowData;
                    if (!isPassed)
                    {
                        allPassed = false;
                        failReason += $"直徑 {diameter} μm 的數據差異 ({ratio:F2}%) 大於 20%; ";

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"直徑 {diameter} μm: PDF1={data1.Value}, PDF2={data2.Value}, 差異={diff}, 平均={average}, 比例={ratio:F2}%, 結果=FAIL",
                            Type = LogType.Warn
                        });
                    }
                    else
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"直徑 {diameter} μm: PDF2={data2.Value}, 比例={ratio:F2}%, 結果=PASS",
                            Type = LogType.Info
                        });
                    }
                }
                else
                {
                    allPassed = false;
                    string errorMessage = string.Empty;

                    if (data1 == null && data2 != null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"PDF1 缺少直徑 {diameter} μm 的數據",
                            Type = LogType.Warn
                        });
                        errorMessage = $"PDF1 缺少直徑 {diameter} μm 的數據，無法比較";
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";
                        if (IsDIWater)
                            paraName= "DIW-" + diameter;
                        double finalValue = data2.Value;
                        string paramKey = $"≧{diameter}";
                        if (correctedData != null && correctedData.ContainsKey(paramKey))
                        {
                            finalValue = correctedData[paramKey];
                        }

                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = finalValue,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }
                    else if (data1 != null && data2 == null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"PDF2 缺少直徑 {diameter} μm 的數據",
                            Type = LogType.Warn
                        });
                        errorMessage = $"PDF2 缺少直徑 {diameter} μm 的數據";
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";
                        if (IsDIWater)
                            paraName= "DIW-" + diameter;
                        double? finalValue = null;
                        string paramKey = $"≧{diameter}";
                        if (correctedData != null && correctedData.ContainsKey(paramKey))
                        {
                            finalValue = correctedData[paramKey];
                        }

                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = finalValue,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }
                    else
                    {
                        errorMessage = $"兩個 PDF 都缺少直徑 {diameter} μm 的數據";
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = errorMessage,
                            Type = LogType.Warn
                        });
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";
                        if (IsDIWater)
                            paraName= "DIW-" + diameter;
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = null,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }

                    failReason += errorMessage + "; ";
                }
            }

            foreach (var diameter in targetDiameters)
            {
                if (resultDict.ContainsKey(diameter))
                {
                    var rowData = resultDict[diameter];
                    if (!allPassed && rowData.Result == "PASS")
                    {
                        rowData.Result = "PARTIAL - 此直徑通過但其他直徑未通過";
                    }
                    result.Add(rowData);
                }
            }
        }

        /// <summary>
        /// 從批號取得料號。
        /// </summary>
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
        /// 粒子數據類別。
        /// </summary>
        private class ParticleData
        {
            public double Diameter { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
        }
    }
}

