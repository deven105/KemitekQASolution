using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using System.Text;
using Microsoft.Office.Interop.Excel;
using System.Linq;

namespace WeyuSPCService
{
    internal class ParseParticlePDF : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; }=-1;

        public string SampleName{ get; set; }="NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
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
                string pdfText1 = ExtractTextFromPDF(pdfReader1);

                log.SubMessages.Add(new LogDetail { Message = $"開始解析第二個 PDF 文件", Type = LogType.Info });
                string pdfText2 = ExtractTextFromPDF(pdfReader2);

                // 處理第一個 PDF 的數據
                List<ParticleData> particleDataList1 = ExtractSpecificParticleData(pdfText1, log, "PDF 1");

                // 處理第二個 PDF 的數據
                List<ParticleData> particleDataList2 = ExtractSpecificParticleData(pdfText2, log, "PDF 2");

                // 進行比較並生成結果
                CompareAndGenerateResults(particleDataList1, particleDataList2, result, log, spcGroup);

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
        /// 從 PDF 文字中提取特定粒徑的 partPerMl 數據
        /// </summary>
        private List<ParticleData> ExtractSpecificParticleData(string pdfText, LogEntry log, string pdfIdentifier)
        {
            List<ParticleData> results = new List<ParticleData>();

            // 目標直徑值
            List<double> targetDiameters = new List<double> { 0.56, 1.01, 1.29 };
            HashSet<double> foundDiameters = new HashSet<double>();

            try
            {
                // 提取粒徑分布表格數據 - 只需要前四欄
                var tablePattern = @"([0-9.]+)\s+([0-9]+)\s+([0-9]+)\s+([0-9]+)";
                var tableMatches = Regex.Matches(pdfText, tablePattern);

                foreach (Match match in tableMatches)
                {
                    // 現在只需要 4 個群組（直徑、# Part.、Cum Num、# Part./ml）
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
                                if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Float,
                                    System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                {
                                    results.Add(new ParticleData
                                    {
                                        Diameter = diameterValue,
                                        Value = partPerMlValue,
                                        Unit = "Part/mL"
                                    });

                                    // 標記此直徑已經處理過
                                    foundDiameters.Add(diameterValue);

                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{pdfIdentifier} - 找到直徑 {diameterValue} μm 的 Part/mL 值: {partPerMlValue}",
                                        Type = LogType.Info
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
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"{pdfIdentifier} - 未找到直徑 {targetDiameter} μm 的數據",
                            Type = LogType.Warn
                        });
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

        /// <summary>
        /// 比較兩個 PDF 的數據並生成結果
        /// </summary>
        private void CompareAndGenerateResults(List<ParticleData> dataList1, List<ParticleData> dataList2, List<ParseRowData> result, LogEntry log ,string spcGroup)
        {
            // 目標直徑值
            List<double> targetDiameters = new List<double> { 0.56, 1.01, 1.29 };
            string sampleDesc = ExtractSampleDesc(SampleName);
            if (spcGroup.Contains("洗槽水"))
                sampleDesc="NA";
            // 用於追蹤整體通過狀態
            bool allPassed = true;
            string failReason = string.Empty;

            // 收集每個直徑的結果，稍後會一次性添加到結果列表中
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
                    // 如果是洗槽水組別，僅處理 0.56 μm 的數據
                    continue;
                }
                // 找到對應直徑的數據
                var data1 = dataList1.FirstOrDefault(d => d.Diameter == diameter);
                var data2 = dataList2.FirstOrDefault(d => d.Diameter == diameter);

                if (data1 != null && data2 != null)
                {
                    // 計算大減小
                    double diff = Math.Abs(data1.Value - data2.Value);

                    // 計算平均值
                    double average = (data1.Value + data2.Value) / 2.0;

                    // 計算比例
                    double ratio = (diff / average) * 100;

                    // 判斷是否符合標準
                    bool isPassed = diameter != 0.56 || ratio <= 20.0 || spcGroup.Contains("洗槽水");
                    var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";

                    // 為該直徑創建結果 - 無論通過與否都添加到結果中
                    resultDict[diameter] = new ParseRowData
                    {
                        ParameterName = paraName,
                        Value = data2.Value,  // 使用 PDF2 的數值
                        Unit = "counts/ml",
                        Lot = Lot,
                        SampleName = SampleName,
                        Result = isPassed ? "PASS" : $"FAIL - 數據差異 ({ratio:F2}%) 大於 20%"
                    };

                    if (!isPassed)
                    {
                        // 記錄失敗原因
                        allPassed = false;
                        failReason += $"直徑 {diameter} μm 的數據差異 ({ratio:F2}%) 大於 20%; ";

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"直徑 {diameter} μm: PDF1={data1.Value}, PDF2={data2.Value}, " +
                                     $"差異={diff}, 平均={average}, 比例={ratio:F2}%, 結果=FAIL",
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
                    // 如果缺少數據，整體結果也為失敗
                    allPassed = false;
                    string errorMessage = string.Empty;

                    // 記錄缺失的數據
                    if (data1 == null && data2 != null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"PDF1 缺少直徑 {diameter} μm 的數據",
                            Type = LogType.Warn
                        });
                        errorMessage = $"PDF1 缺少直徑 {diameter} μm 的數據，無法比較";
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";
                        // 為該直徑創建結果 - 如果有 PDF2 數據，則使用它
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = data2.Value,
                            Unit = "counts/ml",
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
                        // 為該直徑創建結果 - 沒有 PDF2 數據，所以 Value 為 null
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = null,
                            Unit = "counts/ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }
                    else // 兩者都為 null
                    {
                        errorMessage = $"兩個 PDF 都缺少直徑 {diameter} μm 的數據";
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = errorMessage,
                            Type = LogType.Warn
                        });
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";

                        // 為該直徑創建結果 - 兩個 PDF 都沒有數據
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = null,
                            Unit = "counts/ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }

                    failReason += errorMessage + "; ";
                }
            }

            // 生成最終結果
            foreach (var diameter in targetDiameters)
            {
                if (resultDict.ContainsKey(diameter))
                {
                    // 更新每筆數據的結果，包含整體通過狀態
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
        /// 粒子數據類別
        /// </summary>
        private class ParticleData
        {
            public double Diameter { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
        }

        private string ExtractSampleDesc(string sampleName)
        {
            // 根據字元判斷取樣名稱
            switch (sampleName)
            {
                case "I":
                    return "初";
                case "M":
                    return "中";
                case "F":
                    return "後";
                default:
                    // 如果不是預期的字元，則返回該字元
                    return sampleName;
            }


        }

    }
}