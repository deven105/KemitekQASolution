using System;
using System.Collections.Generic;
using System.Linq;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    public class ParseHPLCAGCText : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            Lot="NA";
            var result = new List<ParseRowData>();

            try
            {

                // docObjs[0] 應該是檔案路徑的字串
                string filePath = docObjs[0] as string;
                if (string.IsNullOrEmpty(filePath))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "無法取得檔案路徑",
                        Type = LogType.Error
                    });
                    return result;
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"開始解析文字檔案: {Path.GetFileName(filePath)}",
                    Type = LogType.Info
                });

                // 讀取文字檔案內容
                string[] lines = File.ReadAllLines(filePath);
                if (lines.Length < 2)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "檔案內容不足，至少需要標題行和數據行",
                        Type = LogType.Warn
                    });
                    return result;
                }

                // 解析標題行，確定各欄位的位置
                Dictionary<string, int> columnMapping = GetColumnMapping(lines[0], log);
                if (columnMapping.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "找不到必要的欄位標題",
                        Type = LogType.Warn
                    });
                    return result;
                }

                // 檢查必要欄位是否存在
                if (!columnMapping.ContainsKey("SampleName") || 
                    !columnMapping.ContainsKey("Injection") || 
                    (!columnMapping.ContainsKey("Concentration") && !columnMapping.ContainsKey("Amount")) || 
                    !columnMapping.ContainsKey("Name"))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "缺少必要的欄位：SampleName, Injection, (Concentration 或 Amount), Name",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 確定使用的濃度欄位名稱
                string concentrationColumnName = columnMapping.ContainsKey("Concentration") ? "Concentration" : "Amount";
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"使用濃度欄位: {concentrationColumnName}",
                    Type = LogType.Info
                });

                // 讀取數據並按照 SampleName(LOT), Name(參數名稱), Injection 分組
                var dataGroups = new Dictionary<string, Dictionary<string, List<DataRow>>>();
                var validLots = new HashSet<string>(); // 記錄符合格式的批號
                
                for (int i = 1; i < lines.Length; i++) // 從第二行開始讀取數據
                {
                    try
                    {
                        string[] columns = lines[i].Split('\t');
                        if (columns.Length < columnMapping.Values.Max() + 1)
                        {
                            continue; // 跳過欄位不完整的行
                        }

                        string lotValue = GetColumnValue(columns, columnMapping, "SampleName");
                        string parameterName = GetColumnValue(columns, columnMapping, "Name");
                        string injectionStr = GetColumnValue(columns, columnMapping, "Injection");
                        string concentrationStr = GetColumnValue(columns, columnMapping, concentrationColumnName);

                        // 跳過空值或無效數據
                        if (string.IsNullOrEmpty(lotValue) || string.IsNullOrEmpty(parameterName) || 
                            string.IsNullOrEmpty(injectionStr) || string.IsNullOrEmpty(concentrationStr))
                        {
                            continue;
                        }

                        // 驗證 lot 格式：必須為八位數，且前七位數為數字
                        if (!IsValidLotFormat(lotValue))
                        {
                            //log.SubMessages.Add(new LogDetail
                            //{
                            //    Message = $"第 {i + 1} 行的 Lot '{lotValue}' 格式不正確，必須為八位數且前七位為數字，跳過此行",
                            //    Type = LogType.Warn
                            //});
                            continue;
                        }

                        // 記錄符合格式的批號
                        validLots.Add(lotValue);

                        if (!int.TryParse(injectionStr, out int injection))
                        {
                            continue;
                        }

                        if (!double.TryParse(concentrationStr, out double concentration))
                        {
                            continue;
                        }

                        // 建立分組結構：Lot -> Parameter -> List<DataRow>
                        if (!dataGroups.ContainsKey(lotValue))
                        {
                            dataGroups[lotValue] = new Dictionary<string, List<DataRow>>();
                        }
                        
                        if (!dataGroups[lotValue].ContainsKey(parameterName))
                        {
                            dataGroups[lotValue][parameterName] = new List<DataRow>();
                        }

                        dataGroups[lotValue][parameterName].Add(new DataRow
                        {
                            Injection = injection,
                            Concentration = concentration
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"讀取第 {i + 1} 行數據時發生錯誤: {ex.Message}",
                            Type = LogType.Warn
                        });
                    }
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"找到 {validLots.Count} 個符合格式的批號: {string.Join(", ", validLots)}",
                    Type = LogType.Info
                });

                // 驗證批號的Injection數據完整性
                ValidateLotInjectionData(dataGroups, log);

                // 處理分組數據，計算 Injection 1 和 2 的平均值
                foreach (var lotGroup in dataGroups)
                {
                    string lotValue = lotGroup.Key;
                    var parameterGroups = lotGroup.Value;

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"開始處理批號 {lotValue} 的數據",
                        Type = LogType.Info
                    });

                    foreach (var paramGroup in parameterGroups)
                    {
                        string parameterName = paramGroup.Key;
                        var injectionData = paramGroup.Value;

                        // 找出 Injection 1 和 2 的數據
                        var injection1Data = injectionData.Where(d => d.Injection == 1).ToList();
                        var injection2Data = injectionData.Where(d => d.Injection == 2).ToList();

                        // 檢查是否每個批號都有兩筆Injection (1和2)
                        if (injection1Data.Count == 0 && injection2Data.Count == 0)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數 {parameterName}: 沒有找到 Injection 1 或 2 的數據",
                                Type = LogType.Warn
                            });
                            continue;
                        }

                        if (injection1Data.Count == 0)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數 {parameterName}: 缺少 Injection 1 的數據",
                                Type = LogType.Warn
                            });
                        }

                        if (injection2Data.Count == 0)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數 {parameterName}: 缺少 Injection 2 的數據",
                                Type = LogType.Warn
                            });
                        }

                        if (injection1Data.Count > 0 && injection2Data.Count > 0)
                        {
                            // 計算 Injection 1 和 2 的平均濃度，然後取兩者的平均值
                            double avg1 = injection1Data.Average(d => d.Concentration);
                            double avg2 = injection2Data.Average(d => d.Concentration);
                            double finalValue = (avg1 + avg2) / 2.0;

                            var rowData = new ParseRowData
                            {
                                Lot = lotValue,
                                ParameterName = parameterName,
                                Value = Math.Round(finalValue, 2, MidpointRounding.AwayFromZero), // 四捨五入到小數點後2位
                                Unit = DetermineUnit(parameterName),
                                SampleName = this.SampleName
                            };

                            result.Add(rowData);

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數: {parameterName}, Injection1平均: {avg1:F4}, Injection2平均: {avg2:F4}, 最終值: {finalValue:F4} ({concentrationColumnName})",
                                Type = LogType.Info
                            });
                        }
                        else if (injection1Data.Count > 0)
                        {
                            // 只有 Injection 1 的數據
                            double avg1 = injection1Data.Average(d => d.Concentration);

                            var rowData = new ParseRowData
                            {
                                Lot = lotValue,
                                ParameterName = parameterName,
                                Value = Math.Round(avg1, 2, MidpointRounding.AwayFromZero),
                                Unit = DetermineUnit(parameterName),
                                SampleName = this.SampleName
                            };

                            result.Add(rowData);

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數: {parameterName}, 只有Injection1數據，值: {avg1:F4} ({concentrationColumnName})",
                                Type = LogType.Info
                            });
                        }
                        else if (injection2Data.Count > 0)
                        {
                            // 只有 Injection 2 的數據
                            double avg2 = injection2Data.Average(d => d.Concentration);

                            var rowData = new ParseRowData
                            {
                                Lot = lotValue,
                                ParameterName = parameterName,
                                Value = Math.Round(avg2, 2, MidpointRounding.AwayFromZero),
                                Unit = DetermineUnit(parameterName),
                                SampleName = this.SampleName
                            };

                            result.Add(rowData);

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotValue}, 參數: {parameterName}, 只有Injection2數據，值: {avg2:F4} ({concentrationColumnName})",
                                Type = LogType.Info
                            });
                        }
                    }

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"批號 {lotValue} 處理完成，產生 {result.Count(r => r.Lot == lotValue)} 筆數據",
                        Type = LogType.Info
                    });
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"文字檔案解析完成，共處理 {validLots.Count} 個批號，產生 {result.Count} 筆數據",
                    Type = LogType.Info
                });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析文字檔案失敗: {ex.Message}\nStackTrace: {ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private Dictionary<string, int> GetColumnMapping(string headerLine, LogEntry log)
        {
            var columnMapping = new Dictionary<string, int>();
            
            try
            {
                string[] headers = headerLine.Split('\t');
                
                // 檢查是否包含 Concentration 或 Amount 欄位
                bool hasConcentration = false;
                bool hasAmount = false;
                
                for (int i = 0; i < headers.Length; i++)
                {
                    string columnName = headers[i].Trim().Replace("\"", ""); // 移除引號
                    if (!string.IsNullOrEmpty(columnName))
                    {
                        // 記錄欄位名稱與欄位位置的對應關係
                        if (!columnMapping.ContainsKey(columnName))
                        {
                            columnMapping.Add(columnName, i);
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"找到欄位: '{columnName}' 在第 {i + 1} 欄",
                                Type = LogType.Info
                            });
                            
                            // 檢查濃度相關欄位
                            if (columnName.Equals("Concentration", StringComparison.OrdinalIgnoreCase))
                            {
                                hasConcentration = true;
                            }
                            else if (columnName.Equals("Amount", StringComparison.OrdinalIgnoreCase))
                            {
                                hasAmount = true;
                            }
                        }
                    }
                }
                
                // 記錄檔案格式類型
                if (hasConcentration && hasAmount)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "檔案同時包含 Concentration 和 Amount 欄位，將優先使用 Concentration",
                        Type = LogType.Info
                    });
                }
                else if (hasConcentration)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "檔案格式: 使用 Concentration 欄位",
                        Type = LogType.Info
                    });
                }
                else if (hasAmount)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "檔案格式: 使用 Amount 欄位",
                        Type = LogType.Info
                    });
                }
                else
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "警告: 檔案既不包含 Concentration 也不包含 Amount 欄位",
                        Type = LogType.Warn
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"讀取標題行失敗: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return columnMapping;
        }

        private string GetColumnValue(string[] columns, Dictionary<string, int> columnMapping, string columnName)
        {
            if (columnMapping.ContainsKey(columnName))
            {
                int index = columnMapping[columnName];
                if (index < columns.Length)
                {
                    return columns[index].Trim().Replace("\"", ""); // 移除引號和前後空白
                }
            }
            return string.Empty;
        }

        /// <summary>
        /// 驗證 lot 格式：必須為八位數，且前七位為數字
        /// </summary>
        /// <param name="lotValue">要驗證的 lot 值</param>
        /// <returns>是否符合格式要求</returns>
        private bool IsValidLotFormat(string lotValue)
        {
            if (string.IsNullOrEmpty(lotValue))
                return false;

            // 檢查長度是否為8位
            if (lotValue.Length != 8)
                return false;

            // 檢查前7位是否都是數字
            for (int i = 0; i < 7; i++)
            {
                if (!char.IsDigit(lotValue[i]))
                    return false;
            }

            return true;
        }

        /// <summary>
        /// 驗證批號的Injection數據完整性
        /// </summary>
        /// <param name="dataGroups">分組數據</param>
        /// <param name="log">日誌記錄</param>
        private void ValidateLotInjectionData(Dictionary<string, Dictionary<string, List<DataRow>>> dataGroups, LogEntry log)
        {
            foreach (var lotGroup in dataGroups)
            {
                string lotValue = lotGroup.Key;
                var parameterGroups = lotGroup.Value;
                
                int missingInjection1Count = 0;
                int missingInjection2Count = 0;
                int completeParameterCount = 0;
                
                foreach (var paramGroup in parameterGroups)
                {
                    string parameterName = paramGroup.Key;
                    var injectionData = paramGroup.Value;
                    
                    bool hasInjection1 = injectionData.Any(d => d.Injection == 1);
                    bool hasInjection2 = injectionData.Any(d => d.Injection == 2);
                    
                    if (!hasInjection1)
                        missingInjection1Count++;
                    if (!hasInjection2)
                        missingInjection2Count++;
                    if (hasInjection1 && hasInjection2)
                        completeParameterCount++;
                }
                
                var totalParameters = parameterGroups.Count;
                
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {lotValue} Injection數據完整性檢查: " +
                             $"總參數 {totalParameters} 個, " +
                             $"完整(兩筆Injection) {completeParameterCount} 個, " +
                             $"缺少Injection1 {missingInjection1Count} 個, " +
                             $"缺少Injection2 {missingInjection2Count} 個",
                    Type = (missingInjection1Count == 0 && missingInjection2Count == 0) ? LogType.Info : LogType.Warn
                });
                
                if (completeParameterCount == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"警告: 批號 {lotValue} 沒有任何參數同時具有Injection 1和2的數據",
                        Type = LogType.Error
                    });
                }
            }
        }

        private string DetermineUnit(string parameterName)
        {
            // 根據參數名稱確定單位
            // 這裡需要根據實際情況自定義
            return null; // 預設單位，根據實際需求修改
        }

        private class DataRow
        {
            public int Injection { get; set; }
            public double Concentration { get; set; }
        }
    }
}