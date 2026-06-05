using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    /// <summary>
    /// 解析 COMP.B (AGC) Excel 檔案
    /// </summary>
    internal class ParseCompBAGCExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            Lot = "NA";
            var result = new List<ParseRowData>();

            try
            {
                Workbook workbook = docObjs[0] as Workbook;
                // 使用第一個工作表
                _Worksheet worksheet = workbook.Sheets[1];

                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"開始處理 COMP.B Excel，總列數：{lastRow}",
                    Type = LogType.Info
                });

                // 尋找欄位索引：lot(第1列)、Conc(第2列)、WEYUPROCESS(第3列)
                int lotColumnIndex = -1;
                int concColumnIndex = -1;
                int weyuProcessColumnIndex = -1;

                // 搜尋表頭（前20行）
                for (int row = 1; row <= Math.Min(20, lastRow); row++)
                {
                    for (int col = 1; col <= lastColumn; col++)
                    {
                        string headerText = GetCellStringValue(worksheet, row, col);
                        if (!string.IsNullOrEmpty(headerText))
                        {
                            string trimmedHeader = headerText.Trim().ToLower();
                            
                            // 尋找 lot 欄位（使用包含比對）
                            if (lotColumnIndex == -1 && trimmedHeader.Contains("lot"))
                            {
                                lotColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 lot 標題（{headerText}），位於第 {col} 列",
                                    Type = LogType.Info
                                });
                            }
                            
                            // 尋找 Conc 欄位（使用包含比對）
                            if (concColumnIndex == -1 && trimmedHeader.Contains("conc"))
                            {
                                concColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 Conc 標題（{headerText}），位於第 {col} 列",
                                    Type = LogType.Info
                                });
                            }
                            
                            // 尋找 WEYUPROCESS 欄位（使用包含比對）
                            if (weyuProcessColumnIndex == -1 && trimmedHeader.Contains("weyuprocess"))
                            {
                                weyuProcessColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 WEYUPROCESS 標題（{headerText}），位於第 {col} 列",
                                    Type = LogType.Info
                                });
                            }
                        }
                    }

                    // 如果三個欄位都找到了，提前結束搜尋
                    if (lotColumnIndex != -1 && concColumnIndex != -1 && weyuProcessColumnIndex != -1)
                        break;
                }

                // 如果沒有找到欄位，使用預設值（按照順序：lot=1, Conc=2, WEYUPROCESS=3）
                if (lotColumnIndex == -1)
                {
                    lotColumnIndex = 1;
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到 lot 欄位，使用預設值第 1 列",
                        Type = LogType.Info
                    });
                }
                
                if (concColumnIndex == -1)
                {
                    concColumnIndex = 2;
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到 Conc 欄位，使用預設值第 2 列",
                        Type = LogType.Info
                    });
                }
                
                if (weyuProcessColumnIndex == -1)
                {
                    weyuProcessColumnIndex = 3;
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到 WEYUPROCESS 欄位，使用預設值第 3 列",
                        Type = LogType.Info
                    });
                }

                // 記錄需要更新的行號列表
                List<int> processedRows = new List<int>();

                // 搜尋 WEYUPROCESS 為 "Y" 的所有行
                for (int row = 1; row <= lastRow; row++)
                {
                    // 檢查 WEYUPROCESS 欄位是否為 "Y"
                    string weyuProcessValue = GetCellStringValue(worksheet, row, weyuProcessColumnIndex);

                    if (!string.IsNullOrEmpty(weyuProcessValue) && weyuProcessValue.Trim().Equals("Y", StringComparison.OrdinalIgnoreCase))
                    {
                        // 獲取批號（從 lot 欄位）
                        string lotValue = GetCellStringValue(worksheet, row, lotColumnIndex);

                        if (!string.IsNullOrEmpty(lotValue))
                        {
                            // 提取實際批號
                            string actualLot = ExtractLotNumber(lotValue);

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"在第 {row} 行找到需要處理的資料，批號：{actualLot}",
                                Type = LogType.Info
                            });

                            // 獲取 Conc 欄位的 COMP.B 值
                            double? compBValue = GetCellDoubleValue(worksheet, row, concColumnIndex);

                            if (compBValue.HasValue)
                            {
                                // 四捨五入到小數點後三位
                                double roundedValue = Math.Round(compBValue.Value, 3, MidpointRounding.AwayFromZero);

                                // 決定取樣名稱
                                string sampleName = DetermineSampleName(actualLot);
                                string paramName = "Component_B_濃度";

                                // 新增到結果集合
                                var rowData = new ParseRowData
                                {
                                    ParameterName = paramName,
                                    Value = roundedValue,
                                    Unit = "",
                                    Lot = actualLot,
                                    SampleName = sampleName,
                                    Result = string.Empty
                                };

                                result.Add(rowData);

                                // 記錄需要更新的行號
                                processedRows.Add(row);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"提取批號 {actualLot} 的 {paramName} 值：{roundedValue}",
                                    Type = LogType.Info
                                });
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"在第 {row} 行找不到有效的 COMP.B 值（Conc 欄位為空），批號：{actualLot}",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                }

                // 處理完成後，將所有已處理行的 WEYUPROCESS 欄位更新為處理時間
                if (processedRows.Count > 0)
                {
                    string processTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                    foreach (int rowIndex in processedRows)
                    {
                        try
                        {
                            Range cell = worksheet.Cells[rowIndex, weyuProcessColumnIndex];
                            cell.Value2 = processTime;

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"第 {rowIndex} 行的處理旗標已更新為：{processTime}",
                                Type = LogType.Info
                            });
                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"更新第 {rowIndex} 行的資料解析失敗：{ex.Message}",
                                Type = LogType.Error
                            });
                        }
                    }

                    // 儲存 Excel 檔案
                    try
                    {
                        workbook.Save();
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"Excel 檔案已儲存，共處理了 {processedRows.Count} 筆資料",
                            Type = LogType.Info
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"儲存 Excel 檔案失敗：{ex.Message}",
                            Type = LogType.Error
                        });
                    }
                }

                if (result.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "找不到任何 WEYUPROCESS 為 'Y' 的資料需要處理",
                        Type = LogType.Warn
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析 COMP.B Excel 失敗：{ex.Message}\nStackTrace：{ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        /// <summary>
        /// 安全讀取 Excel 字串值
        /// </summary>
        private string GetCellStringValue(_Worksheet sheet, int row, int col)
        {
            try
            {
                Range cell = sheet.Cells[row, col];
                if (cell != null && cell.Value2 != null)
                {
                    return cell.Value2.ToString().Trim();
                }
            }
            catch (Exception) { }

            return null;
        }

        /// <summary>
        /// 提取批號：從字串中提取批號部分
        /// 例如："10T-8 SB10 5E281BF" => "5E281BF"
        /// </summary>
        private string ExtractLotNumber(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return string.Empty;

            // 以空格分割字串
            string[] parts = input.Trim().Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);

            // 從後往前找，找到第一個看起來像批號的部分
            for (int i = parts.Length - 1; i >= 0; i--)
            {
                string part = parts[i].Trim();

                // 檢查是否像批號（通常包含字母和數字的組合，長度大於 2）
                if (part.Length > 2 && ContainsLetterAndDigit(part))
                {
                    return part;
                }
            }

            // 如果沒找到符合條件的批號，返回第一個部分
            return parts.Length > 0 ? parts[0].Trim() : input.Trim();
        }

        /// <summary>
        /// 檢查字串是否同時包含字母和數字
        /// </summary>
        private bool ContainsLetterAndDigit(string str)
        {
            bool hasLetter = false;
            bool hasDigit = false;

            foreach (char c in str)
            {
                if (char.IsLetter(c))
                    hasLetter = true;
                else if (char.IsDigit(c))
                    hasDigit = true;

                if (hasLetter && hasDigit)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// 根據批號決定取樣名稱
        /// </summary>
        private string DetermineSampleName(string lotNumber)
        {
            if (string.IsNullOrEmpty(lotNumber))
                return string.Empty;

            // AGC 支援的取樣名稱
            var supportedStages = new[] { "1", "2", "5", "6", "10", "49" };

            // 從分隔符號分割的最後部分取得階段
            string[] parts = lotNumber.Split(new char[] { '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 1)
            {
                string lastPart = parts[parts.Length - 1];
                if (supportedStages.Contains(lastPart))
                    return lastPart;
            }

            // 從結尾匹配階段
            var matchedStage = supportedStages.FirstOrDefault(stage => lotNumber.EndsWith(stage));
            return matchedStage ?? string.Empty;
        }

        /// <summary>
        /// 安全讀取 Excel 數值
        /// </summary>
        private double? GetCellDoubleValue(_Worksheet sheet, int row, int col)
        {
            try
            {
                Range cell = sheet.Cells[row, col];
                if (cell != null && cell.Value2 != null)
                {
                    double value;
                    if (double.TryParse(cell.Value2.ToString(), out value))
                    {
                        return value;
                    }
                }
            }
            catch (Exception) { }

            return null;
        }
    }
}
