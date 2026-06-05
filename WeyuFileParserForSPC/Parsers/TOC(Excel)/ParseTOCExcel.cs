using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using WeyuCore_H5;
using Microsoft.Office.Interop.Excel;
using System.IO;

namespace WeyuSPCService
{
    /// <summary>
    /// 解析TOC Excel檔案，提取指定Lot的TOC和TOC-純水值
    /// </summary>
    internal class ParseTOCExcel : IDocParseType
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
                Workbook workbook = docObjs[0] as Workbook;
                // 使用第一個工作表
                _Worksheet worksheet = workbook.Sheets[2];

                // 獲取使用範圍
                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"開始處理Excel，總列數：{lastRow}",
                    Type = LogType.Info
                });

                // 先找出"TOC Average (ppb)"和"WEYUPROCESS"所在的列
                int tocColumnIndex = -1;
                int weyuProcessColumnIndex = -1; // WEYUPROCESS的預設值

                // 搜尋表頭
                for (int row = 1; row <= Math.Min(20, lastRow); row++) // 只搜尋前20行
                {
                    for (int col = 1; col <= lastColumn; col++)
                    {
                        string headerText = GetCellStringValue(worksheet, row, col);
                        if (!string.IsNullOrEmpty(headerText))
                        {
                            // 完全匹配 "TOC Average (ppb)"
                            if (headerText.Trim().Equals("TOC Average (ppb)", StringComparison.OrdinalIgnoreCase))
                            {
                                tocColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到完全匹配的\"TOC Average (ppb)\"標題，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }
                    
                            // 完全匹配 "WEYUPROCESS"
                            if (headerText.Trim().Equals("WEYUPROCESS", StringComparison.OrdinalIgnoreCase))
                            {
                                weyuProcessColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到完全匹配的\"WEYUPROCESS\"標題，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }
                            if (headerText.Trim().Equals("本次處理項目", StringComparison.OrdinalIgnoreCase))
                            {
                                weyuProcessColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到完全匹配的\"本次處理項目\"標題，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }
                        }
                    }

                    // 如果都找到了，可以提前結束搜尋
                    if (tocColumnIndex != -1 && weyuProcessColumnIndex != -1)
                        break;
                }

                // 如果沒有找到WEYUPROCESS欄位，記錄使用預設值
                if (weyuProcessColumnIndex == -1)
                {
                    weyuProcessColumnIndex=3;
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到\"WEYUPROCESS\"欄位，使用預設值第3列",
                        Type = LogType.Info
                    });
                }

                // 記錄需要更新的行號列表（處理完成後要更新WEYUPROCESS欄位）
                List<int> processedRows = new List<int>();

                // 搜尋WEYUPROCESS為"Y"的所有行
                for (int row = 1; row <= lastRow; row++)
                {
                    // 檢查WEYUPROCESS欄位是否為"Y"
                    string weyuProcessValue = GetCellStringValue(worksheet, row, weyuProcessColumnIndex);
        
                    if (!string.IsNullOrEmpty(weyuProcessValue) && weyuProcessValue.Trim().Equals("Y", StringComparison.OrdinalIgnoreCase))
                    {
                        // 獲取批號（通常在A列）
                        string cellValue = GetCellStringValue(worksheet, row, 1);

                        if (!string.IsNullOrEmpty(cellValue))
                        {
                            // 提取實際批號（最後一個空格分隔的部分，排除"純水"）
                            string actualLot = ExtractLotNumber(cellValue);
                
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"在第{row}行找到需要處理的資料：{cellValue}，提取批號：{actualLot}",
                                Type = LogType.Info
                            });

                            // 檢查是否為純水
                            bool isPureWater = cellValue.Contains("純水");

                            // 獲取同一行的TOC值
                            double? tocValue = null;

                            // 如果找到了TOC Average列，優先使用該列
                            if (tocColumnIndex != -1)
                            {
                                tocValue = GetCellDoubleValue(worksheet, row, tocColumnIndex);
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"從TOC Average列(第{tocColumnIndex}列)讀取值",
                                    Type = LogType.Info
                                });
                            }

                            // 如果沒找到TOC列或該列沒有值，嘗試讀取K列（第11列）
                            if (!tocValue.HasValue && lastColumn >= 11)
                            {
                                tocValue = GetCellDoubleValue(worksheet, row, 11); // K列
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = "從K列讀取值",
                                    Type = LogType.Info
                                });
                            }

                            // 如果上述方法都沒有找到值，則嘗試讀取該行最後一個非空單元格
                            if (!tocValue.HasValue)
                            {
                                for (int col = lastColumn; col > 2; col--) // 從最後一列向前搜尋，跳過WEYUPROCESS欄
                                {
                                    double? tempValue = GetCellDoubleValue(worksheet, row, col);
                                    if (tempValue.HasValue)
                                    {
                                        tocValue = tempValue;
                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"從第{col}列讀取值",
                                            Type = LogType.Info
                                        });
                                        break;
                                    }
                                }
                            }

                            if (tocValue.HasValue)
                            {
                                // 根據是否為純水決定參數名稱
                                string paramName = isPureWater ? "TOC-純水" : "TOC";

                                // 四捨五入到小數點後兩位
                                double roundedValue = Math.Round(tocValue.Value, 2 , MidpointRounding.AwayFromZero  );

                                // 新增到結果集合
                                var rowData = new ParseRowData
                                {
                                    ParameterName = paramName,
                                    Value = roundedValue,
                                    Unit = "ppb",
                                    Lot = actualLot,  // 設置提取出的實際批號
                                    Result = string.Empty  // 沒有異常情況
                                };

                                result.Add(rowData);

                                // 記錄需要更新的行號
                                processedRows.Add(row);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"提取批號 {actualLot} 的 {paramName} 值：{roundedValue} ppb",
                                    Type = LogType.Info
                                });
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"在第{row}行找不到有效的TOC值，原始資料：{cellValue}，批號：{actualLot}",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                }

                // 處理完成後，將所有已處理行的WEYUPROCESS欄位更新為處理時間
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
                                Message = $"第{rowIndex}行的處理旗標已更新為：{processTime}",
                                Type = LogType.Info
                            });
                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"更新第{rowIndex}行的資料解析失敗：{ex.Message}",
                                Type = LogType.Error
                            });
                        }
                    }

                    // 儲存Excel檔案
                    try
                    {
                        workbook.Save();
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"Excel檔案已儲存，共處理了 {processedRows.Count} 筆資料",
                            Type = LogType.Info
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"儲存Excel檔案失敗：{ex.Message}",
                            Type = LogType.Error
                        });
                    }
                }

                if (result.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "找不到任何WEYUPROCESS為'Y'的資料需要處理",
                        Type = LogType.Warn
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析Excel失敗：{ex.Message}\nStackTrace：{ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }
        /// <summary>
        /// 安全讀取Excel字串值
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
        /// 提取批號：從字串中提取最後一個有效的批號部分
        /// 例如："10T-8 SB10 5E281BF" => "5E281BF"
        /// 例如："4T-1 K1 5E291BC 純水" => "5E291BC"
        /// </summary>
        private string ExtractLotNumber(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return string.Empty;

            // 以空格分割字串
            string[] parts = input.Trim().Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        
            // 從後往前找，跳過"純水"，找到第一個看起來像批號的部分
            for (int i = parts.Length - 1; i >= 0; i--)
            {
                string part = parts[i].Trim();
            
                // 跳過"純水"這個關鍵詞
                if (part.Equals("純水", StringComparison.OrdinalIgnoreCase))
                    continue;
                
                // 檢查是否像批號（通常包含字母和數字的組合，長度大於2）
                if (part.Length > 2 && ContainsLetterAndDigit(part))
                {
                    return part;
                }
            }
        
            // 如果沒找到符合條件的批號，返回最後一個非"純水"的部分
            for (int i = parts.Length - 1; i >= 0; i--)
            {
                if (!parts[i].Equals("純水", StringComparison.OrdinalIgnoreCase))
                {
                    return parts[i].Trim();
                }
            }
        
            return input.Trim(); // 備用方案，返回原始字串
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
        /// 安全讀取Excel數值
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