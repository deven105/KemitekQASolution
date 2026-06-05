using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    public class ParseHPLCExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = null;

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                Workbook workbook = docObjs[0] as Workbook;

                // 處理所有的工作表
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // 嘗試解析當前工作表的數據
                    List<ParseRowData> sheetResults = ParseWorksheet(sheet, log);
                    if (sheetResults.Count > 0)
                    {
                        result.AddRange(sheetResults);

                        // 在這裡添加 break 語句
                        // 如果指定了 Lot 且在當前工作表找到了結果，則不再處理後續工作表
                        if (!string.IsNullOrEmpty(this.Lot) && sheetResults.Any(r => r.Lot == this.Lot))
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"已在工作表 '{sheet.Name}' 中找到指定的 Lot '{this.Lot}'，停止搜尋其他工作表。",
                                Type = LogType.Info
                            });
                            break; // 找到了指定的 Lot，不再處理後續工作表
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析 Excel 失敗: {ex.Message}\nStackTrace: {ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private List<ParseRowData> ParseWorksheet(Worksheet sheet, LogEntry log)
        {
            var result = new List<ParseRowData>();
            try
            {
                //找Lot
                Dictionary<string, int> lotRows = GetAllLots(sheet);
                if (lotRows.Count == 0)
                {
                    //log.SubMessages.Add(new LogDetail
                    //{
                    //    Message = $"工作表 '{sheet.Name}' 找不到任何 Lot",
                    //    Type = LogType.Warn
                    //});
                    return result;
                }
                // 1. 找尋 "Component Data" 標題行
                Range componentDataCell = FindComponentDataCell(sheet);
                if (componentDataCell == null)
                {
                    // 此工作表沒有 Component Data，跳過
                    return result;
                }

                int componentDataRow = componentDataCell.Row;
                int headerRow = componentDataRow + 1; // 參數標題行應該在 Component Data 下一行

                // 2. 提取參數名稱及其列位置
                Dictionary<string, int> parameterColumns = GetParameterColumns(sheet, headerRow);
                if (parameterColumns.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"工作表 '{sheet.Name}' 找不到參數名稱",
                        Type = LogType.Warn
                    });
                    return result;
                }

                // 3. 尋找每個參數下的 "Ave." 位置
                Dictionary<string, int> aveColumns = FindAveColumns(sheet, headerRow + 1, parameterColumns);
                if (aveColumns.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"工作表 '{sheet.Name}' 找不到 Ave. 欄位",
                        Type = LogType.Warn
                    });
                    return result;
                }



                // 如果指定了特定的 Lot，只處理該 Lot
                if (!string.IsNullOrEmpty(this.Lot) && lotRows.ContainsKey(this.Lot))
                {
                    // 只處理指定的 Lot
                    ProcessLot(sheet, this.Lot, lotRows[this.Lot], parameterColumns, aveColumns, result, log);
                }
                else
                {
                    // 處理所有找到的 Lot
                    foreach (var lotEntry in lotRows)
                    {
                        ProcessLot(sheet, lotEntry.Key, lotEntry.Value, parameterColumns, aveColumns, result, log);
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析工作表 '{sheet.Name}' 失敗: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private Range FindComponentDataCell(Worksheet sheet)
        {
            try
            {
                Range usedRange = sheet.UsedRange;
                Range componentDataCell = usedRange.Find(
                    What: "Component Data",
                    LookIn: XlFindLookIn.xlValues,
                    LookAt: XlLookAt.xlWhole,
                    SearchOrder: XlSearchOrder.xlByRows,
                    SearchDirection: XlSearchDirection.xlNext,
                    MatchCase: false,
                    MatchByte: false);

                return componentDataCell;
            }
            catch
            {
                return null;
            }
        }

        private Dictionary<string, int> GetParameterColumns(Worksheet sheet, int headerRow)
        {
            Dictionary<string, int> parameterColumns = new Dictionary<string, int>();
            Range headerRange = sheet.Rows[headerRow];

            // 先找出標題行範圍內的所有內容不為空的單元格
            for (int col = 1; col <= sheet.UsedRange.Columns.Count; col++)
            {
                try
                {
                    Range cell = sheet.Cells[headerRow, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string paramName = cell.Value2.ToString().Trim();
                        if (!string.IsNullOrEmpty(paramName) &&
                            paramName != "Grade" && paramName != "WG31" &&
                            paramName != "Lot" && !paramName.StartsWith("n="))
                        {
                            // 只記錄有效的參數名稱，排除非參數名稱的欄位
                            if (!parameterColumns.ContainsKey(paramName))
                            {
                                parameterColumns.Add(paramName, col);
                            }
                        }
                    }
                }
                catch
                {
                    // 忽略讀取異常
                    continue;
                }
            }

            return parameterColumns;
        }

        private Dictionary<string, int> FindAveColumns(Worksheet sheet, int startRow, Dictionary<string, int> parameterColumns)
        {
            Dictionary<string, int> aveColumns = new Dictionary<string, int>();

            foreach (var parameter in parameterColumns)
            {
                string paramName = parameter.Key;
                int paramCol = parameter.Value;

                // 尋找該參數列下的 "Ave." 欄位
                bool foundAve = false;
                for (int i = 0; i < 5; i++) // 只檢查接下來的幾行，避免無限循環
                {
                    try
                    {
                        Range cell = sheet.Cells[startRow + i, paramCol];
                        if (cell != null && cell.Value2 != null)
                        {
                            string cellValue = cell.Value2.ToString().Trim();
                            if (cellValue.Equals("Ave.", StringComparison.OrdinalIgnoreCase))
                            {
                                aveColumns.Add(paramName, paramCol);
                                foundAve = true;
                                break;
                            }
                        }
                    }
                    catch
                    {
                        // 忽略讀取異常
                        continue;
                    }
                }

                if (!foundAve)
                {
                    // 如果沒有找到 "Ave."，搜尋周圍列
                    for (int offset = -2; offset <= 2; offset++)
                    {
                        if (offset == 0) continue; // 跳過已檢查的中心列

                        try
                        {
                            Range cell = sheet.Cells[startRow, paramCol + offset];
                            if (cell != null && cell.Value2 != null)
                            {
                                string cellValue = cell.Value2.ToString().Trim();
                                if (cellValue.Equals("Ave.", StringComparison.OrdinalIgnoreCase))
                                {
                                    aveColumns.Add(paramName, paramCol + offset);
                                    foundAve = true;
                                    break;
                                }
                            }
                        }
                        catch
                        {
                            // 忽略讀取異常
                            continue;
                        }
                    }
                }
            }

            return aveColumns;
        }

        private Dictionary<string, int> GetAllLots(Worksheet sheet)
        {
            Dictionary<string, int> lotRows = new Dictionary<string, int>();

            // 直接搜尋指定的 Lot 值
            Range lotCell = sheet.UsedRange.Find(
                What: this.Lot,
                LookIn: XlFindLookIn.xlValues,
                LookAt: XlLookAt.xlWhole,
                SearchOrder: XlSearchOrder.xlByRows,
                SearchDirection: XlSearchDirection.xlNext,
                MatchCase: false,
                MatchByte: false);

            if (lotCell != null)
            {
                // 找到了指定的 Lot，加入到字典中並立即返回
                lotRows.Add(this.Lot, lotCell.Row);
                return lotRows;
            }

            // 如果找不到指定的 Lot，返回空字典
            return lotRows;
        }
        private void ProcessLot(Worksheet sheet, string lotName, int lotRow,
                                Dictionary<string, int> parameterColumns,
                                Dictionary<string, int> aveColumns,
                                List<ParseRowData> result, LogEntry log)
        {
            foreach (var parameter in parameterColumns)
            {
                string paramName = parameter.Key;

                // 檢查是否有對應的 Ave. 列
                if (aveColumns.ContainsKey(paramName))
                {
                    int aveCol = aveColumns[paramName];

                    try
                    {
                        Range valueCell = sheet.Cells[lotRow, aveCol];
                        if (valueCell != null && valueCell.Value2 != null)
                        {
                            double value;
                            if (double.TryParse(valueCell.Value2.ToString(), out value))
                            {
                                // 建立解析結果對象
                                var rowData = new ParseRowData
                                {
                                    Lot = lotName,
                                    ParameterName = paramName,
                                    Value = value,
                                    Unit = DetermineUnit(paramName),
                                    SampleName = this.SampleName
                                };

                                result.Add(rowData);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"Lot: {lotName}, 參數: {paramName}, 值: {value}",
                                    Type = LogType.Info
                                });
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"處理 Lot {lotName} 的參數 {paramName} 時出錯: {ex.Message}",
                            Type = LogType.Error
                        });
                    }
                }
            }
        }

        private string DetermineUnit(string parameterName)
        {
            // 根據參數名稱確定單位
            // 這裡需要根據實際情況自定義
            return null; // 預設單位，根據實際需求修改
        }
    }
}