using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    public class ParseMetalExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        // 工作表名稱常數
        private const string SHEET_NAME = "Metal SPC";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                Workbook workbook = docObjs[0] as Workbook;

                // 尋找指定的工作表
                Worksheet targetSheet = null;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.Name.Equals(SHEET_NAME, StringComparison.OrdinalIgnoreCase))
                    {
                        targetSheet = sheet;
                        break;
                    }
                }

                // 如果找不到指定的工作表，記錄錯誤並返回
                if (targetSheet == null)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"找不到名為 '{SHEET_NAME}' 的工作表",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 解析工作表數據
                result = ParseMetalSheet(targetSheet, log);
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析 Metal Excel 失敗: {ex.Message}\nStackTrace: {ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private List<ParseRowData> ParseMetalSheet(Worksheet sheet, LogEntry log)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 先找到元素名稱行（通常在第5行左右）
                int elementRow = FindElementRow(sheet);
                if (elementRow == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "找不到元素名稱行",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 獲取所有元素名稱及其列索引
                Dictionary<string, int> elementColumns = GetElementColumns(sheet, elementRow);
                if (elementColumns.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "找不到任何元素名稱",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 找到指定的 Lot
                if (!string.IsNullOrEmpty(this.Lot))
                {
                    // 查找特定的 Lot
                    int lotRow = FindLotRow(sheet, this.Lot);
                    if (lotRow != -1)
                    {
                        // 處理找到的 Lot
                        ProcessLotData(sheet, lotRow, elementColumns, result, log);
                    }
                    else
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"找不到指定的 Lot: {this.Lot}",
                            Type = LogType.Warn
                        });
                    }
                }
                else
                {
                    //// 沒有指定 Lot，處理所有 Lot
                    //Dictionary<string, int> allLots = FindAllLots(sheet);
                    //foreach (var lot in allLots)
                    //{
                    //    ProcessLotData(sheet, lot.Value, elementColumns, result, log);
                    //}
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析 Metal SPC 工作表失敗: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private int FindElementRow(Worksheet sheet)
        {
            // 尋找包含元素名稱的行，例如尋找 "Li-初" 或其他常見元素的行
            try
            {
                Range foundCell = sheet.UsedRange.Find(
                    What: "Lot",
                    LookIn: XlFindLookIn.xlValues,
                    LookAt: XlLookAt.xlWhole,
                    SearchOrder: XlSearchOrder.xlByRows,
                    SearchDirection: XlSearchDirection.xlNext,
                    MatchCase: false,
                    MatchByte: false);

                if (foundCell != null)
                {
                    return foundCell.Row;
                }
                foundCell = sheet.UsedRange.Find(
                    What: "批號",
                    LookIn: XlFindLookIn.xlValues,
                    LookAt: XlLookAt.xlWhole,
                    SearchOrder: XlSearchOrder.xlByRows,
                    SearchDirection: XlSearchDirection.xlNext,
                    MatchCase: false,
                    MatchByte: false);

                if (foundCell != null)
                {
                    return foundCell.Row;
                }
            }
            catch
            {
                // 忽略搜尋錯誤
            }

            return -1; // 找不到元素行
        }

        private Dictionary<string, int> GetElementColumns(Worksheet sheet, int elementRow)
        {
            Dictionary<string, int> elementColumns = new Dictionary<string, int>();

            try
            {
                // 讀取元素行的所有單元格
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[elementRow, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string elementName = cell.Value2.ToString().Trim();
                        if (!string.IsNullOrEmpty(elementName))
                        {
                            // 儲存元素名稱及其列索引
                            elementColumns[elementName] = col;
                        }
                    }
                }
            }
            catch
            {
                // 忽略讀取錯誤
            }

            return elementColumns;
        }

        private int FindLotRow(Worksheet sheet, string lotNumber)
        {
            try
            {
                Range foundCell = sheet.UsedRange.Find(
                    What: lotNumber,
                    LookIn: XlFindLookIn.xlValues,
                    LookAt: XlLookAt.xlPart,
                    SearchOrder: XlSearchOrder.xlByRows,
                    SearchDirection: XlSearchDirection.xlNext,
                    MatchCase: false,
                    MatchByte: false);

                if (foundCell != null)
                {
                    return foundCell.Row;
                }
            }
            catch
            {
                // 忽略搜尋錯誤
            }

            return -1; // 找不到指定的 Lot
        }

        private Dictionary<string, int> FindAllLots(Worksheet sheet)
        {
            Dictionary<string, int> lotRows = new Dictionary<string, int>();

            // 嘗試找到 "Lot" 標題單元格
            Range lotHeaderCell = sheet.UsedRange.Find(
                What: this.Lot,
                LookIn: XlFindLookIn.xlValues,
                LookAt: XlLookAt.xlWhole,
                SearchOrder: XlSearchOrder.xlByRows,
                SearchDirection: XlSearchDirection.xlNext,
                MatchCase: false,
                MatchByte: false);

            if (lotHeaderCell != null)
            {
                int lotColIndex = lotHeaderCell.Column;
                int startRow = lotHeaderCell.Row + 1; // 從標題行的下一行開始

                // 搜尋所有包含 Lot 編號的行
                for (int row = startRow; row <= sheet.UsedRange.Rows.Count; row++)
                {
                    try
                    {
                        Range cell = sheet.Cells[row, lotColIndex];
                        if (cell != null && cell.Value2 != null)
                        {
                            string lotValue = cell.Value2.ToString().Trim();
                            if (!string.IsNullOrEmpty(lotValue) && !lotRows.ContainsKey(lotValue))
                            {
                                lotRows.Add(lotValue, row);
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
            else
            {
                // 如果找不到 Lot 標題，則搜尋第一列中可能的 Lot
                for (int row = 1; row <= sheet.UsedRange.Rows.Count; row++)
                {
                    try
                    {
                        Range cell = sheet.Cells[row, 1];
                        if (cell != null && cell.Value2 != null)
                        {
                            string cellValue = cell.Value2.ToString().Trim();
                            // 檢查是否符合 Lot 格式
                            if (cellValue.Contains("AV-I") && !lotRows.ContainsKey(cellValue))
                            {
                                lotRows.Add(cellValue, row);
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

            return lotRows;
        }

        private void ProcessLotData(Worksheet sheet, int lotRow, Dictionary<string, int> elementColumns, List<ParseRowData> result, LogEntry log)
        {
            try
            {
                // 從第一列獲取 Lot 編號
                string lotNumber = sheet.Cells[lotRow, 1].Value2.ToString().Trim();

                foreach (var element in elementColumns.Skip(1))
                {
                    string elementName = element.Key;
                    int elementCol = element.Value;

                    try
                    {
                        // 獲取元素數值
                        Range valueCell = sheet.Cells[lotRow, elementCol];
                        if (valueCell != null && valueCell.Value2 != null)
                        {
                            string cellValue = valueCell.Value2.ToString().Trim();

                            // 檢查數值是否為 "--"，如果是則跳過
                            if (cellValue == "--")
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"Lot: {lotNumber}, 元素: {elementName}, 值為「--」，已跳過",
                                    Type = LogType.Info
                                });
                                continue; // 跳過此元素
                            }

                            double value;
                            if (double.TryParse(cellValue, out value))
                            {
                                // 建立解析結果對象
                                var rowData = new ParseRowData
                                {
                                    Lot = lotNumber,
                                    ParameterName = elementName,
                                    Value = value,
                                    Unit = null, // 假設單位是 μg/g，可能需要根據實際情況調整
                                    SampleName = this.SampleName
                                };

                                result.Add(rowData);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"Lot: {lotNumber}, 元素: {elementName}, 值: {value}",
                                    Type = LogType.Info
                                });
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"Lot: {lotNumber}, 元素: {elementName}, 無法解析值: '{cellValue}'",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"處理 Lot {lotNumber} 的元素 {elementName} 時出錯: {ex.Message}",
                            Type = LogType.Error
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"處理行 {lotRow} 的數據時出錯: {ex.Message}",
                    Type = LogType.Error
                });
            }
        }
    }
}