using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    internal class ParseSZExcel : IDocParseType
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
                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = workbook.Sheets[1]; // 假設數據在第一個工作表
                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastCol = usedRange.Columns.Count;

                // 尋找表頭行 (含有 "粒徑(%)" 的行)
                int headerRow = FindHeaderRow(worksheet, lastRow, lastCol, log);
                if (headerRow == -1)
                {
                    log.SubMessages.Add(new LogDetail { Message = "找不到粒徑表頭行", Type = LogType.Error });
                    return result;
                }

                // 分析表頭，找出各百分比列的位置
                Dictionary<string, int> columnIndexes = GetColumnIndexes(worksheet, headerRow, lastCol, log);
                if (columnIndexes.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail { Message = "無法識別必要的粒徑百分比欄位", Type = LogType.Error });
                    return result;
                }

                // 尋找包含初、中、後數據的行
                Dictionary<string, int> stageRows = FindStageRows(worksheet, headerRow, lastRow, lastCol, log);
                if (stageRows.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail { Message = "找不到初、中、後階段的數據行", Type = LogType.Error });
                    return result;
                }

                // 定義需要提取的參數
                string[] stageTags = { "初", "中", "後" };
                string[] percentTags = { "Mean", "D25", "D50", "D75","D80","D95","D99" };
                string[] percentColumns = { "mean", "25", "50", "75","80","95", "99" };

                // 處理每個階段的數據
                foreach (var stageTag in stageTags)
                {
                    // 確定該階段的行號
                    string stageKey = stageTag == "初" ? "I" : (stageTag == "中" ? "M" : "F");
                    if (!stageRows.ContainsKey(stageKey)) continue;
                    int rowIndex = stageRows[stageKey];

                    // 提取每個百分比的數據
                    for (int i = 0; i < percentTags.Length; i++)
                    {
                        string paramName = $"{percentTags[i]}-{stageTag}";

                        if (columnIndexes.ContainsKey(percentColumns[i]))
                        {
                            int colIndex = columnIndexes[percentColumns[i]];
                            double? value = GetCellDoubleValue(worksheet, rowIndex, colIndex);

                            if (value.HasValue)
                            {
                                // 四捨五入到小數點後第二位
                                double roundedValue = Math.Round(value.Value, 2, MidpointRounding.AwayFromZero);
                                var rowData = new ParseRowData
                                {
                                    Lot=Lot,
                                    ParameterName = paramName,
                                    Value = roundedValue,
                                    Unit = "nm"
                                };

                                result.Add(rowData);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"{rowData.ParameterName}: {rowData.Value} {rowData.Unit}",
                                    Type = LogType.Info
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析粒徑數據失敗: {ex.Message}\nStackTrace: {ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        // 尋找表頭行
        private int FindHeaderRow(_Worksheet sheet, int lastRow, int lastCol, LogEntry log)
        {
            for (int row = 1; row <= lastRow; row++)
            {
                for (int col = 1; col <= lastCol; col++)
                {
                    string cellValue = GetCellStringValue(sheet, row, col);
                    if (!string.IsNullOrEmpty(cellValue) && cellValue.Contains("粒徑"))
                    {
                        return row;
                    }
                }
            }
            return -1;
        }

        // 獲取各百分比欄位的位置
        private Dictionary<string, int> GetColumnIndexes(_Worksheet sheet, int headerRow, int lastCol, LogEntry log)
        {
            Dictionary<string, int> indexes = new Dictionary<string, int>();

            // 目標欄位：mean, 5.0, 10.0, 25.0, 50.0, 75.0, 80.0, 95.0, 99.0
            string[] targetColumns = { "mean", "5", "10", "25", "50", "75", "80", "95", "99" };

            for (int col = 1; col <= lastCol; col++)
            {
                string header = GetCellStringValue(sheet, headerRow, col);
                if (!string.IsNullOrEmpty(header))
                {
                    foreach (var target in targetColumns)
                    {
                        if (header.ToLower().Contains(target.ToLower()) && !indexes.ContainsKey(target))
                        {
                            indexes[target] = col;
                            break;
                        }
                    }
                }
            }

            return indexes;
        }

        // 尋找初、中、後階段的資料行
        private Dictionary<string, int> FindStageRows(_Worksheet sheet, int headerRow, int lastRow, int lastCol, LogEntry log)
        {
            Dictionary<string, int> stageRows = new Dictionary<string, int>();

            for (int row = headerRow + 1; row <= lastRow; row++)
            {
                for (int col = 1; col <= 3; col++) // 通常階段標識在前幾列
                {
                    string cellValue = GetCellStringValue(sheet, row, col);
                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        if (cellValue.Contains("-I"))
                        {
                            stageRows["I"] = row;
                        }
                        else if (cellValue.Contains("-M"))
                        {
                            stageRows["M"] = row;
                        }
                        else if (cellValue.Contains("-F"))
                        {
                            stageRows["F"] = row;
                        }
                    }
                }
            }

            return stageRows;
        }

        // 安全讀取 Excel 字串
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
            catch { }

            return null;
        }

        // 安全讀取 Excel 數字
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
            catch { }

            return null;
        }
    }
}