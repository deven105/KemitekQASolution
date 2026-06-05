using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;
using System.Text.RegularExpressions;

namespace WeyuSPCService
{
    /// <summary>
    /// Zeta-初
    /// Zeta-中
    /// Zeta-後
    /// </summary>
    internal class ParseZetaExcel : IDocParseType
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
                // 獲取第一個工作表
                _Worksheet worksheet = workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastCol = usedRange.Columns.Count;

                // 尋找三個階段的數據：初(I)、中(M)、後(F)
                Dictionary<string, double> zetaValues = new Dictionary<string, double>();

                // 定義階段標識符
                Dictionary<string, string> stageIdentifiers = new Dictionary<string, string>
                {
                    { "I", "初" },
                    { "M", "中" },
                    { "F", "後" }
                };

                // 搜尋每個階段
                foreach (var stage in stageIdentifiers.Keys)
                {
                    // 尋找對應批次的 AVE 行
                    string lotPattern = $"{Lot.Replace("-", "[-]?")}-{stage}";

                    int? aveRow = FindAverageRow(worksheet, lotPattern, lastRow, lastCol, log);

                    if (aveRow.HasValue)
                    {
                        // 找到 zeta potential 值所在的列
                        int? zetaCol = FindZetaPotentialColumn(worksheet, aveRow.Value, lastCol, log);

                        if (zetaCol.HasValue)
                        {
                            double? zetaValue = GetCellDoubleValue(worksheet, aveRow.Value, zetaCol.Value);
                            if (zetaValue.HasValue)
                            {
                                zetaValues[$"{stage}"] = zetaValue.Value;
                            }
                        }
                    }
                }

                // 將結果加入到輸出集合，四捨五入到小數點第二位
                foreach (var stageId in stageIdentifiers.Keys)
                {
                    string stageName = stageIdentifiers[stageId];
                    if (zetaValues.ContainsKey(stageId))
                    {
                        double roundedValue = Math.Round(zetaValues[stageId], 2,MidpointRounding.AwayFromZero);
                        var rowData = new ParseRowData
                        {
                            Lot=Lot,
                            ParameterName = $"Zeta-{stageName}",
                            Value = roundedValue,
                            Unit = "mV"
                        };

                        result.Add(rowData);

                        // 只記錄結果的日誌
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"{rowData.ParameterName}: {rowData.Value} {rowData.Unit}",
                            Type = LogType.Info
                        });
                    }
                }

                // 移除結果為空的日誌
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

        // 尋找包含指定批次號碼的平均值行
        private int? FindAverageRow(_Worksheet sheet, string lotPattern, int lastRow, int lastCol, LogEntry log)
        {
            try
            {
                Regex lotRegex = new Regex(lotPattern, RegexOptions.IgnoreCase);

                for (int row = 1; row <= lastRow; row++)
                {
                    // 檢查是否為平均行 (AVE)
                    string cellValueAve = GetCellStringValue(sheet, row, 1);
                    if (cellValueAve != null && cellValueAve.Trim().Equals("(AVE)", StringComparison.OrdinalIgnoreCase))
                    {
                        // 檢查同一行是否包含指定的批次號碼
                        for (int col = 1; col <= lastCol; col++)
                        {
                            string cellValue = GetCellStringValue(sheet, row, col);
                            if (cellValue != null && lotRegex.IsMatch(cellValue))
                            {
                                return row;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"尋找平均行時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return null;
        }

        // 尋找 zeta potential 欄位所在的列
        private int? FindZetaPotentialColumn(_Worksheet sheet, int row, int lastCol, LogEntry log)
        {
            try
            {
                // 首先搜尋 AVE 行所在列的 zeta potential 值
                for (int col = 1; col <= lastCol; col++)
                {
                    double? cellValue = GetCellDoubleValue(sheet, row, col);
                    if (cellValue.HasValue)
                    {
                        return col;
                    }
                }

                // 如果沒找到，則往上找尋 zeta potential 描述
                for (int r = row - 5; r <= row; r++)
                {
                    if (r < 1) continue;

                    for (int col = 1; col <= lastCol; col++)
                    {
                        string cellValue = GetCellStringValue(sheet, r, col);
                        if (cellValue != null && cellValue.ToLower().Contains("zeta potential"))
                        {
                            return col;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"尋找 zeta potential 欄位時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return null;
        }

        // 安全讀取 Excel 字串值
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

        // 安全讀取 Excel 數值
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