using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    /// <summary>
    /// 解析包含多個Lot和五次平均的Excel檔案
    /// 尋找指定Lot號碼，並提取其對應的五次平均值
    /// </summary>
    internal class ParseSurface_TensionExcel : IDocParseType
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
                // 使用第一個工作表
                _Worksheet worksheet = workbook.Sheets[1];

                // 獲取使用範圍
                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastCol = usedRange.Columns.Count;

                // 尋找Lot號碼
                int valueRow = -1;
                int lotCol = -1;
                bool lotFound = false;
                string lotValue="";
                for (int lotRow = 1; lotRow <= lastRow; lotRow++)
                {
                    for (int col = 1; col <= lastCol; col++)
                    {
                        string cellValue = GetCellStringValue(worksheet, lotRow, col);
                        if (!string.IsNullOrEmpty(cellValue) && cellValue.Contains("Lot") &&
                            lotRow + 1 <= lastRow && col + 1 <= lastCol)
                        {
                            // 找到Lot標題後，檢查右側儲存格是否為我們要找的Lot號碼
                            lotValue = GetCellStringValue(worksheet, lotRow, col + 1);
                            var lotParts=lotValue.Split(new char[] { '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
                            if (!string.IsNullOrEmpty(lotParts[0]) && lotParts[0].Trim()== Lot.Trim())
                            {
                                valueRow = lotRow;
                                lotCol = col + 1; // Lot號碼所在的列
                                lotFound = true;
                                break;
                            }
                        }
                    }
                    if (lotValue!="") 
                    {
                        // 找到Average行（通常在Lot下方的數據之後）
                        int averageRow = -1;
                        for (int row = valueRow + 1; row <= lastRow; row++)
                        {
                            string value = GetCellStringValue(worksheet, row, 1);
                            if (!string.IsNullOrEmpty(value) && (value.Contains("Average") || value.Contains("平均")))
                            {
                                averageRow = row;
                                lotRow=row;//批號檢查指標停在Average
                                break;
                            }

                            // 如果找到下一個Lot，則表示已經超出了當前Lot的範圍
                            if (!string.IsNullOrEmpty(value) && value.Contains("Lot") && row > valueRow + 1)
                            {
                                lotRow=row-1;//回到Lot Row繼續
                                break;
                            }
                        }

                        if (averageRow == -1)
                        {
                            log.SubMessages.Add(new LogDetail { Message = "找不到Average行", Type = LogType.Error });
                            return result;
                        }

                        // 尋找「五次平均」列（通常在表格的最右側）
                        int fiveTimesAvgCol = -1;
                        for (int col = lastCol; col >= 1; col--)
                        {
                            string value = GetCellStringValue(worksheet, valueRow + 10, col); // 通常在第10個數據行

                            if (!string.IsNullOrEmpty(value) && value.Contains("五次平均"))
                            {
                                fiveTimesAvgCol = col;
                                break;
                            }
                        }

                        // 如果沒找到「五次平均」文字，嘗試找最後一列（因為可能只有值沒有標題）
                        if (fiveTimesAvgCol == -1)
                        {
                            for (int col = lastCol; col >= 1; col--)
                            {
                                // 檢查該列是否有數值
                                bool hasValue = false;
                                for (int r = valueRow + 1; r <= averageRow; r++)
                                {
                                    double? val = GetCellDoubleValue(worksheet, r, col);
                                    if (val.HasValue)
                                    {
                                        hasValue = true;
                                        break;
                                    }
                                }

                                if (hasValue)
                                {
                                    fiveTimesAvgCol = col;
                                    break;
                                }
                            }
                        }

                        if (fiveTimesAvgCol == -1)
                        {
                            log.SubMessages.Add(new LogDetail { Message = "找不到「五次平均」列", Type = LogType.Error });
                            return result;
                        }

                        // 獲取Average行的五次平均值
                        double? fiveTimesAvgValue = GetCellDoubleValue(worksheet, averageRow, fiveTimesAvgCol);

                        if (!fiveTimesAvgValue.HasValue)
                        {
                            log.SubMessages.Add(new LogDetail { Message = "五次平均值為空或無法解析為數字", Type = LogType.Error });
                            return result;
                        }

                        // 根據Lot號碼的尾碼決定階段名稱
                        string stageName = DetermineStageName(lotValue);

                        // 將五次平均值加入結果，四捨五入到小數點第二位
                        double roundedValue = Math.Round(fiveTimesAvgValue.Value, 2, MidpointRounding.AwayFromZero);
                        var rowData = new ParseRowData
                        {
                            Lot=Lot,
                            ParameterName = $"Surface Tension-{stageName}",
                            Value = roundedValue,
                            Unit = "mN/m"
                        };

                        result.Add(rowData);

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"{rowData.ParameterName}: {rowData.Value} {rowData.Unit}",
                            Type = LogType.Info
                        });
                        lotValue="";
                    }
                }

                if (!lotFound)
                {
                    log.SubMessages.Add(new LogDetail { Message = $"找不到指定的Lot號碼: {Lot}", Type = LogType.Error });
                    return result;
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

        // 根據Lot號碼的尾碼決定階段名稱
        private string DetermineStageName(string lotNumber)
        {
            // 階段對應表
            Dictionary<string, string> stageNames = new Dictionary<string, string>
            {
                { "I", "初" },
                { "M", "中" },
                { "F", "後" }
            };

            // 檢查Lot號碼的尾碼
            if (!string.IsNullOrEmpty(lotNumber))
            {
                // 處理可能的格式，例如：5A021BQ-I
                string[] parts = lotNumber.Split(new char[] { '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length > 0)
                {
                    // 取最後一部分
                    string lastPart = parts[parts.Length - 1];

                    // 如果最後一部分只有一個字符且在對應表中
                    if (lastPart.Length == 1 && stageNames.ContainsKey(lastPart))
                    {
                        return stageNames[lastPart];
                    }

                    // 如果整個Lot結尾是I, M, F
                    if (lotNumber.EndsWith("I") && stageNames.ContainsKey("I"))
                        return stageNames["I"];
                    if (lotNumber.EndsWith("M") && stageNames.ContainsKey("M"))
                        return stageNames["M"];
                    if (lotNumber.EndsWith("F") && stageNames.ContainsKey("F"))
                        return stageNames["F"];
                }
            }

            // 默認返回空字符串
            return "";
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