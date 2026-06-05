using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    internal class ParseCPSExcel : IDocParseType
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
                // 確保工作簿有 Sheet2
                if (workbook.Sheets.Count < 2)
                {
                    log.SubMessages.Add(new LogDetail { Message = "Excel 檔案中沒有 Sheet2", Type = LogType.Error });
                    return result;
                }

                _Worksheet worksheet = workbook.Sheets[1]; // 獲取 Sheet2

                // 尋找表頭行
                int headerRow = FindHeaderRow(worksheet, log);
                if (headerRow == -1)
                {
                    log.SubMessages.Add(new LogDetail { Message = "找不到表頭行", Type = LogType.Error });
                    return result;
                }

                // 確定各欄位的位置
                Dictionary<string, int> columnIndexes = GetColumnIndexes(worksheet, headerRow, log);
                if (columnIndexes.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail { Message = "無法識別必要的欄位", Type = LogType.Error });
                    return result;
                }

                // 讀取資料行
                Range dataRange = worksheet.UsedRange;
                int lastRow = dataRange.Rows.Count;

                // 尋找各階段 (I/M/F) 的資料
                Dictionary<string, Dictionary<string, double>> stageData = new Dictionary<string, Dictionary<string, double>>();

                for (int row = headerRow + 1; row <= lastRow; row++)
                {
                    // 檢查是否為有效的資料行
                    string stage = GetCellStringValue(worksheet, row, columnIndexes["作業事項"]);
                    if (string.IsNullOrEmpty(stage)) continue;

                    stage = stage.Trim().ToUpper();
                    if (stage == "I" || stage == "M" || stage == "F")
                    {
                        Dictionary<string, double> rowData = new Dictionary<string, double>();

                        // 讀取各測量值
                        foreach (var column in columnIndexes)
                        {
                            if (column.Key != "作業事項" && column.Key != "Lot No.")
                            {
                                double? value = GetCellDoubleValue(worksheet, row, column.Value);
                                if (value.HasValue)
                                {
                                    rowData[column.Key] = value.Value;
                                }
                            }
                        }

                        stageData[stage] = rowData;
                    }
                }

                // 轉換階段標識
                Dictionary<string, string> stageNames = new Dictionary<string, string>
                {
                    { "I", "初" },
                    { "M", "中" },
                    { "F", "後" }
                };

                // 組合結果
                foreach (var stage in stageData)
                {
                    string stageName = stageNames.ContainsKey(stage.Key) ? stageNames[stage.Key] : stage.Key;

                    foreach (var measurement in stage.Value)
                    {
                        // 跳過 SD 欄位，不添加到結果集合中
                        if (measurement.Key == "SD") // 完全匹配 "SD"
                            continue;

                        string paramName = $"{measurement.Key.Replace("CPS","CPS_")}-{stageName}";
                        string unit = DetermineUnit(measurement.Key);

                        var rowData = new ParseRowData
                        {
                            Lot=Lot,
                            ParameterName = paramName,
                            Value = Math.Round(measurement.Value, 2, MidpointRounding.AwayFromZero),
                            Unit = unit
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

        // 尋找表頭行 - 返回行號而非 Range 物件
        private int FindHeaderRow(_Worksheet sheet, LogEntry log)
        {
            Range usedRange = sheet.UsedRange;
            int lastRow = usedRange.Rows.Count;
            int lastCol = usedRange.Columns.Count;

            // 尋找包含「Lot No.」和「作業事項」以及「SD」和「Mean」的行
            // 這四個特徵同時出現的可能性更高是我們要的表頭行
            for (int row = 1; row <= lastRow; row++)
            {
                bool hasLot = false;
                bool hasOperation = false;
                bool hasSD = false;
                bool hasMean = false;
                bool hasCPSD = false;

                for (int col = 1; col <= lastCol; col++)
                {
                    string cellValue = GetCellStringValue(sheet, row, col);
                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        if (cellValue.Contains("Lot No.") || cellValue.Contains("Lot")) hasLot = true;
                        if (cellValue.Contains("作業事項")) hasOperation = true;
                        if (cellValue.Contains("SD")) hasSD = true;
                        if (cellValue.Contains("Mean")) hasMean = true;
                        if (cellValue.Contains("CPSD")) hasCPSD = true;
                    }
                }

                // 滿足最少三個條件，可能是表頭行
                if ((hasLot && hasOperation && (hasSD || hasMean || hasCPSD)) ||
                    (hasOperation && hasSD && hasMean))
                {
                    return row;
                }
            }

            // 如果找不到同時滿足條件的行，退而求其次
            // 找含有「作業事項」和「SD」或「Mean」的行
            for (int row = 1; row <= lastRow; row++)
            {
                bool hasOperation = false;
                bool hasSDorMean = false;

                for (int col = 1; col <= lastCol; col++)
                {
                    string cellValue = GetCellStringValue(sheet, row, col);
                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        if (cellValue.Contains("作業事項")) hasOperation = true;
                        if (cellValue.Contains("SD") || cellValue.Contains("Mean")) hasSDorMean = true;
                    }
                }

                if (hasOperation && hasSDorMean)
                {
                    return row;
                }
            }

            return -1;
        }

        // 獲取各欄位的位置 - 直接使用 _Worksheet
        private Dictionary<string, int> GetColumnIndexes(_Worksheet sheet, int headerRow, LogEntry log)
        {
            Dictionary<string, int> indexes = new Dictionary<string, int>();
            Range usedRange = sheet.UsedRange;
            int lastCol = usedRange.Columns.Count;

            // 要尋找的欄位
            List<string> targetColumns = new List<string>
            {
                "Lot No.", "作業事項", "SD", "Mean",
                "CPSD25", "CPSD50", "CPSD75", "CPSD95"
            };

            for (int col = 1; col <= lastCol; col++)
            {
                string header = GetCellStringValue(sheet, headerRow, col);
                if (!string.IsNullOrEmpty(header))
                {
                    foreach (var target in targetColumns)
                    {
                        if (header.Contains(target) && !indexes.ContainsKey(target))
                        {
                            indexes[target] = col;
                            break;
                        }
                    }
                }
            }

            // 檢查是否找到必要欄位「作業事項」
            if (!indexes.ContainsKey("作業事項"))
            {
                log.SubMessages.Add(new LogDetail { Message = "找不到「作業事項」欄位", Type = LogType.Error });
            }

            return indexes;
        }

        // 根據測量類型決定單位
        private string DetermineUnit(string measurementType)
        {
            if (measurementType == "SD")
            {
                return "μm";
            }
            else
            {
                return "nm";
            }
        }

        // 安全讀取 Excel 字串 - 使用 _Worksheet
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

        // 安全讀取 Excel 數字 - 使用 _Worksheet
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