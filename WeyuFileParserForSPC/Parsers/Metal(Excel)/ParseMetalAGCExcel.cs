using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    public class ParseMetalAGCExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        // 需要處理的工作表名稱
        private readonly string[] SHEET_NAMES = new string[]
        {
            "333全系列",
            "F-2.0&FM non-T", 
            "5003-tsmc&non-T",
            "1016&4100&5023&XD"
        };

        // 需要處理的檢驗項目元素
        private readonly string[] TARGET_ELEMENTS = new string[]
        {
            "B", "Na", "Mg", "Al", "K", "Ca", "Ti", "Cr", "Mn", "Fe", 
            "Co", "Ni", "Cu", "Zn", "Zr", "Ag", "Cd", "Pb", "Cl", "Li", "Sn"
        };

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            Lot="NA";
            var result = new List<ParseRowData>();
            
            // 記錄需要更新的行號列表，Key是工作表名稱，Value是該工作表中已處理的行號列表
            Dictionary<string, List<int>> processedRowsBySheet = new Dictionary<string, List<int>>();
            
            try
            {
                Workbook workbook = docObjs[0] as Workbook;

                // 處理所有指定的工作表
                foreach (string sheetName in SHEET_NAMES)
                {
                    Worksheet targetSheet = FindWorksheet(workbook, sheetName);
                    if (targetSheet != null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"開始處理工作表: {sheetName}",
                            Type = LogType.Info
                        });

                        List<int> sheetProcessedRows = new List<int>();
                        var sheetResults = ParseMetalSheet(targetSheet, sheetProcessedRows, log);
                        result.AddRange(sheetResults);

                        // 記錄該工作表的處理行號
                        if (sheetProcessedRows.Count > 0)
                        {
                            processedRowsBySheet[sheetName] = sheetProcessedRows;
                        }

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"工作表 {sheetName} 處理完成，產生 {sheetResults.Count} 筆資料",
                            Type = LogType.Info
                        });
                    }
                    else
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"找不到工作表: {sheetName}",
                            Type = LogType.Warn
                        });
                    }
                }

                // 處理完成後，更新所有已處理行的"本次處理項目"欄位並儲存檔案
                if (processedRowsBySheet.Count > 0)
                {
                    UpdateProcessedRowsAndSave(workbook, processedRowsBySheet, log);
                }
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

        private void UpdateProcessedRowsAndSave(Workbook workbook, Dictionary<string, List<int>> processedRowsBySheet, LogEntry log)
        {
            try
            {
                string processTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                int totalProcessedRows = 0;

                // 更新每個工作表中已處理的行
                foreach (var sheetData in processedRowsBySheet)
                {
                    string sheetName = sheetData.Key;
                    List<int> processedRows = sheetData.Value;

                    Worksheet targetSheet = FindWorksheet(workbook, sheetName);
                    if (targetSheet != null)
                    {
                        // 找到 LotNo 行和 "本次處理項目" 列
                        int lotNoRow = FindLotNoRow(targetSheet);
                        if (lotNoRow != -1)
                        {
                            int processColumn = FindProcessColumn(targetSheet, lotNoRow);
                            if (processColumn != -1)
                            {
                                // 更新該工作表中已處理的行
                                foreach (int rowIndex in processedRows)
                                {
                                    try
                                    {
                                        Range cell = targetSheet.Cells[rowIndex, processColumn];
                                        if (cell != null && cell.Value2 != null)
                                        {
                                            string currentValue = cell.Value2.ToString().Trim();
                                            // 只更新原本為"Y"的欄位
                                            if (currentValue.Equals("Y", StringComparison.OrdinalIgnoreCase))
                                            {
                                                cell.Value2 = processTime;
                                                totalProcessedRows++;
                                            }
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"更新工作表 {sheetName} 第{rowIndex}行的處理時間失敗：{ex.Message}",
                                            Type = LogType.Error
                                        });
                                    }
                                }
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"在工作表 {sheetName} 中找不到「本次處理項目」欄位，無法更新處理時間",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                }

                // 強制儲存Excel檔案，不檢查相容性以免被中斷
                try
                {
                    // 禁用所有 Excel 應用程式警告對話框
                    workbook.Application.DisplayAlerts = false;
                    workbook.CheckCompatibility = false;
                    
                    // 直接使用 Save() 方法儲存原檔案，避免相容性檢查
                    workbook.Save();
                    
                    // 恢復警告對話框設定
                    workbook.Application.DisplayAlerts = true;
                    workbook.CheckCompatibility = true;
                    
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"Excel檔案已儲存，共處理了 {totalProcessedRows} 筆資料，處理時間：{processTime}",
                        Type = LogType.Info
                    });
                }
                catch (Exception ex)
                {
                    // 發生錯誤時確保恢復警告對話框設定
                    try
                    {
                        workbook.Application.DisplayAlerts = true;
                        workbook.CheckCompatibility = true;
                    }
                    catch { }
                    
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"儲存Excel檔案失敗：{ex.Message}",
                        Type = LogType.Error
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"更新處理時間失敗：{ex.Message}",
                    Type = LogType.Error
                });
            }
        }

        private Worksheet FindWorksheet(Workbook workbook, string sheetName)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return sheet;
                }
            }
            return null;
        }

        private List<ParseRowData> ParseMetalSheet(Worksheet sheet, List<int> processedRows, LogEntry log)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 找到 LotNo 行
                int lotNoRow = FindLotNoRow(sheet);
                if (lotNoRow == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"在工作表 {sheet.Name} 中找不到 LotNo 行",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 獲取檢驗項目列索引映射
                Dictionary<string, int> elementColumns = GetElementColumns(sheet, lotNoRow);
                if (elementColumns.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"在工作表 {sheet.Name} 中找不到任何檢驗項目",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 找到 "本次處理項目" 列
                int processColumn = FindProcessColumn(sheet, lotNoRow);
                if (processColumn == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"在工作表 {sheet.Name} 中找不到「本次處理項目」欄位",
                        Type = LogType.Warn
                    });
                }

                // 找到 LotNo 列
                int lotNoColumn = FindLotNoColumn(sheet, lotNoRow);
                if (lotNoColumn == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"在工作表 {sheet.Name} 中找不到 LotNo 欄位",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 處理所有符合條件的批號
                result = ProcessAllLots(sheet, lotNoRow, lotNoColumn, processColumn, elementColumns, processedRows, log);
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析工作表 {sheet.Name} 失敗: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private int FindLotNoRow(Worksheet sheet)
        {
            try
            {
                Range foundCell = sheet.UsedRange.Find(
                    What: "LotNo",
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

            return -1;
        }

        private int FindLotNoColumn(Worksheet sheet, int lotNoRow)
        {
            try
            {
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[lotNoRow, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string cellValue = cell.Value2.ToString().Trim();
                        if (cellValue.Equals("LotNo", StringComparison.OrdinalIgnoreCase))
                        {
                            return col;
                        }
                    }
                }
            }
            catch
            {
                // 忽略讀取錯誤
            }

            return -1;
        }

        private int FindProcessColumn(Worksheet sheet, int lotNoRow)
        {
            try
            {
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[lotNoRow, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string cellValue = cell.Value2.ToString().Trim();
                        if (cellValue.Contains("本次處理項目"))
                        {
                            return col;
                        }
                    }
                }
            }
            catch
            {
                // 忽略讀取錯誤
            }

            return -1;
        }

        private Dictionary<string, int> GetElementColumns(Worksheet sheet, int elementRow)
        {
            Dictionary<string, int> elementColumns = new Dictionary<string, int>();

            try
            {
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[elementRow, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string elementName = cell.Value2.ToString().Trim();
                        elementName = elementName.Replace("-1","");
                        
                        // 檢查是否為目標元素
                        if (TARGET_ELEMENTS.Contains(elementName))
                        {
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

        private List<ParseRowData> ProcessAllLots(Worksheet sheet, int lotNoRow, int lotNoColumn, int processColumn, 
            Dictionary<string, int> elementColumns, List<int> processedRows, LogEntry log)
        {
            var result = new List<ParseRowData>();

            try
            {
                Range usedRange = sheet.UsedRange;
                int lastRow = usedRange.Rows.Count;

                // 從 LotNo 行的下一行開始處理
                for (int row = lotNoRow + 1; row <= lastRow; row++)
                {
                    try
                    {
                        // 獲取 LotNo
                        Range lotCell = sheet.Cells[row, lotNoColumn];
                        if (lotCell == null || lotCell.Value2 == null)
                            continue;

                        string lotNumber = lotCell.Value2.ToString().Trim();
                        
                        // 跳過 LotNo="--"
                        if (lotNumber == "--" || string.IsNullOrEmpty(lotNumber))
                            continue;

                        // 檢查是否需要處理 (本次處理項目 = "Y")
                        bool shouldProcess = false;
                        if (processColumn != -1)
                        {
                            Range processCell = sheet.Cells[row, processColumn];
                            if (processCell != null && processCell.Value2 != null)
                            {
                                string processValue = processCell.Value2.ToString().Trim();
                                shouldProcess = processValue.Equals("Y", StringComparison.OrdinalIgnoreCase);
                            }
                            else
                            {
                                shouldProcess = false;
                            }
                        }

                        if (!shouldProcess)
                            continue;

                        // 檢查是否包含"初流"或"一本目"
                        bool hasValidSample = CheckValidSample(sheet, row, log);
                        if (!hasValidSample)
                            continue;

                        // 處理此批號的檢驗項目
                        var lotResults = ProcessLotElements(sheet, row, lotNumber, elementColumns, log);
                        result.AddRange(lotResults);

                        // 如果有處理結果，將行號加入processedRows列表
                        if (lotResults.Count > 0)
                        {
                            processedRows.Add(row);
                            
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {lotNumber} 處理完成，產生 {lotResults.Count} 筆檢驗項目資料 (第{row}行)",
                                Type = LogType.Info
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"處理第 {row} 行資料時發生錯誤: {ex.Message}",
                            Type = LogType.Error
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"處理批號資料時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        private bool CheckValidSample(Worksheet sheet, int row, LogEntry log)
        {
            try
            {
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                // 檢查該行是否不為"後流"或"二本目"
                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[row, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string cellValue = cell.Value2.ToString();
                        if (cellValue.Contains("後流") || cellValue.Contains("2本目"))
                        {
                            return false;
                        }
                    }
                }
            }
            catch
            {
                // 忽略檢查錯誤
            }

            return true;
        }

        private List<ParseRowData> ProcessLotElements(Worksheet sheet, int row, string lotNumber, 
            Dictionary<string, int> elementColumns, LogEntry log)
        {
            var result = new List<ParseRowData>();

            foreach (var element in elementColumns)
            {
                string elementName = element.Key;
                int elementCol = element.Value;

                try
                {
                    Range valueCell = sheet.Cells[row, elementCol];
                    if (valueCell != null && valueCell.Value2 != null)
                    {
                        string cellValue = valueCell.Value2.ToString().Trim();

                        // 跳過結果為"-"的項目
                        if (cellValue == "-" || string.IsNullOrEmpty(cellValue))
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"Lot: {lotNumber}, 元素: {elementName}, 值為「-」，已跳過",
                                Type = LogType.Info
                            });
                            continue;
                        }

                        double value;
                        if (double.TryParse(cellValue, out value))
                        {
                            // 決定取樣名稱
                            string sampleName = DetermineSampleName(sheet, row);

                            var rowData = new ParseRowData
                            {
                                Lot = lotNumber,
                                ParameterName = elementName,
                                Value = value,
                                Unit = "μg/g", // 假設單位為 μg/g
                                SampleName = sampleName
                            };

                            result.Add(rowData);

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"Lot: {lotNumber}, 元素: {elementName}, 值: {value}, 取樣: {sampleName}",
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

            return result;
        }

        private string DetermineSampleName(Worksheet sheet, int row)
        {
            try
            {
                Range usedRange = sheet.UsedRange;
                int lastColumn = usedRange.Columns.Count;

                // 檢查該行內容以決定取樣名稱
                for (int col = 1; col <= lastColumn; col++)
                {
                    Range cell = sheet.Cells[row, col];
                    if (cell != null && cell.Value2 != null)
                    {
                        string cellValue = cell.Value2.ToString();
                        if (cellValue.Contains("初流"))
                        {
                            return "1";
                        }
                        else if (cellValue.Contains("一本目"))
                        {
                            return "1"; // 假設一本目對應 1
                        }
                    }
                }
            }
            catch
            {
                // 忽略檢查錯誤
            }

            return this.SampleName; // 預設值
        }
    }
}