using Microsoft.Office.Interop.Excel;
using Org.BouncyCastle.Asn1.X509;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using WeyuCore_H5;
using WeyuCore_H5.Models.DCMate;

namespace WeyuSPCService
{
    /// <summary>
    /// 解析粘度與密度Excel檔案
    /// 尋找WEYUPROCESS為Y的行，並從樣品名欄位提取批號及其對應的粘度平均值與密度平均值
    /// 自動跳過diw（去離子水）批號和已處理過的重複批號
    /// </summary>
    internal class ParseViscosityDensityExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = 1;
        public string SampleName { get; set; } = "NA";

        /// <summary>
        /// 解析粘度與密度Excel檔案
        /// </summary>
        /// <param name="docObjs">Excel文件對象列表</param>
        /// <param name="log">日誌記錄對象</param>
        /// <param name="spcGroup">SPC分組名稱</param>
        /// <returns>解析結果列表</returns>
        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            Lot = "NA";
            var result = new List<ParseRowData>();

            try
            {
                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;
                int startRow = 1;
                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"開始處理粘度與密度Excel，總列數：{lastRow}",
                    Type = LogType.Info
                });

                // 尋找 WEYUPROCESS、样品名、mPa·s 和 g/cm³ 欄位位置
                int weyuProcessColumnIndex = -1;
                int sampleNameColumnIndex = -1;
                int mPaColumnIndex = -1;
                int densityColumnIndex = -1;

                // 搜尋表頭
                for (int row = 1; row <= Math.Min(20, lastRow); row++) // 只搜尋前20行
                {
                    for (int col = 1; col <= lastColumn; col++)
                    {
                        string headerText = GetCellStringValue(worksheet, row, col);
                        if (!string.IsNullOrEmpty(headerText))
                        {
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
                            // 完全匹配 "样品名" 或 "樣品名"
                            if (headerText.Trim().Equals("样品名", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("樣品名", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("Sample Name", StringComparison.OrdinalIgnoreCase))
                            {
                                sampleNameColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到完全匹配的\"樣品名\"標題，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }

                            // 匹配「mPa·s」或「mPa.s」或「mPas」
                            if (headerText.Trim().Equals("mPa·s", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("mPa.s", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("mPas", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Contains("mPa"))
                            {
                                mPaColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到粘度數值欄位「{headerText}」，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }

                            // 匹配「g/cm³」或「g/cm3」或類似密度單位
                            if (headerText.Trim().Equals("g/cm³", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("g/cm3", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Equals("g/cm^3", StringComparison.OrdinalIgnoreCase) ||
                                headerText.Trim().Contains("g/cm"))
                            {
                                densityColumnIndex = col;
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到密度數值欄位「{headerText}」，位於第{col}列",
                                    Type = LogType.Info
                                });
                            }
                        }
                    }

                    // 如果都找到了，可以提前結束搜尋
                    if (weyuProcessColumnIndex != -1 && sampleNameColumnIndex != -1 && 
                        mPaColumnIndex != -1 && densityColumnIndex != -1)
                    { 
                        startRow = row + 1;
                        break; 
                    }
                }

                // 如果沒有找到WEYUPROCESS欄位，使用預設值
                if (weyuProcessColumnIndex == -1)
                {
                    weyuProcessColumnIndex = 5; // 預設第5列
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到\"WEYUPROCESS\"欄位，使用預設值第5欄",
                        Type = LogType.Info
                    });
                }

                // 如果沒有找到样品名欄位，使用預設值（A列）
                if (sampleNameColumnIndex == -1)
                {
                    sampleNameColumnIndex = 4; // 預設第4列
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到\"樣品名\"欄位，使用預設值第4欄",
                        Type = LogType.Info
                    });
                }

                // 如果沒有找到mPa·s欄位，記錄警告
                if (mPaColumnIndex == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到「mPa·s」欄位，將使用預設偏移量（右移2欄）",
                        Type = LogType.Warn
                    });
                }

                // 如果沒有找到密度欄位，記錄警告
                if (densityColumnIndex == -1)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到「g/cm³」欄位，將使用預設偏移量（右移3欄）",
                        Type = LogType.Warn
                    });
                }

                // 記錄需要更新的行號列表和已處理的批號
                List<int> processedRows = new List<int>();
                HashSet<string> processedLots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // 搜尋WEYUPROCESS為"Y"的所有行
                for (int row = startRow; row <= lastRow; row++)
                {
                    // 檢查這一行是否已經被處理過，如果是則跳過
                    if (processedRows.Contains(row))
                    {
                        continue;
                    }

                    // 檢查WEYUPROCESS欄位是否為"Y"
                    string weyuProcessValue = GetCellStringValue(worksheet, row, weyuProcessColumnIndex);

                    if (!string.IsNullOrEmpty(weyuProcessValue) && weyuProcessValue.Trim().Equals("Y", StringComparison.OrdinalIgnoreCase))
                    {
                        // 獲取批號（從樣品名欄位）
                        string cellValue = GetCellStringValue(worksheet, row, sampleNameColumnIndex);

                        if (!string.IsNullOrEmpty(cellValue))
                        {
                            // 提取實際批號
                            string actualLot = ExtractLotNumber(cellValue);
                            
                            // 檢查是否為 diw（去離子水），如果是則跳過
                            if (actualLot.Equals("diw", StringComparison.OrdinalIgnoreCase))
                            {
                                processedRows.Add(row);
                                continue;
                            }

                            // 檢查是否已經處理過此批號，如果是則跳過
                            if (processedLots.Contains(actualLot))
                            {
                                continue;
                            }

                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"在第{row}行找到需要處理的資料：{cellValue}，提取批號：{actualLot}",
                                Type = LogType.Info
                            });
                            // 確保觸發行本身也加入已處理列表
                            if (!processedRows.Contains(row))
                                processedRows.Add(row);
                 
                           
                            if (EquipmentName == "Q26-2" || EquipmentName == "Q26-4" || EquipmentName == "Q26-5" || EquipmentName == "Q26-6")
                            {
                                // 處理該批號的粘度資料
                                var viscosityResults = ProcessViscosityForLot(actualLot, usedRange, mPaColumnIndex, processedRows, log);
                                if (viscosityResults.Count > 0)
                                {
                                    result.AddRange(viscosityResults);
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"批號 {actualLot} 粘度處理完成，產生 {viscosityResults.Count} 筆資料",
                                        Type = LogType.Info
                                    });
                                }
                            }
                            if (EquipmentName == "Q55-1" || EquipmentName == "Q55-2" || EquipmentName == "Q55-3")
                            {
                                // 處理該批號的密度資料
                                var densityResults = ProcessDensityForLot(actualLot, usedRange, densityColumnIndex, processedRows, log);
                                if (densityResults.Count > 0)
                                {
                                    result.AddRange(densityResults);
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"批號 {actualLot} 密度處理完成，產生 {densityResults.Count} 筆資料",
                                        Type = LogType.Info
                                    });
                                }
                            }
                            // 標記此批號為已處理（無論是否產生結果，避免重複處理）
                            processedLots.Add(actualLot);
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {actualLot} 處理完成。",
                                Type = LogType.Info
                            });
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
                            Message = $"Excel檔案已強制儲存，共處理了 {processedLots.Count} 個批號的 {processedRows.Count} 筆資料",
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
                            Message = $"強制儲存Excel檔案失敗：{ex.Message}",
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
                else
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"處理完成，共處理 {processedLots.Count} 個批號，產生 {result.Count} 筆粘度與密度資料",
                        Type = LogType.Info
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析失敗: {ex.Message}\n{ex.StackTrace}",
                    Type = LogType.Error
                });
            }

            return result;
        }

        /// <summary>
        /// 處理指定批號的粘度資料
        /// </summary>
        /// <param name="lotNumber">批號</param>
        /// <param name="usedRange">Excel使用範圍</param>
        /// <param name="mPaColumnIndex">mPa·s欄位的列索引，-1表示使用預設偏移量</param>
        /// <param name="processedRows">已處理行列表</param>
        /// <param name="log">日誌記錄對象</param>
        /// <returns>解析結果列表</returns>
        private List<ParseRowData> ProcessViscosityForLot(string lotNumber, Range usedRange, int mPaColumnIndex, List<int> processedRows, LogEntry log)
        {
            var result = new List<ParseRowData>();

            string[] targets = new string[]
            {
                $"{lotNumber}-1",
                $"{lotNumber}-2",
                $"{lotNumber}-5",
                $"{lotNumber}-10",
                $"{lotNumber}-49",
            };

            foreach (string target in targets)
            {
                var vals = new List<double>();

                Range firstCell = usedRange.Find(
                    target,
                    Type.Missing,
                    XlFindLookIn.xlValues,
                    XlLookAt.xlWhole,
                    XlSearchOrder.xlByRows,
                    XlSearchDirection.xlNext,
                    false,
                    Type.Missing,
                    false);

                if (firstCell != null)
                {
                    Range currentCell = firstCell;
                    do
                    {
                        processedRows.Add(currentCell.Row);
                        Range valueCell;
                        if (mPaColumnIndex != -1)
                        {
                            // 使用找到的mPa·s欄位位置
                            _Worksheet worksheet = usedRange.Worksheet;
                            valueCell = worksheet.Cells[currentCell.Row, mPaColumnIndex];
                        }
                        else
                        {
                            // 使用預設偏移量
                            valueCell = currentCell.Offset[0, 2];
                        }

                        if (valueCell != null && valueCell.Value2 != null)
                        {
                            if (double.TryParse(valueCell.Text.ToString().Trim(), out double val))
                            {
                                vals.Add(val);
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 {target} → {val} mPa.s (第{currentCell.Row}行)",
                                    Type = LogType.Info
                                });
                            }
                        }
                        currentCell = usedRange.FindNext(currentCell);
                    }
                    while (currentCell != null && currentCell.Address != firstCell.Address);
                }

                if (vals.Count >= 2)
                {
                    var rawStage = target.EndsWith("-1") ? "1" : "2";

                    // 取最後兩筆
                    var lastTwo = vals.Skip(vals.Count - 2).ToList();
                    double avg = Math.Round(lastTwo.Average(), 2,MidpointRounding.AwayFromZero);

                    var parseRowData = new ParseRowData
                    {
                        Lot = lotNumber,
                        ParameterName = $"N{rawStage}{GetAGCRawSampleName(rawStage)}",
                        Value = avg,
                        Unit = "mPa.s"
                    };
                    //rawdata 只有 1 , 2 階段
                    //var rawStage = target.EndsWith("-1") ? "1" : "2";
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName = $"黏度 N{rawStage}",
                    //    ParameterName = $"N{rawStage}-I",
                    //    OriginalValue = lastTwo[0]
                    //});
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName = $"黏度 N{rawStage}",
                    //    ParameterName = $"N{rawStage}-F",
                    //    OriginalValue = lastTwo[1]
                    //});

                    result.Add(parseRowData);

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"粘度-{rawStage} 平均值: {avg} mPa.s（使用最後三筆，共 {vals.Count} 筆）",
                        Type = LogType.Info
                    });
                }
                else
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"樣品 {target} 粘度資料不足三筆（僅 {vals.Count} 筆），未處理",
                        Type = LogType.Warn
                    });
                }
            }

            return result;
        }

        /// <summary>
        /// 處理指定批號的密度資料
        /// </summary>
        /// <param name="lotNumber">批號</param>
        /// <param name="usedRange">Excel使用範圍</param>
        /// <param name="densityColumnIndex">g/cm³欄位的列索引，-1表示使用預設偏移量</param>
        /// <param name="processedRows">已處理行列表</param>
        /// <param name="log">日誌記錄對象</param>
        /// <returns>解析結果列表</returns>
        private List<ParseRowData> ProcessDensityForLot(string lotNumber, Range usedRange, int densityColumnIndex, List<int> processedRows, LogEntry log)
        {
            var result = new List<ParseRowData>();

            string[] targets = new string[]
            {
                $"{lotNumber}-1",
                $"{lotNumber}-2",
                $"{lotNumber}-5",
                $"{lotNumber}-6",
                $"{lotNumber}-10",
                $"{lotNumber}-49",
            };

            foreach (string target in targets)
            {
                var vals = new List<double>();

                Range firstCell = usedRange.Find(
                    target,
                    Type.Missing,
                    XlFindLookIn.xlValues,
                    XlLookAt.xlWhole,
                    XlSearchOrder.xlByRows,
                    XlSearchDirection.xlNext,
                    false,
                    Type.Missing,
                    false);

                if (firstCell != null)
                {
                    Range currentCell = firstCell;
                    do
                    {
                        if (!processedRows.Contains(currentCell.Row))
                            processedRows.Add(currentCell.Row);
                        Range valueCell;
                        if (densityColumnIndex != -1)
                        {
                            // 使用找到的g/cm³欄位位置
                            _Worksheet worksheet = usedRange.Worksheet;
                            valueCell = worksheet.Cells[currentCell.Row, densityColumnIndex];
                        }
                        else
                        {
                            // 使用預設偏移量
                            valueCell = currentCell.Offset[0, 3];
                        }

                        if (valueCell != null && valueCell.Value2 != null)
                        {
                            if (double.TryParse(valueCell.Text.ToString().Trim(), out double val))
                            {
                                vals.Add(val);
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 {target} → {val} g/cm³ (第{currentCell.Row}行)",
                                    Type = LogType.Info
                                });
                            }
                        }
                        currentCell = usedRange.FindNext(currentCell);
                    }
                    while (currentCell != null && currentCell.Address != firstCell.Address);
                }

                if (vals.Count >= 2)
                {
                    var rawStage = target.EndsWith("-1") ? "1" : "2";

                    // 取最後兩筆
                    var lastTwo = vals.Skip(vals.Count - 2).ToList();
                    double avg = Math.Round(lastTwo.Average(), 4,MidpointRounding.AwayFromZero); // 密度通常精確到小數點後4位

                    var parseRowData = new ParseRowData
                    {
                        Lot = lotNumber,
                        ParameterName = $"N{rawStage}{GetAGCRawSampleName(rawStage)}",
                        Value = avg,
                        Unit = "g/cm³",
                        SampleName= rawStage
                    };
                    //rawdata 只有 1 , 2 階段
                    //var rawStage = target.EndsWith("-1") ? "1" : "2";
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName = $"密度 N{rawStage}",
                    //    ParameterName = $"N{rawStage}-I",
                    //    OriginalValue = lastTwo[0]
                    //});
                    //parseRowData.SourceDataList.Add(new SourceData
                    //{
                    //    SPCFileName = $"密度 N{rawStage}",
                    //    ParameterName = $"N{rawStage}-F",
                    //    OriginalValue = lastTwo[1]
                    //});

                    result.Add(parseRowData);
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"密度-{rawStage} 平均值: {avg} g/cm³（使用最後兩筆，共 {vals.Count} 筆）",
                        Type = LogType.Info
                    });
                }
                else
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"樣品 {target} 密度資料不足三筆（僅 {vals.Count} 筆），未處理",
                        Type = LogType.Warn
                    });
                }
            }

            return result;
        }
        private string GetAGCRawSampleName(string rawStage)
        {
            if (rawStage == "1" || rawStage == "49")
                return "-I";
            else
                return "-F";
        }
        /// <summary>
        /// 提取批號：從字串中提取最後一個有效的批號部分
        /// 例如："5A021BQ-I" => "5A021BQ"
        /// 例如："Test 5A021BQ Sample" => "5A021BQ"
        /// </summary>
        /// <param name="input">輸入字串</param>
        /// <returns>提取的批號</returns>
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

                // 檢查是否像批號（通常包含字母和數字的組合，長度大於2）
                if (part.Length > 2 && ContainsLetterAndDigit(part))
                {
                    // JSR 如果批號包含'-I', '-M', '-F'等後綴，去除它們
                    if (part.EndsWith("-I") || part.EndsWith("-M") || part.EndsWith("-F"))
                    {
                        return part.Substring(0, part.Length - 2);
                    }
                    // AGC 如果批號包含'-1', '-2', '-5', '-10', '-49'等後綴，去除它們
                    else if (part.EndsWith("-10") || part.EndsWith("-49"))
                    {
                        return part.Substring(0, part.Length - 3);
                    }
                    else if (part.EndsWith("-1") || part.EndsWith("-2") || part.EndsWith("-5"))
                    {
                        return part.Substring(0, part.Length - 2);
                    }
                    return part;
                }
            }

            // 如果沒找到符合條件的批號，返回第一個部分
            if (parts.Length > 0)
            {
                string firstPart = parts[0].Trim();
                // JSR 如果第一個部分包含'-I', '-M', '-F'等後綴，去除它們
                if (firstPart.EndsWith("-I") || firstPart.EndsWith("-M") || firstPart.EndsWith("-F"))
                {
                    return firstPart.Substring(0, firstPart.Length - 2);
                }
                // AGC 如果批號包含'-1', '-2', '-5', '-10', '-49'等後綴，去除它們
                else if (firstPart.EndsWith("-10") || firstPart.EndsWith("-49"))
                {
                    return firstPart.Substring(0, firstPart.Length - 3);
                }
                else if (firstPart.EndsWith("-1") || firstPart.EndsWith("-2") || firstPart.EndsWith("-5"))
                {
                    return firstPart.Substring(0, firstPart.Length - 2);
                }
                return firstPart;
            }

            return input.Trim(); // 備用方案，返回原始字串
        }

        /// <summary>
        /// 檢查字串是否同時包含字母和數字
        /// </summary>
        /// <param name="str">輸入字串</param>
        /// <returns>是否包含字母和數字</returns>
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
        /// 安全讀取 Excel 字串
        /// </summary>
        /// <param name="sheet">工作表</param>
        /// <param name="row">行號</param>
        /// <param name="col">列號</param>
        /// <returns>單元格字串值</returns>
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

        /// <summary>
        /// 安全讀取 Excel 數字
        /// </summary>
        /// <param name="sheet">工作表</param>
        /// <param name="row">行號</param>
        /// <param name="col">列號</param>
        /// <returns>單元格數字值</returns>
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