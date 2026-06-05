using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;

namespace WeyuSPCService
{
    internal class ParseSPC_Excel : IDocParseType
    {
        // 實作介面要求的屬性
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();

            System.Data.DataTable dtExcel = new System.Data.DataTable("SPC_SourceData");

            try
            {
                if (docObjs == null || docObjs.Count == 0) throw new Exception("找不到 Excel 物件");

                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = null;

                // --- 尋找名為 "WEYU" 的工作表 ---
                foreach (_Worksheet sh in workbook.Sheets)
                {
                    if (sh.Name.Trim().ToUpper() == "WEYU")
                    {
                        worksheet = sh;
                        break;
                    }
                }

                if (worksheet == null)
                {
                    // 1. 記錄錯誤訊息到 log 物件中 (畫面或 Log 檔看得到)
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"⚠️ 跳過檔案：在檔案中找不到名為 'WEYU' 的工作表。",
                        Type = LogType.Error
                    });

                    // 2. 直接回傳空結果，讓源頭迴圈可以繼續跑下一個檔案
                    return result;
                }

                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;
                int lastCol = usedRange.Columns.Count;

                // --- 步驟 1: 建立 DataTable 結構 (Header) ---
                for (int c = 1; c <= lastCol; c++)
                {
                    string colName = GetCellStringValue(worksheet, 1, c);
                    if (string.IsNullOrEmpty(colName)) colName = "Col_" + c;
                    // 避免 DataTable 欄位重複報錯
                    if (dtExcel.Columns.Contains(colName)) colName = colName + "_" + c;

                    dtExcel.Columns.Add(colName);
                }

                // --- 步驟 2: 填充 Row 資料 ---
                for (int r = 2; r <= lastRow; r++)
                {
                    DataRow newRow = dtExcel.NewRow();
                    bool hasData = false;

                    for (int c = 1; c <= lastCol; c++)
                    {
                        string cellValue = GetCellStringValue(worksheet, r, c);
                        newRow[c - 1] = cellValue;
                        if (!string.IsNullOrEmpty(cellValue)) hasData = true;
                    }

                    // 只加入有內容的列
                    if (hasData) dtExcel.Rows.Add(newRow);
                }

                // 🎯 [中斷點請設在這裡] 🎯
                // 此時 dtExcel 已完整裝載 WEYU 工作表的資料
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"✅ WEYU 工作表讀取成功：取得 {dtExcel.Rows.Count} 列資料",
                    Type = LogType.Info
                });

            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"❌ 解析失敗: {ex.Message}", Type = LogType.Error });
            }


            foreach (DataRow row in dtExcel.Rows)
            {
                // 1. 抓取批號 (LOT)
                string currentLot = row[0]?.ToString().Trim();

                // 2. 基本過濾 (過濾空值、0、Excel 錯誤代碼)
                if (string.IsNullOrEmpty(currentLot) || currentLot == "0" || currentLot.Contains("-21468"))
                    continue;

                // 3. 遍歷數據欄位 (從 Index 1 開始，例如 D25-1, D50-1...)
                for (int c = 1; c < dtExcel.Columns.Count; c++)
                {
                    string colName = dtExcel.Columns[c].ColumnName;
                    string rawVal = row[c]?.ToString();

                    if (double.TryParse(rawVal, out double doubleVal))
                    {
                        // 建立一筆主要的解析結果
                        var rowData = new ParseRowData
                        {
                            Lot = currentLot,
                            ParameterName = colName,   // 填入 D25-1 等名稱
                            Value = doubleVal,
                            Unit = "",                 // 若無單位可留空
                            SampleName = "NA",         // 若無初中後區分，填預設值
                            Result = "",               // 正常資料保留空白
                        };

                        // 4. 填充來源資料 (SourceDataList)
                        // 系統通常會用這個來追溯這筆數值是從哪個檔案、哪個參數來的
                        rowData.SourceDataList.Add(new SourceData
                        {
                            ParameterName = colName,
                            OriginalValue = doubleVal,
                            SPCFileName = this.Files.FirstOrDefault()?.Name ?? "Unknown"
                        });

                        result.Add(rowData);
                    }
                }
            }

            // 滿足介面：記錄最後一個批號
            if (result.Any()) this.Lot = result.Last().Lot;


            return result;
        }

        /// <summary>
        /// 安全取得 Excel 儲存格字串
        /// </summary>
        private string GetCellStringValue(_Worksheet sheet, int row, int col)
        {
            Range cell = null;
            try
            {
                cell = sheet.Cells[row, col];
                if (cell != null && cell.Value2 != null)
                {
                    return cell.Value2.ToString().Trim();
                }
            }
            catch { }
            finally
            {
                // 釋放 COM 資源（選配，視記憶體壓力而定）
                // if (cell != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(cell);
            }
            return null;
        }
    }
}