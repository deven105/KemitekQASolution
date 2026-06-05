using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;
using WeyuCore_H5;
using System.IO;
using Org.BouncyCastle.Asn1.X509;

namespace WeyuSPCService
{
    /// <summary>
    /// 解析黏度Excel檔案
    /// 尋找指定Lot號碼，並提取其對應的平均值
    /// </summary>
    internal class ParseViscosityExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; }=1;
        public string SampleName{ get; set; }="NA";
       public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();

            try
            {
                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;

                string[] targets = new string[]
                {
                    $"{Lot}-I",
                    $"{Lot}-M",
                    $"{Lot}-F"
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
                            var rightCell = currentCell.Offset[0, 2];
                            if (double.TryParse(rightCell.Text.ToString().Trim(), out double val))
                            {
                                vals.Add(val);
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"找到 {target} → {val} mPa.s",
                                    Type = LogType.Info
                                });
                            }
                            currentCell = usedRange.FindNext(currentCell);
                        }
                        while (currentCell != null && currentCell.Address != firstCell.Address);
                    }

                    if (vals.Count >= 3)
                    {
                        string stage = target.EndsWith("-I", StringComparison.OrdinalIgnoreCase) ? "初" :
                                       target.EndsWith("-M", StringComparison.OrdinalIgnoreCase) ? "中" :
                                       target.EndsWith("-F", StringComparison.OrdinalIgnoreCase) ? "後" : "";

                        // 取最後三筆
                        var lastThree = vals.Skip(vals.Count - 3).ToList();
                        double avg = Math.Round(lastThree.Average(), 3 ,MidpointRounding.AwayFromZero);

                        result.Add(new ParseRowData
                        {
                            Lot=Lot,
                            ParameterName = $"黏度-{stage}",
                            Value = avg,
                            Unit = "mPa.s"
                        });

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"粘度-{stage} 平均值: {avg} mPa.s（使用最後三筆，共 {vals.Count} 筆）",
                            Type = LogType.Info
                        });
                    }
                    else
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"樣品 {target} 資料不足三筆（僅 {vals.Count} 筆），未處理",
                            Type = LogType.Warn
                        });
                    }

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
                if (parts.Length > 1)
                {
                    // 取最後一部分
                    string lastPart = parts[parts.Length - 1];

                    // 如果最後一部分只有一個字符且在對應表中
                    if (lastPart.Length == 1 && stageNames.ContainsKey(lastPart))
                    {
                        return stageNames[lastPart];
                    }
                }

                // 如果整個Lot結尾是I, M, F
                if (lotNumber.EndsWith("I") && stageNames.ContainsKey("I"))
                    return stageNames["I"];
                if (lotNumber.EndsWith("M") && stageNames.ContainsKey("M"))
                    return stageNames["M"];
                if (lotNumber.EndsWith("F") && stageNames.ContainsKey("F"))
                    return stageNames["F"];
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