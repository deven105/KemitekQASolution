using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using WeyuCore_H5;
using WeyuCore_H5.Models.JSR;

namespace WeyuSPCService
{
    /// <summary>
    /// Zeta AGC Excel parser
    /// </summary>
    internal class ParseZetaAGCExcel : IDocParseType
    {
        private readonly JSRService _jsrService;

        public ParseZetaAGCExcel() : this(null) { }

        public ParseZetaAGCExcel(JSRService jsrService)
        {
            _jsrService = jsrService;
        }
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        /// <summary>
        /// Parse Zeta data from the second worksheet's mV column and apply product specific corrections.
        /// </summary>
        public List<ParseRowData> Parse(List<object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = workbook.Sheets[2];
                Range usedRange = worksheet.UsedRange;
                int lastRow = usedRange.Rows.Count;

                var mvValues = new List<double>();
                for (int row = 2; row <= lastRow; row++)
                {
                    double? mv = GetCellDoubleValue(worksheet, row, 9); // column I
                    if (mv.HasValue)
                    {
                        mvValues.Add(mv.Value);
                    }
                }

                if (mvValues.Count > 0)
                {
                    double avg = Math.Round(mvValues.Average(), 2, MidpointRounding.AwayFromZero);

                   
                    if (Files != null && Files.Count > 0)
                    {
                        string fileDirectory = System.IO.Path.GetDirectoryName(Files[0].FullName);
                        if (!string.IsNullOrEmpty(fileDirectory))
                        {
                            try
                            {
                                ZetaDataCorrection.LoadConfigFromDirectory(fileDirectory);
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"從目錄 {fileDirectory} 載入 Zeta 補正設定",
                                    Type = LogType.Info
                                });
                            }
                            catch (Exception ex)
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"載入 Zeta 補正設定檔失敗: {ex.Message}，使用預設設定",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                    string partNumber = GetPartNumberFromLot(Lot, log);
                    if (!string.IsNullOrEmpty(partNumber) && ZetaDataCorrection.HasCorrectionSettings(partNumber))
                    {
                        try
                        {
                            double corrected = ZetaDataCorrection.ApplyCorrection(avg, partNumber);

                            string stage = SampleName;
                            if (stage != "1")
                                stage = "2";
                            string parameterName = $"N{stage}{GetAGCRawSampleName()}";
                            var parseRowData= new ParseRowData
                            {
                                Lot = Lot,
                                ParameterName = parameterName,
                                SampleName = stage,
                                Value = corrected,
                                Unit = "mV"
                            };

                            //for (int i=0;i<mvValues.Count;i++)
                            //{ 
                            //    parseRowData.SourceDataList.Add(new SourceData
                            //    {
                            //        SPCFileName= "Zeta",
                            //        ParameterName="N"+(i+1).ToString(),
                            //        OriginalValue =  mvValues[i]
                            //    });
                            //}

                            
                           
                           
                           
               

                            result.Add(parseRowData);

                              
                            // 取得補正公式資訊
                            string correctionFormula = ZetaDataCorrection.GetCorrectionFormula(partNumber);
                            
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"{parameterName}: 原始值 {avg} mV，補正後 {corrected} mV (料號: {partNumber}，補正公式: {correctionFormula ?? "未知"})",
                                Type = LogType.Info
                            });
                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"Zeta 補正計算失敗: {ex.Message}，使用原始數據",
                                Type = LogType.Error
                            });
                           
                        }
                    }
                    else
                    {
                        string stage = SampleName;
                        if (stage != "1")
                            stage = "2";
                        string parameterName = $"N{stage}{GetAGCRawSampleName()}";

                        result.Add(new ParseRowData
                        {
                            Lot = Lot,
                            ParameterName = parameterName,
                            SampleName = stage,
                            Value = avg,
                            Unit = "mV"
                        });
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"批號 {Lot} 對應的料號 {partNumber ?? "未知"} 沒有 Zeta 補正設定，使用原始數據",
                            Type = LogType.Info
                        });
                    }

                }
                else
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "未找到 Zeta Potential 數據",
                        Type = LogType.Warn
                    });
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
        private string GetAGCRawSampleName()
        {
            if (SampleName == "1" || SampleName == "49")
                return "-I";
            else
                return "-F";
        }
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
        private string GetPartNumberFromLot(string lot, LogEntry log)
        {
            try
            {
                var partInfo = _jsrService?.GetLotBasPartNo(lot);
                if (partInfo != null)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"從批號 {lot} 取得料號: {partInfo.PartCategory}",
                        Type = LogType.Info
                    });
                    return partInfo.PartCategory;
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"無法從批號 {lot} 取得料號資訊",
                    Type = LogType.Warn
                });
                return null;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"從批號 {lot} 取得料號時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
                return null;
            }
        }

        private string DetermineStageName(string lotNumber)
        {
            if (string.IsNullOrEmpty(lotNumber))
                return string.Empty;

            var supportedStages = Enumerable.Range(1, 50).Select(i => i.ToString()).ToArray();

            // 先嘗試從分隔符號分割的最後部分取得階段
            string[] parts = lotNumber.Split(new char[] { '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 1)
            {
                string lastPart = parts[parts.Length - 1];
                if (supportedStages.Contains(lastPart))
                    return lastPart;
            }

            // 再嘗試從結尾匹配階段
            var matchedStage = supportedStages.FirstOrDefault(stage => lotNumber.EndsWith(stage));
            return matchedStage ?? string.Empty;
        }
    }
}
