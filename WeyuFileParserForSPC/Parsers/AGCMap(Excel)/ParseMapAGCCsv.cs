using System;
using System.Collections.Generic;
using System.Linq;
using WeyuCore_H5;
using System.IO;
using System.Text;

namespace WeyuSPCService
{
    public class ParseMapAGCCsv : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            Lot = "NA";
            var result = new List<ParseRowData>();

            try
            {
                // docObjs[0] 應該是檔案路徑的字串
                string filePath = docObjs[0] as string;
                if (string.IsNullOrEmpty(filePath))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "無法取得檔案路徑",
                        Type = LogType.Error
                    });
                    return result;
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = "開始解析AGC Map CSV檔案: " + Path.GetFileName(filePath),
                    Type = LogType.Info
                });

                // 偵測檔案編碼並讀取
                Encoding detectedEncoding = DetectFileEncoding(filePath);
                string[] lines = File.ReadAllLines(filePath, detectedEncoding);

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"偵測到檔案編碼: {detectedEncoding.EncodingName}",
                    Type = LogType.Info
                });
                if (lines.Length < 3)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "檔案內容不足，至少需要3行：備註行、數值行、參數名稱行",
                        Type = LogType.Error
                    });
                    return result;
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = "檔案總行數: " + lines.Length.ToString(),
                    Type = LogType.Info
                });

                // 解析CSV格式
                // 第1行：備註/mapping資訊 (忽略)
                // 第2行：參數值
                // 第3行：參數名稱
                // 第1列：批號

                string valuesLine = lines[1];
                string parametersLine = lines[2];

                // 分割數值和參數名稱
                string[] values = valuesLine.Split(',');
                string[] parameters = parametersLine.Split(',');

                if (values.Length != parameters.Length)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "數值欄位數 (" + values.Length.ToString() + ") 與參數名稱欄位數 (" + parameters.Length.ToString() + ") 不一致",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 從第一個數值取得批號
                string lotNumber = values[0].Trim();
                if (string.IsNullOrEmpty(lotNumber))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "無法從第一個數值欄位取得批號",
                        Type = LogType.Error
                    });
                    return result;
                }

                // 驗證批號格式 (如果需要的話)
                if (!IsValidLotFormat(lotNumber))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "批號 '" + lotNumber + "' 格式可能不正確，但仍繼續處理",
                        Type = LogType.Warn
                    });
                }

                this.Lot = lotNumber;
                log.SubMessages.Add(new LogDetail
                {
                    Message = "解析到批號: " + lotNumber,
                    Type = LogType.Info
                });

                // 處理每一個參數（跳過第一個，因為是批號）
                int validParameterCount = 0;
                for (int i = 1; i < values.Length && i < parameters.Length; i++)
                {
                    string valueStr = values[i].Trim();
                    string parameterName = parameters[i].Trim();

                    // 跳過空的參數名稱
                    if (string.IsNullOrEmpty(parameterName))
                    {
                        continue;
                    }

                    // 嘗試解析數值
                    if (double.TryParse(valueStr, out double numericValue))
                    {
                        var rowData = new ParseRowData
                        {
                            Lot = lotNumber,
                            ParameterName = parameterName,
                            Value = Math.Round(numericValue, 4, MidpointRounding.AwayFromZero), // 四捨五入到小數點後4位
                            Unit = DetermineUnit(parameterName),
                            SampleName = this.SampleName
                        };

                        result.Add(rowData);
                        validParameterCount++;

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = "參數: " + parameterName + ", 值: " + numericValue.ToString() + ", 單位: " + (rowData.Unit ?? "null"),
                            Type = LogType.Info
                        });
                    }
                    else if (!string.IsNullOrEmpty(valueStr))
                    {
                        // 如果不是數值但有內容，記錄警告
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = "參數 '" + parameterName + "' 的值 '" + valueStr + "' 無法解析為數值，跳過",
                            Type = LogType.Warn
                        });
                    }
                    // 如果是空值則靜默跳過
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = "AGC Map CSV檔案解析完成，批號: " + lotNumber + "，成功處理 " + validParameterCount.ToString() + " 個參數，產生 " + result.Count.ToString() + " 筆資料",
                    Type = LogType.Info
                });

                if (result.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "警告: 沒有產生任何有效的解析資料",
                        Type = LogType.Warn
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = "解析AGC Map CSV檔案失敗: " + ex.Message + " StackTrace: " + ex.StackTrace,
                    Type = LogType.Error
                });
            }

            return result;
        }

        /// <summary>
        /// 驗證 lot 格式：可以根據實際需求調整驗證規則
        /// </summary>
        /// <param name="lotValue">要驗證的 lot 值</param>
        /// <returns>是否符合格式要求</returns>
        private bool IsValidLotFormat(string lotValue)
        {
            if (string.IsNullOrEmpty(lotValue))
                return false;

            // AGC Map的批號格式可能與原本的不同，這裡放寬驗證
            // 只檢查長度和基本格式
            return lotValue.Length >= 3 && lotValue.Length <= 20;
        }
        /// <summary>
        /// 偵測檔案編碼
        /// </summary>
        /// <param name="filePath">檔案路徑</param>
        /// <returns>偵測到的編碼</returns>
        private Encoding DetectFileEncoding(string filePath)
        {
            // 讀取檔案前幾個位元組來判斷 BOM
            byte[] buffer = new byte[4];
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                fs.Read(buffer, 0, 4);
            }
    
            // 檢查 UTF-8 BOM
            if (buffer[0] == 0xEF && buffer[1] == 0xBB && buffer[2] == 0xBF)
                return Encoding.UTF8;
    
            // 檢查 UTF-16 BE BOM
            if (buffer[0] == 0xFE && buffer[1] == 0xFF)
                return Encoding.BigEndianUnicode;
    
            // 檢查 UTF-16 LE BOM
            if (buffer[0] == 0xFF && buffer[1] == 0xFE)
                return Encoding.Unicode;
    
            // 沒有 BOM，預設使用系統編碼 (ANSI)
            return Encoding.Default;
        }

        /// <summary>
        /// 檢查字串是否包含無效字元
        /// </summary>
        /// <param name="content">要檢查的內容</param>
        /// <returns>是否包含無效字元</returns>
        private bool HasInvalidCharacters(string content)
        {
            // 檢查常見的亂碼字元
            return content.Contains("�") || 
                   content.Any(c => c > 127 && c < 160); // 控制字元範圍
        }
        /// <summary>
        /// 根據參數名稱決定單位
        /// </summary>
        /// <param name="parameterName">參數名稱</param>
        /// <returns>參數單位</returns>
        private string DetermineUnit(string parameterName)
        {
            if (string.IsNullOrEmpty(parameterName))
                return null;

            // 根據參數名稱推斷單位
            string lowerParam = parameterName.ToLowerInvariant();

            // TOC相關
            if (lowerParam.Contains("toc"))
                return "ppb";

            // 比抵抗
            if (lowerParam.Contains("resistivity") || lowerParam.Contains("比抵抗"))
                return "MΩ·cm";

            // LPC
            if (lowerParam.Contains("lpc"))
                return "counts/ml";

            // pH相關
            if (lowerParam.Contains("ph"))
                return null; // pH通常沒有單位

            // 導電度
            if (lowerParam.Contains("導電度") || lowerParam.Contains("conductivity"))
                return "μS/cm";

            // 濃度
            if (lowerParam.Contains("濃度") || lowerParam.Contains("concentration"))
                return "%";

            // 投入量、流速
            if (lowerParam.Contains("投入量") || lowerParam.Contains("流速"))
                return "L";

            // 壓力
            if (lowerParam.Contains("壓力") || lowerParam.Contains("pressure"))
                return "MPa";

            // 溫度
            if (lowerParam.Contains("溫度") || lowerParam.Contains("temperature"))
                return "℃";

            // 時間
            if (lowerParam.Contains("時間") || lowerParam.Contains("time"))
                return "min";

            // 如果無法判斷，返回null
            return null;
        }
    }
}