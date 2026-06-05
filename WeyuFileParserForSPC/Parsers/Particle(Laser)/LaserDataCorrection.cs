using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;

namespace WeyuSPCService
{
    /// <summary>
    /// 粒徑數據補正計算類別
    /// </summary>
    public static class LaserDataCorrection
    {
        /// <summary>
        /// 補正設定緩存
        /// </summary>
        private static Dictionary<string, CorrectionSettings> _correctionConfigs = null;

        /// <summary>
        /// 補正模式
        /// </summary>
        public enum CorrectionMode
        {
            /// <summary>
            /// 兩個檔案先進行補正運算，再算兩個檔案平均
            /// </summary>
            CorrectThenAverage,
            
            /// <summary>
            /// 兩個檔案先平均，再算補正運算
            /// </summary>
            AverageThenCorrect
        }

        /// <summary>
        /// 補正設定結構
        /// </summary>
        public class CorrectionSettings
        {
            /// <summary>
            /// 補正模式
            /// </summary>
            [JsonConverter(typeof(Newtonsoft.Json.Converters.StringEnumConverter))]
            public CorrectionMode Mode { get; set; }

            /// <summary>
            /// 補正公式字典 (參數名稱 -> 公式字串)
            /// 公式中可使用的變數:
            /// - VALUE: 原始值 (用於 CorrectThenAverage 模式)
            /// - AVERAGE: 平均值 (用於 AverageThenCorrect 模式)
            /// </summary>
            public Dictionary<string, string> Formulas { get; set; } = new Dictionary<string, string>();

            /// <summary>
            /// DMAX 是否需要補正
            /// </summary>
            public bool DMaxNeedsCorrection { get; set; } = true;

            /// <summary>
            /// 描述說明
            /// </summary>
            public string Description { get; set; } = "";
        }

        /// <summary>
        /// JSON 設定檔結構
        /// </summary>
        public class CorrectionConfigFile
        {
            /// <summary>
            /// 設定檔版本
            /// </summary>
            public string Version { get; set; } = "1.0";

            /// <summary>
            /// 最後更新時間
            /// </summary>
            public DateTime LastUpdated { get; set; } = DateTime.Now;

            /// <summary>
            /// 料號設定
            /// </summary>
            public Dictionary<string, CorrectionSettings> PartNumbers { get; set; } = new Dictionary<string, CorrectionSettings>();
        }

        /// <summary>
        /// 預設的設定檔內容
        /// </summary>
        private static CorrectionConfigFile GetDefaultConfig()
        {
            return new CorrectionConfigFile
            {
                Version = "1.0",
                LastUpdated = DateTime.Now,
                PartNumbers = new Dictionary<string, CorrectionSettings>
                {
                    {
                        "333",
                        new CorrectionSettings
                        {
                            Mode = CorrectionMode.CorrectThenAverage,
                            Description = "兩個檔案先進行補正運算，再算兩個檔案平均",
                            Formulas = new Dictionary<string, string>
                            {
                                { "D25", "1.057016 * VALUE - 0.002883 - 0.00018" },
                                { "D50", "1.460182 * VALUE - 0.035943 - 0.00037" },
                                { "D80", "1.154341 * VALUE - 0.010405 - 0.00015" },
                                { "D99", "1.262918 * VALUE - 0.026618" }
                            },
                            DMaxNeedsCorrection = false
                        }
                    },
                    {
                        "4100",
                        new CorrectionSettings
                        {
                            Mode = CorrectionMode.AverageThenCorrect,
                            Description = "兩個檔案先平均，再算補正運算",
                            Formulas = new Dictionary<string, string>
                            {
                                { "D25", "AVERAGE - 0.000320606060606063" },
                                { "D50", "AVERAGE - 0.000538181818181799" },
                                { "D80", "AVERAGE - 0.00120530303030304" },
                                { "D99", "AVERAGE - 0.00295303030303026" }
                            },
                            DMaxNeedsCorrection = true
                        }
                    },
                    {
                        "5003",
                        new CorrectionSettings
                        {
                            Mode = CorrectionMode.AverageThenCorrect,
                            Description = "兩個檔案先平均，再算補正運算",
                            Formulas = new Dictionary<string, string>
                            {
                                { "D25", "1.06852952 * VALUE - 0.0080655582" },
                                { "D50", "1.01175755 * VALUE - 0.0050740673" },
                                { "D80", "0.90609085 * VALUE + 0.0076387404" },
                                { "D99", "0.47910868 * VALUE + 0.0844829686" }
                            },
                            DMaxNeedsCorrection = false
                        }
                    }
                }
            };
        }

        /// <summary>
        /// 從指定目錄或檔案路徑載入設定
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或完整檔案路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool LoadConfigFromDirectory(string directoryOrFilePath)
        {
            try
            {
                string configFilePath;
                
                // 判斷傳入的是目錄還是檔案路徑
                if (Directory.Exists(directoryOrFilePath))
                {
                    // 如果是目錄，則在目錄下尋找設定檔
                    configFilePath = Path.Combine(directoryOrFilePath, "LaserDataCorrectionConfig.json");
                }
                else if (File.Exists(directoryOrFilePath) && directoryOrFilePath.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                {
                    // 如果是 JSON 檔案路徑，直接使用
                    configFilePath = directoryOrFilePath;
                }
                else
                {
                    // 假設是目錄路徑，嘗試在其中尋找設定檔
                    configFilePath = Path.Combine(directoryOrFilePath, "LaserDataCorrectionConfig.json");
                }

                return LoadConfigFromFile(configFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從目錄載入設定檔失敗: {ex.Message}，使用預設設定");
                _correctionConfigs = GetDefaultConfig().PartNumbers;
                return false;
            }
        }

        /// <summary>
        /// 從 JSON 檔案載入設定
        /// </summary>
        /// <param name="configFilePath">設定檔路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool LoadConfigFromFile(string configFilePath)
        {
            try
            {
                if (!File.Exists(configFilePath))
                {
                    // 如果檔案不存在，建立預設設定檔
                    CreateDefaultConfigFile(configFilePath);
                }

                string jsonContent = File.ReadAllText(configFilePath);
                var configFile = JsonConvert.DeserializeObject<CorrectionConfigFile>(jsonContent);

                if (configFile?.PartNumbers != null)
                {
                    _correctionConfigs = configFile.PartNumbers;
                    Console.WriteLine($"成功載入補正設定檔: {configFilePath}");
                    return true;
                }

                return false;
            }
            catch (Exception ex)
            {
                // 記錄錯誤並使用預設設定
                Console.WriteLine($"載入設定檔失敗: {ex.Message}，使用預設設定");
                _correctionConfigs = GetDefaultConfig().PartNumbers;
                return false;
            }
        }

        /// <summary>
        /// 儲存設定到指定目錄
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或完整檔案路徑</param>
        /// <returns>是否儲存成功</returns>
        public static bool SaveConfigToDirectory(string directoryOrFilePath)
        {
            try
            {
                string configFilePath;
                
                // 判斷傳入的是目錄還是檔案路徑
                if (Directory.Exists(directoryOrFilePath) || (!File.Exists(directoryOrFilePath) && !directoryOrFilePath.EndsWith(".json", StringComparison.OrdinalIgnoreCase)))
                {
                    // 如果是目錄，則在目錄下建立設定檔
                    configFilePath = Path.Combine(directoryOrFilePath, "LaserDataCorrectionConfig.json");
                }
                else
                {
                    // 如果是檔案路徑，直接使用
                    configFilePath = directoryOrFilePath;
                }

                return SaveConfigToFile(configFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"儲存設定檔到目錄失敗: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 儲存設定到 JSON 檔案
        /// </summary>
        /// <param name="configFilePath">設定檔路徑</param>
        /// <returns>是否儲存成功</returns>
        public static bool SaveConfigToFile(string configFilePath)
        {
            try
            {
                var configFile = new CorrectionConfigFile
                {
                    Version = "1.0",
                    LastUpdated = DateTime.Now,
                    PartNumbers = GetCorrectionConfigs()
                };

                string jsonContent = JsonConvert.SerializeObject(configFile, Formatting.Indented);
                
                // 確保目錄存在
                string directory = Path.GetDirectoryName(configFilePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllText(configFilePath, jsonContent);
                Console.WriteLine($"成功儲存補正設定檔: {configFilePath}");
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"儲存設定檔失敗: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 建立預設設定檔
        /// </summary>
        /// <param name="filePath">檔案路徑</param>
        private static void CreateDefaultConfigFile(string filePath)
        {
            try
            {
                var defaultConfig = GetDefaultConfig();
                string jsonContent = JsonConvert.SerializeObject(defaultConfig, Formatting.Indented);
                
                // 確保目錄存在
                string directory = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllText(filePath, jsonContent);
                Console.WriteLine($"已建立預設設定檔: {filePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"建立預設設定檔失敗: {ex.Message}");
            }
        }

        /// <summary>
        /// 取得補正設定（自動載入設定檔）
        /// </summary>
        /// <returns>補正設定字典</returns>
        private static Dictionary<string, CorrectionSettings> GetCorrectionConfigs()
        {
            if (_correctionConfigs == null)
            {
                // 如果沒有設定，使用預設設定
                _correctionConfigs = GetDefaultConfig().PartNumbers;
            }
            return _correctionConfigs ?? new Dictionary<string, CorrectionSettings>();
        }

        /// <summary>
        /// 對兩個檔案的粒徑數據進行補正計算
        /// </summary>
        /// <param name="data1">第一個檔案的粒徑數據</param>
        /// <param name="data2">第二個檔案的粒徑數據</param>
        /// <param name="partNumber">料號</param>
        /// <returns>補正後的數據</returns>
        public static Dictionary<string, double> CorrectParticleData(
            Dictionary<string, double> data1,
            Dictionary<string, double> data2,
            string partNumber)
        {
          
            var settings = GetCorrectionSettings(partNumber);
            if (settings==null)
            {
                throw new ArgumentException($"未找到料號 {partNumber} 的補正係數設定");
            }

           
            var result = new Dictionary<string, double>();

            // 處理有補正公式的參數
            foreach (var formula in settings.Formulas)
            {
                string paramName = formula.Key;
                string formulaExpression = formula.Value;

                if (data1.ContainsKey(paramName) && data2.ContainsKey(paramName))
                {
                    double value1 = data1[paramName];
                    double value2 = data2[paramName];
                    double correctedValue;

                    if (settings.Mode == CorrectionMode.CorrectThenAverage)
                    {
                        // 模式1: 兩個檔案先進行補正運算，再算兩個檔案平均
                        double corrected1 = EvaluateFormula(formulaExpression, value1, 0);
                        double corrected2 = EvaluateFormula(formulaExpression, value2, 0);
                        correctedValue = (corrected1 + corrected2) / 2.0;
                    }
                    else
                    {
                        // 模式2: 兩個檔案先平均，再算補正運算
                        double average = (value1 + value2) / 2.0;
                        correctedValue = EvaluateFormula(formulaExpression, 0, average);
                    }

                    result[paramName] = correctedValue;
                }
                else if (data2.ContainsKey(paramName))
                {
                    // 只有第二個檔案有數據
                    double value2 = data2[paramName];
                    double correctedValue;

                    if (settings.Mode == CorrectionMode.CorrectThenAverage)
                    {
                        correctedValue = EvaluateFormula(formulaExpression, value2, 0);
                    }
                    else
                    {
                        correctedValue = EvaluateFormula(formulaExpression, 0, value2);
                    }

                    result[paramName] = correctedValue;
                }
                else if (data1.ContainsKey(paramName))
                {
                    // 只有第一個檔案有數據
                    double value1 = data1[paramName];
                    double correctedValue;

                    if (settings.Mode == CorrectionMode.CorrectThenAverage)
                    {
                        correctedValue = EvaluateFormula(formulaExpression, value1, 0);
                    }
                    else
                    {
                        correctedValue = EvaluateFormula(formulaExpression, 0, value1);
                    }

                    result[paramName] = correctedValue;
                }
            }

            // 處理 DMAX
            if (settings.DMaxNeedsCorrection)
            {
                // DMAX 需要補正，使用平均值
                if (data1.ContainsKey("DMAX") && data2.ContainsKey("DMAX"))
                {
                    double dmaxValue = (data1["DMAX"] + data2["DMAX"]) / 2.0;
                    result["DMAX"] = dmaxValue;
                }
                else if (data2.ContainsKey("DMAX"))
                {
                    result["DMAX"] = data2["DMAX"];
                }
                else if (data1.ContainsKey("DMAX"))
                {
                    result["DMAX"] = data1["DMAX"];
                }
            }
            else
            {
                // DMAX 不變更，直接使用原值
                if (data2.ContainsKey("DMAX"))
                {
                    result["DMAX"] = data2["DMAX"];
                }
                else if (data1.ContainsKey("DMAX"))
                {
                    result["DMAX"] = data1["DMAX"];
                }
            }

            // 處理其他未定義補正的參數（如 D10, D75, D90 等），直接平均兩個檔案的值
            var allParams = data1.Keys.Union(data2.Keys).ToList();
            foreach (var paramName in allParams)
            {
                if (!result.ContainsKey(paramName))
                {
                    if (data1.ContainsKey(paramName) && data2.ContainsKey(paramName))
                    {
                        // 兩個檔案都有數據，直接平均
                        double average = (data1[paramName] + data2[paramName]) / 2.0;
                        result[paramName] = average;
                    }
                    else if (data2.ContainsKey(paramName))
                    {
                        // 只有第二個檔案有數據
                        result[paramName] = data2[paramName];
                    }
                    else if (data1.ContainsKey(paramName))
                    {
                        // 只有第一個檔案有數據
                        result[paramName] = data1[paramName];
                    }
                }
            }

            return result;
        }

        /// <summary>
        /// 使用 DataTable.Compute 來評估數學表達式
        /// </summary>
        /// <param name="formula">公式字串</param>
        /// <param name="value">原始值</param>
        /// <param name="average">平均值</param>
        /// <returns>計算結果</returns>
        private static double EvaluateFormula(string formula, double value, double average)
        {
            try
            {
                // 替換公式中的變數
                string expression = formula
                    .Replace("VALUE", value.ToString("F10", System.Globalization.CultureInfo.InvariantCulture))
                    .Replace("AVERAGE", average.ToString("F10", System.Globalization.CultureInfo.InvariantCulture));

                // 使用 DataTable.Compute 來計算表達式
                DataTable table = new DataTable();
                var result = table.Compute(expression, null);
                
                return Convert.ToDouble(result);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"公式 '{formula}' 計算失敗: {ex.Message}");
            }
        }

        /// <summary>
        /// 新增或更新料號的補正設定
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <param name="settings">補正設定</param>
        public static void AddOrUpdateCorrectionSettings(string partNumber, CorrectionSettings settings)
        {
            var configs = GetCorrectionConfigs();
            configs[partNumber] = settings;
        }

        /// <summary>
        /// 取得所有已設定的料號清單
        /// </summary>
        /// <returns>料號清單</returns>
        public static List<string> GetSupportedPartNumbers()
        {
            var configs = GetCorrectionConfigs();
            return configs.Keys.ToList();
        }

        /// <summary>
        /// 檢查料號是否有補正設定（支援模糊比對）
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <returns>是否有設定</returns>
        public static bool HasCorrectionSettings(string partNumber)
        {
            var configs = GetCorrectionConfigs();
            return configs.Keys.Any(key => partNumber.Contains(key));
        }

        /// <summary>
        /// 取得料號的補正設定（支援模糊比對）
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <returns>補正設定</returns>
        public static CorrectionSettings GetCorrectionSettings(string partNumber)
        {
            var configs = GetCorrectionConfigs();
            
            // 找到第一個 partNumber 包含的 key
            var matchingKey = configs.Keys.FirstOrDefault(key => partNumber.Contains(key));
            
            if (matchingKey != null)
            {
                return configs[matchingKey];
            }
            
            return null;
        }

        /// <summary>
        /// 測試公式是否有效
        /// </summary>
        /// <param name="formula">公式字串</param>
        /// <param name="testValue">測試值</param>
        /// <param name="testAverage">測試平均值</param>
        /// <returns>是否有效</returns>
        public static bool TestFormula(string formula, double testValue = 1.0, double testAverage = 1.0)
        {
            try
            {
                EvaluateFormula(formula, testValue, testAverage);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 重新載入設定檔
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或檔案路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool ReloadConfig(string directoryOrFilePath)
        {
            _correctionConfigs = null;
            return LoadConfigFromDirectory(directoryOrFilePath);
        }
    }
}