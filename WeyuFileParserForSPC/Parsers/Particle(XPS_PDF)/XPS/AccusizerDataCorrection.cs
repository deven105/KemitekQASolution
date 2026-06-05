using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using static Org.BouncyCastle.Math.EC.ECCurve;
using static WeyuSPCService.AccusizerNanoDataCorrection;

namespace WeyuSPCService
{
    /// <summary>
    /// AGC 粒徑數據補正計算類別
    /// </summary>
    public static class AccusizerDataCorrection
    {
        /// <summary>
        /// 補正設定緩存
        /// </summary>
        private static Dictionary<string, AGCCorrectionSettings> _correctionConfigs = null;
      


        /// <summary>
        /// 補正模式
        /// </summary>
        public enum AGCCorrectionMode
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
        /// AGC 補正設定結構
        /// </summary>
        public class AGCCorrectionSettings
        {
            /// <summary>
            /// 補正模式
            /// </summary>
            [JsonConverter(typeof(Newtonsoft.Json.Converters.StringEnumConverter))]
            public AGCCorrectionMode Mode { get; set; }

            /// <summary>
            /// AGC 補正公式字典 (參數名稱 -> 公式字串)
            /// 公式中可使用的變數:
            /// - VALUE: 原始值 (用於 CorrectThenAverage 模式)
            /// - AVERAGE: 平均值 (用於 AverageThenCorrect 模式)
            /// </summary>
            public Dictionary<string, string> Formulas { get; set; } = new Dictionary<string, string>();

            /// <summary>
            /// 描述說明
            /// </summary>
            public string Description { get; set; } = "";
        }

        /// <summary>
        /// AGC JSON 設定檔結構
        /// </summary>
        public class AGCCorrectionConfigFile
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
            public Dictionary<string, AGCCorrectionSettings> PartNumbers { get; set; } = new Dictionary<string, AGCCorrectionSettings>();
        }

        
        /// <summary>
        /// 預設的 AGC 設定檔內容
        /// </summary>
        private static AGCCorrectionConfigFile GetDefaultAGCConfig()
        {
            return new AGCCorrectionConfigFile
            {
                Version = "1.0",
                LastUpdated = DateTime.Now,
                PartNumbers = new Dictionary<string, AGCCorrectionSettings>
                {
                    {
                        "333F-2.0",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "333F-2.0 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.57", "AVERAGE * 20 + 438000000" },
                                { "≧0.93", "AVERAGE * 20 - 690000" }
                            }
                        }
                    },
                    {
                        "333FM",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "FM-non-T部分 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.57", "AVERAGE * 20 + 105000000" },
                                { "≧0.93", "AVERAGE * 20 - 920000" }
                            }
                        }
                    },
                    {
                        "333F-2.5",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "333F-2.5 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.56", "AVERAGE * 700 * 0.9 + 120000000" },
                                { "≧0.97", "AVERAGE * 700 * 0.155 + 900000" }
                            }
                        }
                    },
                    {
                        "333FP-2.5",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "333FP-2.5 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.56", "AVERAGE * 700 * 1.03427526226186-243691567.907641" },
                                { "≧0.97", "AVERAGE * 700 * 0.1041392310545-188925.832275546" }
                            }
                        }
                    },
                    {
                        "333FQ-2.5",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "333FQ-2.5 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.56", "AVERAGE * 700 * 1.00394542659398-489375525.395405" },
                                { "≧0.97", "AVERAGE * 700 * 0.0834138172888056-541135.926238389" }
                            }
                        }
                    },
                    {
                        "333FM-2.5",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "333FM-2.5 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.56", "AVERAGE * 700 * 1.00394542659398+91939909.980989" },
                                { "≧0.97", "AVERAGE * 700 * 0.0338942124829042+2282721.23535722" }
                            }
                        }
                    },
                    {
                        "4100",
                        new AGCCorrectionSettings
                        {
                            Mode = AGCCorrectionMode.AverageThenCorrect,
                            Description = "4100 - AGC粒子分析補正",
                            Formulas = new Dictionary<string, string>
                            {
                                { "≧0.2", "AVERAGE * 1500000-120000000000" },
                                { "≧0.29", "AVERAGE * 1500000-131000000000" },
                                { "≧0.57", "AVERAGE * 1500000*3.89420053270408+4404465520.08813" },
                                { "≧0.79", "AVERAGE * 1500000*4.22678748136961+1486232363.71502" }
                            }
                        }
                    }
                }
            };
        }

        /// <summary>
        /// 從指定目錄或檔案路徑載入 AGC 設定
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或完整檔案路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool LoadAGCConfigFromDirectory(string directoryOrFilePath)
        {
            try
            {
                string configFilePath;
                
                // 判斷傳入的是目錄還是檔案路徑
                if (Directory.Exists(directoryOrFilePath))
                {
                    // 如果是目錄，則在目錄下尋找 AGC 設定檔
                    configFilePath = Path.Combine(directoryOrFilePath, "AccusizerDataCorrectionConfig.json");
                }
                else if (File.Exists(directoryOrFilePath) && directoryOrFilePath.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                {
                    // 如果是 JSON 檔案路徑，直接使用
                    configFilePath = directoryOrFilePath;
                }
                else
                {
                    // 假設是目錄路徑，嘗試在其中尋找 AGC 設定檔
                    configFilePath = Path.Combine(directoryOrFilePath, "AccusizerDataCorrectionConfig.json");
                }

                return LoadAGCConfigFromFile(configFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從目錄載入 AGC 設定檔失敗: {ex.Message}，使用預設設定");
                _correctionConfigs = GetDefaultAGCConfig().PartNumbers;
                return false;
            }
        }

        /// <summary>
        /// 從 JSON 檔案載入 AGC 設定
        /// </summary>
        /// <param name="configFilePath">設定檔路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool LoadAGCConfigFromFile(string configFilePath)
        {
            try
            {
                if (!File.Exists(configFilePath))
                {
                    // 如果檔案不存在，建立預設 AGC 設定檔
                    CreateDefaultAGCConfigFile(configFilePath);
                }

                string jsonContent = File.ReadAllText(configFilePath);
                var configFile = JsonConvert.DeserializeObject<AGCCorrectionConfigFile>(jsonContent);

                if (configFile?.PartNumbers != null)
                {
                    _correctionConfigs = configFile.PartNumbers;
                    Console.WriteLine($"成功載入 AGC 補正設定檔: {configFilePath}");
                    return true;
                }

                return false;
            }
            catch (Exception ex)
            {
                // 記錄錯誤並使用預設設定
                Console.WriteLine($"載入 AGC 設定檔失敗: {ex.Message}，使用預設設定");
                _correctionConfigs = GetDefaultAGCConfig().PartNumbers;
                return false;
            }
        }

        /// <summary>
        /// 儲存 AGC 設定到指定目錄
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或完整檔案路徑</param>
        /// <returns>是否儲存成功</returns>
        public static bool SaveAGCConfigToDirectory(string directoryOrFilePath)
        {
            try
            {
                string configFilePath;
                
                if (Directory.Exists(directoryOrFilePath) || (!File.Exists(directoryOrFilePath) && !directoryOrFilePath.EndsWith(".json", StringComparison.OrdinalIgnoreCase)))
                {
                    configFilePath = Path.Combine(directoryOrFilePath, "AccusizerDataCorrectionConfig.json");
                }
                else
                {
                    configFilePath = directoryOrFilePath;
                }

                return SaveAGCConfigToFile(configFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"儲存 AGC 設定檔到目錄失敗: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 儲存 AGC 設定到 JSON 檔案
        /// </summary>
        /// <param name="configFilePath">設定檔路徑</param>
        /// <returns>是否儲存成功</returns>
        public static bool SaveAGCConfigToFile(string configFilePath)
        {
            try
            {
                var configFile = new AGCCorrectionConfigFile
                {
                    Version = "1.0",
                    LastUpdated = DateTime.Now,
                    PartNumbers = GetAGCCorrectionConfigs()
                };

                string jsonContent = JsonConvert.SerializeObject(configFile, Formatting.Indented);
                
                // 確保目錄存在
                string directory = Path.GetDirectoryName(configFilePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllText(configFilePath, jsonContent);
                Console.WriteLine($"成功儲存 AGC 補正設定檔: {configFilePath}");
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"儲存 AGC 設定檔失敗: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 建立預設 AGC 設定檔
        /// </summary>
        /// <param name="filePath">檔案路徑</param>
        private static void CreateDefaultAGCConfigFile(string filePath)
        {
            try
            {
                var defaultConfig = GetDefaultAGCConfig();
                string jsonContent = JsonConvert.SerializeObject(defaultConfig, Formatting.Indented);
                
                // 確保目錄存在
                string directory = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllText(filePath, jsonContent);
                Console.WriteLine($"已建立預設 AGC 設定檔: {filePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"建立預設 AGC 設定檔失敗: {ex.Message}");
            }
        }

        /// <summary>
        /// 取得 AGC 補正設定
        /// </summary>
        /// <returns>AGC 補正設定字典</returns>
        private static Dictionary<string, AGCCorrectionSettings> GetAGCCorrectionConfigs()
        {
            if (_correctionConfigs == null)
            {
                _correctionConfigs = GetDefaultAGCConfig().PartNumbers;
            }
            return _correctionConfigs ?? new Dictionary<string, AGCCorrectionSettings>();
        }

        /// <summary>
        /// 對兩個檔案的 AGC 粒徑數據進行補正計算
        /// </summary>
        /// <param name="data1">第一個檔案的粒徑數據</param>
        /// <param name="data2">第二個檔案的粒徑數據</param>
        /// <param name="partNumber">料號</param>
        /// <returns>補正後的數據</returns>
        public static Dictionary<string, double> CorrectAGCParticleData(
            Dictionary<string, double> data1,
            Dictionary<string, double> data2,
            string partNumber)
        {
            var settings = GetAGCCorrectionSettings(partNumber);
            if (settings == null)
            {
                throw new ArgumentException($"未找到料號 {partNumber} 的 AGC 補正係數設定");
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

                    if (settings.Mode == AGCCorrectionMode.CorrectThenAverage)
                    {
                        // 模式1: 兩個檔案先進行補正運算，再算兩個檔案平均
                        double corrected1 = EvaluateAGCFormula(formulaExpression, value1, 0);
                        double corrected2 = EvaluateAGCFormula(formulaExpression, value2, 0);
                        correctedValue = (corrected1 + corrected2) / 2.0;
                    }
                    else
                    {
                        // 模式2: 兩個檔案先平均，再算補正運算
                        double average = (value1 + value2) / 2.0;
                        correctedValue = EvaluateAGCFormula(formulaExpression, 0, average);
                    }

                    result[paramName] = correctedValue;
                }
                else if (data2.ContainsKey(paramName))
                {
                    // 只有第二個檔案有數據
                    double value2 = data2[paramName];
                    double correctedValue;

                    if (settings.Mode == AGCCorrectionMode.CorrectThenAverage)
                    {
                        correctedValue = EvaluateAGCFormula(formulaExpression, value2, 0);
                    }
                    else
                    {
                        correctedValue = EvaluateAGCFormula(formulaExpression, 0, value2);
                    }

                    result[paramName] = correctedValue;
                }
                else if (data1.ContainsKey(paramName))
                {
                    // 只有第一個檔案有數據
                    double value1 = data1[paramName];
                    double correctedValue;

                    if (settings.Mode == AGCCorrectionMode.CorrectThenAverage)
                    {
                        correctedValue = EvaluateAGCFormula(formulaExpression, value1, 0);
                    }
                    else
                    {
                        correctedValue = EvaluateAGCFormula(formulaExpression, 0, value1);
                    }

                    result[paramName] = correctedValue;
                }
            }

            // 處理其他未定義補正的參數，直接平均兩個檔案的值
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
        /// 使用 DataTable.Compute 來評估 AGC 數學表達式
        /// </summary>
        /// <param name="formula">公式字串</param>
        /// <param name="value">原始值</param>
        /// <param name="average">平均值</param>
        /// <returns>計算結果</returns>
        private static double EvaluateAGCFormula(string formula, double value, double average)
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
                throw new InvalidOperationException($"AGC 公式 '{formula}' 計算失敗: {ex.Message}");
            }
        }

        /// <summary>
        /// 新增或更新料號的 AGC 補正設定
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <param name="settings">AGC 補正設定</param>
        public static void AddOrUpdateAGCCorrectionSettings(string partNumber, AGCCorrectionSettings settings)
        {
            var configs = GetAGCCorrectionConfigs();
            configs[partNumber] = settings;
        }

        /// <summary>
        /// 取得所有已設定的 AGC 料號清單
        /// </summary>
        /// <returns>料號清單</returns>
        public static List<string> GetSupportedAGCPartNumbers()
        {
            var configs = GetAGCCorrectionConfigs();
            return configs.Keys.ToList();
        }

        /// <summary>
        /// 檢查料號是否有 AGC 補正設定（支援模糊比對）
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <returns>是否有設定</returns>
        public static bool HasAGCCorrectionSettings(string partNumber)
        {
            var configs = GetAGCCorrectionConfigs();
            return configs.Keys.Any(key => partNumber.Contains(key));
        }

        /// <summary>
        /// 取得料號的 AGC 補正設定（支援模糊比對）
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <returns>AGC 補正設定</returns>
        public static AGCCorrectionSettings GetAGCCorrectionSettings(string partNumber)
        {
            var configs = GetAGCCorrectionConfigs();
            
            // 找到第一個 partNumber 包含的 key
            var matchingKey = configs.Keys.FirstOrDefault(key => partNumber.Contains(key));
            
            if (matchingKey != null)
            {
                return configs[matchingKey];
            }
            
            return null;
        }

          private static Dictionary<string, AGCCorrectionSettings> GetConfigs()
        {
            if (_correctionConfigs == null)
            {
                _correctionConfigs = GetDefaultAGCConfig().PartNumbers;
            }
            return _correctionConfigs;
        }
                /// <summary>
        /// 取得指定料號和參數的補正公式
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <param name="parameter">參數名稱 (如: "0.20-0.29")</param>
        /// <returns>補正公式字串，如果未找到則返回 null</returns>
        public static string GetCorrectionFormula(string partNumber, string parameter)
        {
            var configs = GetConfigs();
            var key = configs.Keys.FirstOrDefault(k => partNumber.Contains(k));
            if (key == null)
            {
                return null;
            }

            var settings = configs[key];
            return settings.Formulas.ContainsKey(parameter) ? settings.Formulas[parameter] : null;
        }

        /// <summary>
        /// 測試 AGC 公式是否有效
        /// </summary>
        /// <param name="formula">公式字串</param>
        /// <param name="testValue">測試值</param>
        /// <param name="testAverage">測試平均值</param>
        /// <returns>是否有效</returns>
        public static bool TestAGCFormula(string formula, double testValue = 1000.0, double testAverage = 1000.0)
        {
            try
            {
                EvaluateAGCFormula(formula, testValue, testAverage);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 重新載入 AGC 設定檔
        /// </summary>
        /// <param name="directoryOrFilePath">目錄路徑或檔案路徑</param>
        /// <returns>是否載入成功</returns>
        public static bool ReloadAGCConfig(string directoryOrFilePath)
        {
            _correctionConfigs = null;
            return LoadAGCConfigFromDirectory(directoryOrFilePath);
        }
    }
}