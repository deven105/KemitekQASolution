using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;

namespace WeyuSPCService
{
    /// <summary>
    /// Nano 粒徑數據補正計算類別
    /// </summary>
    public static class AccusizerNanoDataCorrection
    {
        public enum NanoCorrectionMode
        {
            CorrectThenAverage,
            AverageThenCorrect
        }

        public class NanoCorrectionSettings
        {
            [JsonConverter(typeof(Newtonsoft.Json.Converters.StringEnumConverter))]
            public NanoCorrectionMode Mode { get; set; } = NanoCorrectionMode.AverageThenCorrect;
            public Dictionary<string, string> Formulas { get; set; } = new Dictionary<string, string>();
            public string Description { get; set; } = "";
        }

        public class NanoCorrectionConfigFile
        {
            public string Version { get; set; } = "1.0";
            public DateTime LastUpdated { get; set; } = DateTime.Now;
            public Dictionary<string, NanoCorrectionSettings> PartNumbers { get; set; } = new Dictionary<string, NanoCorrectionSettings>();
        }

        private static Dictionary<string, NanoCorrectionSettings> _configs;

        private static Dictionary<string, NanoCorrectionSettings> GetConfigs()
        {
            if (_configs == null)
            {
                _configs = GetDefaultConfig().PartNumbers;
            }
            return _configs;
        }

        private static NanoCorrectionConfigFile GetDefaultConfig()
        {
            return new NanoCorrectionConfigFile
            {
                PartNumbers = new Dictionary<string, NanoCorrectionSettings>
                {
                  
                     { "F-2.5", new NanoCorrectionSettings
                        {
                            Mode = NanoCorrectionMode.AverageThenCorrect,
                            Description = "F-2.5 nano particle correction",
                            Formulas = new Dictionary<string, string>
                            {
                                { "0.20~0.29", "AVERAGE * 700-49600000000" },
                                { "0.29~0.43", "AVERAGE * 700+31500000000" },
                                { "0.43~0.77", "AVERAGE * 700-1320000000" },
                                { "0.77~1.03", "AVERAGE * 700" },
                                { "1.03~18.93", "AVERAGE * 700" },

                            }
                        }
                    },
                    { "FP-2.5", new NanoCorrectionSettings
                        {
                            Mode = NanoCorrectionMode.AverageThenCorrect,
                            Description = "FP-2.5 nano particle correction",
                            Formulas = new Dictionary<string, string>
                            {
                                { "0.20~0.29", "AVERAGE * 700-33600000000" },
                                { "0.29~0.43", "AVERAGE * 700+30600000000" },
                                { "0.43~0.77", "AVERAGE * 700+60000000" },
                                { "0.77~1.03", "AVERAGE * 700" },
                                { "1.03~18.93", "AVERAGE * 700" },

                            }
                        }
                    },
                    { "FQ-2.5", new NanoCorrectionSettings
                        {
                            Mode = NanoCorrectionMode.AverageThenCorrect,
                            Description = "FQ-2.5 nano particle correction",
                            Formulas = new Dictionary<string, string>
                            {
                                { "0.20~0.29", "AVERAGE * 700-26200000000" },
                                { "0.29~0.43", "AVERAGE * 700+32900000000" },
                                { "0.43~0.77", "AVERAGE * 700-200000000" },
                                { "0.77~1.03", "AVERAGE * 700" },
                                { "1.03~18.93", "AVERAGE * 700" },

                            }
                        }
                    },
                    { "FM-2.5", new NanoCorrectionSettings
                        {
                            Mode = NanoCorrectionMode.AverageThenCorrect,
                            Description = "FM-2.5 nano particle correction",
                            Formulas = new Dictionary<string, string>
                            {
                                { "0.20~0.29", "AVERAGE * 700-39400000000" },
                                { "0.29~0.43", "AVERAGE * 700+34700000000" },
                                { "0.43~0.77", "AVERAGE * 700-820000000" },
                                { "0.77~1.03", "AVERAGE * 700" },
                                { "1.03~18.93", "AVERAGE * 700" },
                            }
                        }
                    },
                    { "5003-2.5", new NanoCorrectionSettings
                        {
                            Mode = NanoCorrectionMode.AverageThenCorrect,
                            Description = "5003-2.5 nano particle correction",
                            Formulas = new Dictionary<string, string>
                            {
                                { "0.20~0.29", "AVERAGE * 700-13000000000" },
                                { "0.29~0.43", "AVERAGE * 700+16200000000" },
                                { "0.43~0.77", "AVERAGE * 700+40000000" },
                                { "0.77~1.03", "AVERAGE * 700+700000" },
                                { "1.03~18.93", "AVERAGE * 700" },
                            }
                        }
                    }
                }
            };
        }

        public static bool LoadConfigFromDirectory(string directoryOrFilePath)
        {
            try
            {
                string configFilePath;
                if (File.Exists(directoryOrFilePath))
                {
                    configFilePath = directoryOrFilePath;
                }
                else
                {
                    configFilePath = Path.Combine(directoryOrFilePath, "AccusizerNanoDataCorrectionConfig.json");
                }

                if (!File.Exists(configFilePath))
                {
                    return false;
                }

                string json = File.ReadAllText(configFilePath);
                var config = JsonConvert.DeserializeObject<NanoCorrectionConfigFile>(json);
                if (config != null)
                {
                    _configs = config.PartNumbers ?? new Dictionary<string, NanoCorrectionSettings>();
                    return true;
                }
            }
            catch
            {
                // ignore and keep default
            }
            return false;
        }

        public static bool HasCorrectionSettings(string partNumber)
        {
            var configs = GetConfigs();
            return configs.Keys.Any(k => partNumber.Contains(k));
        }

        public static Dictionary<string, double> CorrectParticleData(Dictionary<string, double> data1, Dictionary<string, double> data2, string partNumber)
        {
            var configs = GetConfigs();
            var key = configs.Keys.FirstOrDefault(k => partNumber.Contains(k));
            if (key == null)
            {
                throw new ArgumentException($"未找到料號 {partNumber} 的 Nano 補正係數設定");
            }
            var settings = configs[key];

            var result = new Dictionary<string, double>();

            foreach (var formula in settings.Formulas)
            {
                string param = formula.Key;
                string expr = formula.Value;
                if (data1.ContainsKey(param) && data2.ContainsKey(param))
                {
                    double v1 = data1[param];
                    double v2 = data2[param];
                    double corrected;
                    if (settings.Mode == NanoCorrectionMode.CorrectThenAverage)
                    {
                        double c1 = EvaluateFormula(expr, v1, 0);
                        double c2 = EvaluateFormula(expr, v2, 0);
                        corrected = (c1 + c2) / 2.0;
                    }
                    else
                    {
                        double avg = (v1 + v2) / 2.0;
                        corrected = EvaluateFormula(expr, 0, avg);
                    }
                    result[param] = corrected;
                }
                else if (data2.ContainsKey(param))
                {
                    double v2 = data2[param];
                    double corrected = settings.Mode == NanoCorrectionMode.CorrectThenAverage ? EvaluateFormula(expr, v2, 0) : EvaluateFormula(expr, 0, v2);
                    result[param] = corrected;
                }
                else if (data1.ContainsKey(param))
                {
                    double v1 = data1[param];
                    double corrected = settings.Mode == NanoCorrectionMode.CorrectThenAverage ? EvaluateFormula(expr, v1, 0) : EvaluateFormula(expr, 0, v1);
                    result[param] = corrected;
                }
            }

            var allParams = data1.Keys.Union(data2.Keys);
            foreach (var param in allParams)
            {
                if (!result.ContainsKey(param))
                {
                    if (data1.ContainsKey(param) && data2.ContainsKey(param))
                    {
                        result[param] = (data1[param] + data2[param]) / 2.0;
                    }
                    else if (data2.ContainsKey(param))
                    {
                        result[param] = data2[param];
                    }
                    else if (data1.ContainsKey(param))
                    {
                        result[param] = data1[param];
                    }
                }
            }

            return result;
        }

        private static double EvaluateFormula(string formula, double value, double average)
        {
            string expression = formula
                .Replace("VALUE", value.ToString("F10", System.Globalization.CultureInfo.InvariantCulture))
                .Replace("AVERAGE", average.ToString("F10", System.Globalization.CultureInfo.InvariantCulture));
            DataTable table = new DataTable();
            var result = table.Compute(expression, null);
            return Convert.ToDouble(result);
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
        /// 取得指定料號的所有補正公式
        /// </summary>
        /// <param name="partNumber">料號</param>
        /// <returns>補正公式字典，如果未找到則返回空字典</returns>
        public static Dictionary<string, string> GetCorrectionFormulas(string partNumber)
        {
            var configs = GetConfigs();
            var key = configs.Keys.FirstOrDefault(k => partNumber.Contains(k));
            if (key == null)
            {
                return new Dictionary<string, string>();
            }

            var settings = configs[key];
            return new Dictionary<string, string>(settings.Formulas);
        }
    }
}
