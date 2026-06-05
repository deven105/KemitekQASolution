using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace WeyuSPCService
{
    /// <summary>
    /// Zeta mV data correction helper.
    /// </summary>
    public static class ZetaDataCorrection
    {
        private const string ConfigFileName = "ZetaDataCorrectionConfig.json";
        private static Dictionary<string, double> _offsetConfigs = null;

        public class ZetaCorrectionConfigFile
        {
            public string Version { get; set; } = "1.0";
            public DateTime LastUpdated { get; set; } = DateTime.Now;
            public Dictionary<string, double> Offsets { get; set; } = new Dictionary<string, double>();
        }

        private static Dictionary<string, double> GetOffsetConfigs()
        {
            if (_offsetConfigs == null)
            {
                _offsetConfigs = GetDefaultConfig().Offsets;
            }
            return _offsetConfigs;
        }

        private static ZetaCorrectionConfigFile GetDefaultConfig()
        {
            return new ZetaCorrectionConfigFile
            {
                Version = "1.0",
                LastUpdated = DateTime.Now,
                Offsets = new Dictionary<string, double>
                {
                    { "333F-", -0.2 },
                    { "333FQ-", -0.2 },
                    { "333FP-", -0.2 },
                    { "5003", -0.2 },
                    { "4100", 3 }
                }
            };
        }

        /// <summary>
        /// Load correction config from directory or parent directories.
        /// </summary>
        public static bool LoadConfigFromDirectory(string directoryOrFilePath)
        {
            try
            {
                string directory = directoryOrFilePath;
                if (File.Exists(directoryOrFilePath))
                {
                    directory = Path.GetDirectoryName(directoryOrFilePath);
                }

                while (!string.IsNullOrEmpty(directory))
                {
                    string configPath = Path.Combine(directory, ConfigFileName);
                    if (File.Exists(configPath))
                    {
                        string json = File.ReadAllText(configPath);
                        var config = JsonConvert.DeserializeObject<ZetaCorrectionConfigFile>(json);
                        _offsetConfigs = config?.Offsets ?? GetDefaultConfig().Offsets;
                        return true;
                    }

                    directory = Directory.GetParent(directory)?.FullName;
                }
            }
            catch
            {
                // ignore errors and fall back to default
            }

            _offsetConfigs = GetDefaultConfig().Offsets;
            return false;
        }

        /// <summary>
        /// Check if correction rules are available for the given product category.
        /// </summary>
        public static bool HasCorrectionSettings(string productCategory)
        {
            var configs = GetOffsetConfigs();
            return configs.Keys.Any(key => productCategory.IndexOf(key, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        /// <summary>
        /// Apply correction to the average mV value based on product category.
        /// </summary>
        public static double ApplyCorrection(double average, string productCategory)
        {
            var configs = GetOffsetConfigs();
            foreach (var kv in configs)
            {
                if (productCategory.IndexOf(kv.Key, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return Math.Round(average + kv.Value, 2, MidpointRounding.AwayFromZero);
                }
            }
            return Math.Round(average, 2, MidpointRounding.AwayFromZero);
        }

        /// <summary>
        /// Get the correction formula for the specified part number.
        /// </summary>
        /// <param name="partNumber">Part number to get the correction formula for</param>
        /// <returns>Correction formula string, or null if no correction is found</returns>
        public static string GetCorrectionFormula(string partNumber)
        {
            var configs = GetOffsetConfigs();
            foreach (var kv in configs)
            {
                if (partNumber.IndexOf(kv.Key, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    double offset = kv.Value;
                    if (offset > 0)
                    {
                        return $"AVERAGE + {offset}";
                    }
                    else if (offset < 0)
                    {
                        return $"AVERAGE - {Math.Abs(offset)}";
                    }
                    else
                    {
                        return "AVERAGE";
                    }
                }
            }
            return null;
        }
    }
}
