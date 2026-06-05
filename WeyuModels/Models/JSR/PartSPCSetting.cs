using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;

namespace WeyuCore_H5.Models.JSR
{
    // Enum 名稱採用 .NET 慣例 PascalCase（縮寫首字母大寫，其餘小寫）
    [JsonConverter(typeof(StringEnumConverter))] 
    public enum SpcType
    {
        Normal,
        Metal,
        HPLC,
        Adj,
        Fill,
        Raw

    }

    public class PartSpcItem
    {
        public string PartCategory { get; set; } = "";
        public string SPCGroup { get; set; } = "";
        public string SPCFile { get; set; } = "";

        // JSON 欄位仍為 "SPCType"
        [JsonProperty("SPCType")]
        public SpcType SPCType { get; set; } = SpcType.Normal;
    }

    /// <summary>
    /// 於 static constructor 從 AppDomain.BaseDirectory 載入 PartSPCSetting.json
    /// </summary>
    public static class PartSPCSetting
    {
        public static IReadOnlyList<PartSpcItem> Items { get; private set; } = Array.Empty<PartSpcItem>();
        public static string LoadedPath { get; private set; } = "";

        static PartSPCSetting()
        {
            var baseDir = AppDomain.CurrentDomain.BaseDirectory;
            var path = Path.Combine(baseDir, "PartSPCSetting.json");
            LoadedPath = path;

            if (!File.Exists(path))
            {
                Items = Array.Empty<PartSpcItem>();
                return;
            }

            var json = File.ReadAllText(path, Encoding.UTF8);
            Items = JsonConvert.DeserializeObject<List<PartSpcItem>>(json) ?? new List<PartSpcItem>();
        }

        /// <summary>依 PartCategory 與 SpcType 查找（不分大小寫、完全比對）。</summary>
        public static PartSpcItem Find(string partCategory, SpcType spcType) =>
            Items.FirstOrDefault(i =>
                string.Equals(i.PartCategory, partCategory, StringComparison.OrdinalIgnoreCase) &&
                i.SPCType == spcType);
        public static PartSpcItem Find(string partCategory, SpcType spcType,string spcFile) =>
          Items.FirstOrDefault(i =>
              string.Equals(i.PartCategory, partCategory, StringComparison.OrdinalIgnoreCase) &&
              i.SPCType == spcType && i.SPCFile == spcFile);
        /// <summary>取得同一 PartCategory 的所有類型（Normal/Metal/HPLC）。</summary>
        public static IEnumerable<PartSpcItem> GetAll(string partCategory) =>
            Items.Where(i => string.Equals(i.PartCategory, partCategory, StringComparison.OrdinalIgnoreCase));
    }
}
