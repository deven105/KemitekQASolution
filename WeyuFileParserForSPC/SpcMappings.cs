using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCService
{
       public static class SpcMapping
    {
        /// <summary>
        /// SPC 變數對照表
        /// </summary>
        public static Dictionary<string, string> SpcMappingDic { get; private set; } = new Dictionary<string, string>();
    

        /// <summary>
        /// 嘗試從當前目錄下的 SPCMapping.json 載入 SPC 變數對照表
        /// </summary>
        public static bool LoadSpcMappingFromCurrentDirectory()
        {
            string jsonFilePath = Path.Combine(Directory.GetCurrentDirectory(), "SPCMapping.json");
            if (!File.Exists(jsonFilePath))
                return false;

            try
            {
                var json = File.ReadAllText(jsonFilePath);
                var loaded = JsonConvert.DeserializeObject<Dictionary<string, string>>(json);
                if (loaded != null)
                {
                    SpcMappingDic = loaded;
                    return true;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("讀取SPC變數對照表失敗: " + ex.Message);
            }

            return false;
        }
        static SpcMapping()
        {
            // 嘗試自動載入 SPCMapping.json
            LoadSpcMappingFromCurrentDirectory();
        }
    }

}
