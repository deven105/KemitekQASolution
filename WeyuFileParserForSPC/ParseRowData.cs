using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCService
{
    /// <summary>
    /// 表示一行資料的解析結果。
    /// </summary>
    public class ParseRowData
    {
        /// <summary>
        /// 批號
        /// </summary>
        public string Lot { get; set; }
    
        /// <summary>
        /// 參數名稱。不需要包含初，中，後
        /// </summary>
        public string ParameterName { get; set; }

        /// <summary>
        /// 參數的數值，可能為空。
        /// </summary>
        public double? Value { get; set; }

        /// <summary>
        /// 數值的單位。
        /// </summary>
        public string Unit { get; set; }
        
        /// <summary>
        /// 取樣名稱(初,中,後)
        /// </summary>
        public string SampleName { get; set; }
        
        /// <summary>
        /// 解析結果的描述。
        /// 如果沒有異常，則為空。
        /// 如果有異常，則包含異常的描述。後續將不拋送SPC
        /// 例如每一筆資料可能的判定邏輯，請參考Excel說明之備註
        /// </summary>
        public string Result { get; set; }

        /// <summary>
        /// 來源資料集合，通常包含兩筆資料(N1和N2檔案)
        /// </summary>
        public List<SourceData> SourceDataList { get; set; } = new List<SourceData>();
    }

    /// <summary>
    /// 來源資料類別
    /// </summary>
    public class SourceData
    {
       
        /// <summary>
        /// 參數名稱。不需要包含初，中，後
        /// </summary>
        public string ParameterName { get; set; }

        /// <summary>
        /// 檔案中的原始值
        /// </summary>
        public double OriginalValue { get; set; }

        /// <summary>
        /// 對應的SPC檔案名稱
        /// </summary>
        public string SPCFileName { get; set; }
    }
}