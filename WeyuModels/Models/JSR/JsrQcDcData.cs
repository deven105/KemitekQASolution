using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// QC 收集資料 (DC Data)
    /// </summary>
    [Table("ZZ_JSR_QC_DC_DATA")]
    public partial class JsrQcDcData : BaseModel
    {
        [Key]
        [Column("DC_DATA_SID")]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public decimal DcDataSID { get; set; }

        /// <summary>
        /// IP位址
        /// </summary>
        [Column("IP_ADDRESS")]
        public string IpAddress { get; set; }

        /// <summary>
        /// 測量時間
        /// </summary>
        [Column("DC_TIME")]
        public string DcTime { get; set; }

        /// <summary>
        /// 批號
        /// </summary>
        [Column("BATCH")]
        public string Batch { get; set; }

        /// <summary>
        /// 測量參數
        /// </summary>
        [Column("PARAMETER")]
        public string Parameter { get; set; }

        /// <summary>
        /// 測量數值
        /// </summary>
        [Column("DC_VALUE")]
        public string DcValue { get; set; }

        /// <summary>
        /// 單位
        /// </summary>
        [Column("UNIT")]
        public string Unit { get; set; }

        /// <summary>
        /// 處理旗標
        /// </summary>
        [Column("PROCESS_FLAG")]
        public string ProcessFlag { get; set; }

        /// <summary>
        /// 設備名稱
        /// </summary>
        [Column("EQUIP_NAME")]
        public string EquipName { get; set; }

        /// <summary>
        /// 製程名稱
        /// </summary>
        [Column("PROCESS_NAME")]
        public string ProcessName { get; set; }

        /// <summary>
        /// 批次號 (Lot No.)
        /// </summary>
        [Column("LOT")]
        public string Lot { get; set; }
    }
}
