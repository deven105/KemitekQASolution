using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using WeyuModels;

namespace WeyuCore_H5.Models
{
    /// <summary>
    /// SPC上傳明細
    /// 此類別對應資料表 ZZ_JSR_SPC_UPLOAD_INFO_ITEMS，
    /// 用於儲存每一筆SPC資料上傳的詳細資訊。
    /// 包含資料連結、項目名稱與值、批號(LOT)、工單(WO)、
    /// 上報時間與人員、設備名稱、合規狀態、備註、公式、
    /// 彙總標記與傳送SPC時間等欄位。
    /// </summary>
    [LogTable("ZZ_JSR_SPC_UPLOAD_INFO_ITEMS_LOG")]
    [Table("ZZ_JSR_SPC_UPLOAD_INFO_ITEMS")]
    public partial class JsrSpcUploadInfoItem : BaseModel
    {
        /// <summary>
        /// 主鍵，SPC上傳明細SID
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_UPLOAD_INFO_ITEMS_SID")]
        public decimal JsrSpcUploadInfoItemSid { get; set; }

        /// <summary>
        /// SPC上傳主檔SID
        /// </summary>
        [Column("ZZ_JSR_SPC_UPLOAD_INFO_SID")]
        public decimal JsrSpcUploadInfoSid { get; set; }

        /// <summary>
        /// 資料連結SID
        /// </summary>
        [Column("DATA_LINK_SID")]
        public decimal DataLinkSid { get; set; }

        /// <summary>
        /// 主鍵，資料收集項目名稱
        /// </summary>
        [Key]
        [Column("DC_ITEM_NAME")]
        public string DcItemName { get; set; }

        /// <summary>
        /// 資料收集項目值
        /// </summary>
        [Column("DC_ITEM_VALUE")]
        public string DcItemValue { get; set; }
        /// <summary>
        /// 資料收集項目值
        /// </summary>
        [Column("SPC_ITEM_VALUE")]
        public string SpcItemValue { get; set; }

        /// <summary>
        /// 批號
        /// </summary>
        [Column("LOT")]
        public string Lot { get; set; }

        /// <summary>
        /// 工單
        /// </summary>
        [Column("WO")]
        public string Wo { get; set; }

        /// <summary>
        /// 上報時間
        /// </summary>
        [Column("REPORT_TIME")]
        public DateTime? ReportTime { get; set; }

        /// <summary>
        /// 上報人員
        /// </summary>
        [Column("REPORT_USER")]
        public string ReportUser { get; set; }

        /// <summary>
        /// 設備名稱
        /// </summary>
        [Column("EQUIP_NAME")]
        public string EquipName { get; set; }

        /// <summary>
        /// 是否合規
        /// </summary>
        [Column("VALID")]
        public bool Valid { get; set; }

        /// <summary>
        /// 驗證註記
        /// </summary>
        [Column("NOTES")]
        public string Notes { get; set; }

        /// <summary>
        /// 儲存欄位公式或運算邏輯
        /// </summary>
        [Column("FORMULA")]
        public string Formula { get; set; }

        /// <summary>
        /// SPC彙總標記
        /// </summary>
        [Column("JSR_SPC_SUMMARY_FLAG")]
        public string JsrSpcSummaryFlag { get; set; }

        /// <summary>
        /// 傳送SPC時間
        /// </summary>
        [Column("SEND_SPC_TIME")]
        public DateTime? SendSPCTime { get; set; }
    }
}
