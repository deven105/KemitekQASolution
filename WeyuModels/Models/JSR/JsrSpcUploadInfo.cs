using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using WeyuModels;

namespace WeyuCore_H5.Models
{
    /// <summary>
    /// SPC上傳主檔
    /// </summary>
    [LogTable("ZZ_JSR_SPC_UPLOAD_INFO_LOG")]
    [Table("ZZ_JSR_SPC_UPLOAD_INFO")]
    public partial class JsrSpcUploadInfo : BaseModel
    {
        [Key]
        [Column("ZZ_JSR_SPC_UPLOAD_INFO_SID")]
        public decimal JsrSpcUploadInfoSid { get; set; }

        [Column("DATA_LINK_SID")]
        public decimal DataLinkSid { get; set; }

        [Column("SPC_FILE_NAME")]
        public string SpcFileName { get; set; }

        [Column("SPC_GROUP_NAME")]
        public string SpcGroupName { get; set; }

        [Column("ZZ_PROD_TYPE")]
        public string ZzProdType { get; set; }

        [Column("PN_CATEGORY_NO")]
        public string PnCategoryNo { get; set; }

        [Column("PART_CATEGORY")]
        public string PartCategory { get; set; }

        [Column("JSR_SPC_SUMMARY_FLAG")]
        public string JsrSpcSummaryFlag { get; set; }

        [Column("IS_FORMULA")]
        public string IsFormula { get; set; }

        [Column("DATA_SOURCE_STRING_SPC")]
        public string DataSourceStringSpc { get; set; }

        [Column("WO_DATA_SOURCE")]
        public string WoDataSource { get; set; }

        [Column("ZZ_IS_MITUMANT")]
        public string ZzIsMitumant { get; set; }

        [Column("ZZ_MES_WO_SPC_MERGE_LOT")]
        public string ZzMesWoSpcMergeLot { get; set; }

        [Column("LOT")]
        public string Lot { get; set; }    // 👈 新增 LOT

        [Column("WO")]
        public string Wo { get; set; }     // 👈 新增 WO
        [Column("REPORT_TIME")]
        public DateTime? ReportTime { get; set; }

        [Column("REPORT_USER")]
        public string ReportUser { get; set; }

        [NotMapped]
        public List<JsrSpcUploadInfoItem> Items { get; set; } = new List<JsrSpcUploadInfoItem>();

    }
}
