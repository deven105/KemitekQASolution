using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// 料號分類設定檔
    /// </summary>
    [Table("ZZ_JSR_PARTNO_CATEGORY_SETUP")]
    public partial class PartNoCategorySetup : BaseModel
    {
        /// <summary>
        /// 關連SID (主鍵)
        /// </summary>
        [Key]
        [Column("ZZ_BAS_PARTNO_CATEGORY_SETUP_SID")]
        public decimal PartNoCategorySetupSid { get; set; }

        /// <summary>
        /// 料號編號
        /// </summary>
        [Column("PART_NO")]
        public string PartNo { get; set; }

        /// <summary>
        /// 產品別
        /// </summary>
        [Column("PN_CATEGORY_NO")]
        public string PnCategoryNo { get; set; }

        /// <summary>
        /// 填充口代號
        /// </summary>
        [Column("ZZ_TA_SFB06")]
        public string FillPortCode { get; set; } = "NA";

        /// <summary>
        /// (單桶的) 磅秤
        /// </summary>
        [Column("SCALE_NO_LEFT")]
        public string ScaleNoLeft { get; set; }

        /// <summary>
        /// (雙桶的) 磅秤
        /// </summary>
        [Column("SCALE_NO_RIGHT")]
        public string ScaleNoRight { get; set; }

        /// <summary>
        /// 說明
        /// </summary>
        [Column("DESCRIPTION")]
        public string Description { get; set; }

        /// <summary>
        /// 建立資料帳號
        /// </summary>
        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        /// <summary>
        /// 建立資料時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }

        /// <summary>
        /// 修改資料帳號
        /// </summary>
        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        /// <summary>
        /// 修改資料時間
        /// </summary>
        [Column("EDIT_TIME")]
        public DateTime? EditTime { get; set; }
    }
}
