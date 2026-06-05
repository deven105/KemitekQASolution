using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC OOC（Out of Control）結果歷史紀錄
    /// </summary>
    [Table("ZZ_JSR_SPC_RESULT_HIST_OOC")]
    public partial class SpcResultHistOoc : BaseModel
    {
        /// <summary>
        /// 主鍵
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_RESULT_HIST_OOC_SID")]
        public decimal SpcResultHistOocSid { get; set; }

        /// <summary>
        /// 管制項目
        /// </summary>
        [Column("CTRL_NAME")]
        public string CtrlName { get; set; }

        /// <summary>
        /// 結果連結 SID
        /// </summary>
        [Column("SPC_RESULT_LINK_SID")]
        public decimal SpcResultLinkSid { get; set; }

        /// <summary>
        /// ooc_upper上圖違反規則/ooc_lower下圖違反規則
        /// </summary>
        [Column("OOC_TYPE")]
        public string OocType { get; set; }

        /// <summary>
        /// 違反檢定規則的日期時間
        /// </summary>
        [Column("OOC_TIME")]
        public string OocTime { get; set; }

        /// <summary>
        /// 違反第幾條檢定規則
        /// </summary>
        [Column("RULE_NO")]
        public string RuleNo { get; set; }

        /// <summary>
        /// 違反檢定規則之說明
        /// </summary>
        [Column("RULE_MSG")]
        public string RuleMsg { get; set; }

        /// <summary>
        /// 建立時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }
    }
}
