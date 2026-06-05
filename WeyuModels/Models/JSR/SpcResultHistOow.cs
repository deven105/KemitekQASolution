using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC OOW（Out of Warning）結果歷史紀錄
    /// </summary>
    [Table("ZZ_JSR_SPC_RESULT_HIST_OOW")]
    public partial class SpcResultHistOow : BaseModel
    {
        /// <summary>
        /// 主鍵
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_RESULT_HIST_OOW_SID")]
        public decimal SpcResultHistOowSid { get; set; }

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
        /// 本次輸入第幾個數據超過警告界限
        /// </summary>
        [Column("OOW_NO")]
        public string OowNo { get; set; }

        /// <summary>
        /// 超過警告界限數據的值
        /// </summary>
        [Column("OOW_DATA")]
        public string OowData { get; set; }

        /// <summary>
        /// 超過警告界限數據的日期時間
        /// </summary>
        [Column("OOW_TIME")]
        public string OowTime { get; set; }

        /// <summary>
        /// 建立時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }
    }
}
