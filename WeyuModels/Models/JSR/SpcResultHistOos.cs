using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC OOS（Out of Spec）結果歷史紀錄
    /// </summary>
    [Table("ZZ_JSR_SPC_RESULT_HIST_OOS")]
    public partial class SpcResultHistOos : BaseModel
    {
        /// <summary>
        /// 主鍵
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_RESULT_HIST_OOS_SID")]
        public decimal SpcResultHistOosSid { get; set; }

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
        /// 本次輸入第幾個數據超規
        /// </summary>
        [Column("OOS_NO")]
        public string OosNo { get; set; }

        /// <summary>
        /// 超規數據的值
        /// </summary>
        [Column("OOS_DATA")]
        public string OosData { get; set; }

        /// <summary>
        /// 超規數據的日期時間
        /// </summary>
        [Column("OOS_TIME")]
        public string OosTime { get; set; }

        /// <summary>
        /// 建立時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }
    }
}
