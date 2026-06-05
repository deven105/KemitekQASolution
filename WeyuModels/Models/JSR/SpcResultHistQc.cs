using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// ZZ_JSR_SPC_RESULT_HIST_QC
    /// SPC 拋轉結果歷史紀錄 (QC)
    /// </summary>
    [Table("ZZ_JSR_SPC_RESULT_HIST_QC")]
    public partial class SpcResultHistQc : BaseModel
    {
        /// <summary>
        /// 拋轉歷史記錄 SID (主鍵)
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_RESULT_HIST_QC_SID")]
        public decimal SpcResultHistQcSid { get; set; }

        /// <summary>
        /// SPC 檔案名稱
        /// </summary>
        [Column("SPC_FILE_NAME")]
        public string SpcFileName { get; set; }

        /// <summary>
        /// 檔案類型 (單字母)
        /// </summary>
        [Column("FILE_TYPE")]
        public string FileType { get; set; }

        /// <summary>
        /// SPC 群組名稱
        /// </summary>
        [Column("SPC_GROUP_NAME")]
        public string SpcGroupName { get; set; }

        /// <summary>
        /// 管制項目名稱
        /// </summary>
        [Column("CTRL_NAME")]
        public string CtrlName { get; set; }

        /// <summary>
        /// SPC結果連結SID
        /// </summary>
        [Column("SPC_RESULT_LINK_SID")]
        public decimal? SpcResultLinkSid { get; set; }

        /// <summary>
        /// SPC API SN
        /// </summary>
        [Column("API_SN")]
        public string ApiSn { get; set; }

        /// <summary>
        /// 告警郵件
        /// </summary>
        [Column("ALARM_MAIL")]
        public string AlarmMail { get; set; }

        /// <summary>
        /// SPC 回傳結果
        /// </summary>
        [Column("SPC_RESULT")]
        public string SpcResult { get; set; }

        /// <summary>
        /// SPC 輸入錯誤
        /// </summary>
        [Column("SPC_INPUT_ERR")]
        public string SpcInputErr { get; set; }

        /// <summary>
        /// 告警編號
        /// </summary>
        [Column("ALARM_NO")]
        public string AlarmNo { get; set; }

        /// <summary>
        /// 錯誤ID
        /// </summary>
        [Column("ERR_ID")]
        public string ErrId { get; set; }

        /// <summary>
        /// 建立時間 (自動填入)
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }

        /// <summary>
        /// 錯誤代碼
        /// </summary>
        [Column("ERROR_CODE")]
        public string ErrorCode { get; set; }

        /// <summary>
        /// 錯誤訊息
        /// </summary>
        [Column("ERROR_MESSAGE")]
        public string ErrorMessage { get; set; }

        /// <summary>
        /// 產品別
        /// </summary>
        [Column("PN_CATEGORY_NO")]
        public string PnCategoryNo { get; set; }

        /// <summary>
        /// SPC功能項目
        /// </summary>
        [Column("SPC_FUNCTION_ITEM")]
        public string SpcFunctionItem { get; set; }

        /// <summary>
        /// SPC功能項目值
        /// </summary>
        [Column("SPC_FUNCTION_ITEM_VALUE")]
        public string SpcFunctionItemValue { get; set; }

        /// <summary>
        /// SPC功能描述
        /// </summary>
        [Column("SPC_FUNCTION_DESCRIPTION")]
        public string SpcFunctionDescription { get; set; }

        /// <summary>
        /// 工單號
        /// </summary>
        [Column("WO")]
        public string Wo { get; set; }

        /// <summary>
        /// 輸入值
        /// </summary>
        [Column("INPUT_DATA")]
        public string InputData { get; set; }

        /// <summary>
        /// 輸入時間
        /// </summary>
        [Column("INPUT_TIME")]
        public string InputTime { get; set; }
        [Column("ZZ_JSR_SPC_UPLOAD_INFO_SID")]
        public decimal JsrSpcUploadInfoSid { get; set; }

        /// <summary>
        /// 執行主機與程序資訊 (主機名稱/版本)
        /// </summary>
        [Column("PROCESS")]
        [MaxLength(100)]
        public string Process { get; set; }
    }
}
