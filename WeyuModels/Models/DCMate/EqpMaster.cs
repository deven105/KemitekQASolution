using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.DCMate
{
    /// <summary>
    /// 機台主檔
    /// </summary>
    [Table("EQP_MASTER")]
    public partial class EqpMaster : BaseModel
    {
        /// <summary>機台SID</summary>
        [Key]
        [Column("EQP_SID")]
        public decimal EqpSid { get; set; }

        /// <summary>機台編號</summary>
        [Column("EQP_NO")]
        public string EqpNo { get; set; }

        /// <summary>機台名稱</summary>
        [Column("EQP_NAME")]
        public string EqpName { get; set; }

        /// <summary>機台規格</summary>
        [Column("EQP_SPEC")]
        public string EqpSpec { get; set; }

        /// <summary>機台供應商</summary>
        [Column("EQP_VENDER")]
        public string EqpVender { get; set; }

        /// <summary>最大同時生產數量</summary>
        [Column("MAX_USE_COUNT")]
        public decimal? MaxUseCount { get; set; }

        /// <summary>目前生產數量</summary>
        [Column("CUR_USE_COUNT")]
        public decimal? CurUseCount { get; set; }

        /// <summary>目前工單</summary>
        [Column("CUR_WO")]
        public string CurWo { get; set; }

        /// <summary>目前模具編號</summary>
        [Column("CUR_MOLD_NO")]
        public string CurMoldNo { get; set; }

        /// <summary>機台類型</summary>
        [Column("EQP_TYPE")]
        public string EqpType { get; set; }

        /// <summary>機台狀態SID</summary>
        [Column("STATUS_SID")]
        public decimal? StatusSid { get; set; }

        /// <summary>機台狀態</summary>
        [Column("STATUS")]
        public string Status { get; set; }

        /// <summary>修改機台狀態時間</summary>
        [Column("EDIT_STATUS_TIME")]
        public DateTime? EditStatusTime { get; set; }

        /// <summary>機況變更時間</summary>
        [Column("STATUS_CHANGE_TIME")]
        public DateTime? StatusChangeTime { get; set; }

        /// <summary>機況變更計算時間</summary>
        [Column("STATUS_CALCD_TIME")]
        public DateTime? StatusCalcdTime { get; set; }

        /// <summary>預設標準機台每天開機時間</summary>
        [Column("DEFAULT_STANDARD_EQP_TIME")]
        public decimal? DefaultStandardEqpTime { get; set; }

        /// <summary>預設標準機台每天操作時間</summary>
        [Column("DEFAULT_STANDARD_USER_TIME")]
        public decimal? DefaultStandardUserTime { get; set; }

        /// <summary>預設機台稼動率</summary>
        [Column("DEFAULT_UTILIZATION")]
        public decimal? DefaultUtilization { get; set; }

        /// <summary>機台線別</summary>
        [Column("EQP_LINE_NO")]
        public string EqpLineNo { get; set; }

        /// <summary>機台類別代碼</summary>
        [Column("EQP_TYPE_NO")]
        public string EqpTypeNo { get; set; }

        /// <summary>機台屬性1</summary>
        [Column("EQP_ATTR01")]
        public string EqpAttr01 { get; set; }

        /// <summary>機台屬性2</summary>
        [Column("EQP_ATTR02")]
        public string EqpAttr02 { get; set; }

        /// <summary>機台屬性3</summary>
        [Column("EQP_ATTR03")]
        public string EqpAttr03 { get; set; }

        /// <summary>機台屬性4</summary>
        [Column("EQP_ATTR04")]
        public string EqpAttr04 { get; set; }

        /// <summary>機台屬性5</summary>
        [Column("EQP_ATTR05")]
        public string EqpAttr05 { get; set; }

        /// <summary>啟用狀態</summary>
        [Column("ENABLE_FLAG")]
        public string EnableFlag { get; set; }

        /// <summary>建立資料帳號</summary>
        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        /// <summary>建立資料時間</summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }

        /// <summary>修改資料帳號</summary>
        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        /// <summary>修改資料時間</summary>
        [Column("EDIT_TIME")]
        public DateTime? EditTime { get; set; }

        /// <summary>目前生產批號</summary>
        [Column("CURRENT_LOT")]
        public string CurrentLot { get; set; }

        /// <summary>子狀態</summary>
        [Column("DETAIL_STATUS")]
        public string DetailStatus { get; set; }

        /// <summary>自動計算稼動率</summary>
        [Column("AUTO_UTILIZATION_FLAG")]
        public string AutoUtilizationFlag { get; set; }

        /// <summary>廠區</summary>
        [Column("FAB")]
        public string Fab { get; set; }

        /// <summary>機台屬性6 ~ 16</summary>
        [Column("EQP_ATTR06")]
        public string EqpAttr06 { get; set; }

        [Column("EQP_ATTR07")]
        public string EqpAttr07 { get; set; }

        [Column("EQP_ATTR08")]
        public string EqpAttr08 { get; set; }

        [Column("EQP_ATTR09")]
        public string EqpAttr09 { get; set; }

        [Column("EQP_ATTR10")]
        public string EqpAttr10 { get; set; }

        [Column("EQP_ATTR11")]
        public string EqpAttr11 { get; set; }

        [Column("EQP_ATTR12")]
        public string EqpAttr12 { get; set; }

        [Column("EQP_ATTR13")]
        public string EqpAttr13 { get; set; }

        [Column("EQP_ATTR14")]
        public string EqpAttr14 { get; set; }

        [Column("EQP_ATTR15")]
        public string EqpAttr15 { get; set; }

        [Column("EQP_ATTR16")]
        public string EqpAttr16 { get; set; }

        /// <summary>目前投入原材料</summary>
        [Column("CUR_MATERIAL")]
        public string CurMaterial { get; set; }

        /// <summary>機台IP位址</summary>
        [Column("IP")]
        public string Ip { get; set; }

        /// <summary>預約批號</summary>
        [Column("BOOKING_LOT")]
        public string BookingLot { get; set; }

        /// <summary>預約時間</summary>
        [Column("BOOKING_TIME")]
        public DateTime? BookingTime { get; set; }
    }
}
