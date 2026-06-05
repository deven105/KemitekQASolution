using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models
{
    /// <summary>
    /// SPC 檔案控制資訊
    /// </summary>
    [Table("ZZ_JSR_SPC_FILENAME_CTRL_INFO")]
    public partial class SpcFileCtrlInfo : BaseModel
    {
        /// <summary>
        /// SPC檔案控制資訊 SID (主鍵)
        /// </summary>
        [Key]
        [Column("ZZ_JSR_SPC_FILENAME_CTRL_INFO_SID")]
        public decimal SpcFilenameCtrlInfoSid { get; set; }

        /// <summary>
        /// SPC 檔案名稱
        /// </summary>
        [Column("SPC_FILE_NAME")]
        public string SpcFileName { get; set; }

        /// <summary>
        /// 檔案種類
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
        /// 下限 (LSL)
        /// </summary>
        [Column("CTRL_LSL")]
        public string CtrlLsl { get; set; }

        /// <summary>
        /// 目標 (SPEC)
        /// </summary>
        [Column("CTRL_SPEC")]
        public string CtrlSpec { get; set; }

        /// <summary>
        /// 上限 (USL)
        /// </summary>
        [Column("CTRL_USL")]
        public string CtrlUsl { get; set; }

        /// <summary>
        /// 抽樣數
        /// </summary>
        [Column("CTRL_SAMPLE")]
        public short? CtrlSample { get; set; }

        /// <summary>
        /// 單位
        /// </summary>
        [Column("CTRL_UNIT")]
        public string CtrlUnit { get; set; }

        /// <summary>
        /// 計算點
        /// </summary>
        [Column("CTRL_POINT")]
        public string CtrlPoint { get; set; }

        /// <summary>
        /// 上限警戒值 (UWL)
        /// </summary>
        [Column("CTRL_UWL")]
        public string CtrlUwl { get; set; }

        /// <summary>
        /// 下限警戒值 (LWL)
        /// </summary>
        [Column("CTRL_LWL")]
        public string CtrlLwl { get; set; }

        /// <summary>
        /// 計算公式上限
        /// </summary>
        [Column("CTRL_CAUL")]
        public string CtrlCaul { get; set; }

        /// <summary>
        /// 控制上限
        /// </summary>
        [Column("CTRL_CPLL")]
        public string CtrlCpll { get; set; }

        /// <summary>
        /// 製程能力指標 (CPK) 下限
        /// </summary>
        [Column("CTRL_CPKLL")]
        public string CtrlCpkll { get; set; }

        /// <summary>
        /// 是否公式欄位 (0/1)
        /// </summary>
        [Column("IS_FORMULA")]
        public string IsFormula { get; set; }

        /// <summary>
        /// SPC 功能項目
        /// </summary>
        [Column("SPC_FUNCTION_ITEM")]
        public string SpcFunctionItem { get; set; }

        /// <summary>
        /// SPC 功能說明
        /// </summary>
        [Column("SPC_FUNCTION_DESCRIPTION")]
        public string SpcFunctionDescription { get; set; }

        /// <summary>
        /// 說明
        /// </summary>
        [Column("DESCRIPTION")]
        public string Description { get; set; }

        /// <summary>
        /// 啟用旗標
        /// </summary>
        [Column("ENABLE_FLAG")]
        public string EnableFlag { get; set; }

        /// <summary>
        /// 建立人員
        /// </summary>
        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        /// <summary>
        /// 建立時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }

        /// <summary>
        /// 修改人員
        /// </summary>
        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        /// <summary>
        /// 修改時間
        /// </summary>
        [Column("EDIT_TIME")]
        public DateTime? EditTime { get; set; }

        /// <summary>
        /// 同步人員
        /// </summary>
        [Column("SYNC_USER")]
        public string SyncUser { get; set; }

        /// <summary>
        /// 同步時間
        /// </summary>
        [Column("SYNC_TIME")]
        public DateTime? SyncTime { get; set; }

        /// <summary>
        /// 輸入模式
        /// </summary>
        [Column("INPUT_MODE")]
        public string InputMode { get; set; }

        /// <summary>
        /// 總工時旗標
        /// </summary>
        [Column("ZZ_TOTAL_OPER_HR_FLAG")]
        public string TotalOperHrFlag { get; set; }

        /// <summary>
        /// 項次工時旗標
        /// </summary>
        [Column("ZZ_TOTAL_OPER_SEQ_HR")]
        public string TotalOperSeqHr { get; set; }

        /// <summary>
        /// 資料來源字串
        /// </summary>
        [Column("DATA_SOURCE_STRING")]
        public string DataSourceString { get; set; }

        /// <summary>
        /// 製程編號
        /// </summary>
        [Column("OPERATION_CODE")]
        public string OperationCode { get; set; }

        /// <summary>
        /// 預設值
        /// </summary>
        [Column("ZZ_DC_ITEM_DEFAULT_VALUE")]
        public string DcItemDefaultValue { get; set; }

        /// <summary>
        /// SPC資料來源字串
        /// </summary>
        [Column("DATA_SOURCE_STRING_SPC")]
        public string DataSourceStringSpc { get; set; }

        /// <summary>
        /// 是否拋轉SPC
        /// </summary>
        [Column("THROW_SPC")]
        public string ThrowSpc { get; set; }

        /// <summary>
        /// 資料群組
        /// </summary>
        [Column("ZZ_MATERIAL_DATA_GROUP")]
        public string MaterialDataGroup { get; set; }

        /// <summary>
        /// 資料功能
        /// </summary>
        [Column("ZZ_MATERIAL_DATA_FUNCTION")]
        public string MaterialDataFunction { get; set; }

        /// <summary>
        /// QC公式旗標
        /// </summary>
        [Column("ZZ_QC_FORMULA_FLAG")]
        public string QcFormulaFlag { get; set; }

        /// <summary>
        /// 設備名稱
        /// </summary>
        [Column("EQP_NAME")]
        public string EqpName { get; set; }

        /// <summary>
        /// 小數點精度
        /// </summary>
        [Column("DECIMAL_PRECISION")]
        public int? DecimalPrecision { get; set; }

        /// <summary>
        /// 計算公式
        /// </summary>
        [Column("FORMULA")]
        public string Formula { get; set; }

        /// <summary>
        /// 樣本大小
        /// </summary>
        [Column("SAMPLE_SIZE")]
        public int? SampleSize { get; set; }
    }
}
