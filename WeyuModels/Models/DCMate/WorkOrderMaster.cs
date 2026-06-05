using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.DCMate
{
    /// <summary>
    /// 工單主檔的表格名稱
    /// </summary>
    [Table("WOR_MASTER")]
    public partial class WorkOrderMaster : BaseModel
    {
        /// <summary>
        /// 工單SID (主鍵)
        /// </summary>
        [Key]
        [Column("WO_SID")]
        public decimal WoSid { get; set; }

        /// <summary>
        /// 工單編號
        /// </summary>
        [Column("WO")]
        public string Wo { get; set; } = string.Empty;

        /// <summary>
        /// 訂單編號
        /// </summary>
        [Column("SO")]
        public string So { get; set; }

        /// <summary>
        /// 訂單項目
        /// </summary>
        [Column("SO_ITEM")]
        public string SoItem { get; set; }

        /// <summary>
        /// 採購單編號
        /// </summary>
        [Column("PO")]
        public string Po { get; set; }

        /// <summary>
        /// 工單類型 (預設 Normal)
        /// </summary>
        [Column("WO_TYPE")]
        public string WoType { get; set; } = "Normal";

        /// <summary>
        /// ERP工單類型
        /// </summary>
        [Column("ERP_WO_TYPE")]
        public string ErpWoType { get; set; }

        /// <summary>
        /// 上階母工單
        /// </summary>
        [Column("MASTER_WO")]
        public string MasterWo { get; set; }

        /// <summary>
        /// 初始工單
        /// </summary>
        [Column("FIRST_MASTER_WO")]
        public string FirstMasterWo { get; set; }

        /// <summary>
        /// 工單狀態
        /// </summary>
        [Column("STATUS")]
        public string Status { get; set; }

        /// <summary>
        /// ERP工單狀態
        /// </summary>
        [Column("ERP_STATUS")]
        public string ErpStatus { get; set; }

        /// <summary>
        /// ERP工單數量 (預設 0)
        /// </summary>
        [Column("ERP_QTY")]
        public decimal ErpQty { get; set; } = 0;

        /// <summary>
        /// ERP發放數量
        /// </summary>
        [Column("ERP_RELEASE_QTY")]
        public decimal ErpReleaseQty { get; set; } = 0;

        /// <summary>
        /// ERP完工數量
        /// </summary>
        [Column("ERP_FINISH_QTY")]
        public decimal ErpFinishQty { get; set; } = 0;

        /// <summary>
        /// ERP重工數量
        /// </summary>
        [Column("ERP_REWORK_QTY")]
        public decimal ErpReworkQty { get; set; } = 0;

        /// <summary>
        /// ERP報廢數量
        /// </summary>
        [Column("ERP_SCRAP_QTY")]
        public decimal ErpScrapQty { get; set; } = 0;

        /// <summary>
        /// 工單數量
        /// </summary>
        [Column("QUANTITY")]
        public decimal Quantity { get; set; }

        /// <summary>
        /// 單位
        /// </summary>
        [Column("UNIT")]
        public string Unit { get; set; }

        /// <summary>
        /// 未發放投產數量
        /// </summary>
        [Column("UNRELEASE_QTY")]
        public decimal UnreleaseQty { get; set; } = 0;

        /// <summary>
        /// 發放投產數量
        /// </summary>
        [Column("RELEASE_QTY")]
        public decimal ReleaseQty { get; set; } = 0;

        /// <summary>
        /// 生產批預設數量
        /// </summary>
        [Column("LOT_SIZE")]
        public decimal LotSize { get; set; } = 0;

        /// <summary>
        /// 成品料號
        /// </summary>
        [Column("PART_NO")]
        public string PartNo { get; set; }

        /// <summary>
        /// ERP計畫投產日
        /// </summary>
        [Column("ERP_SCHEDULE_RELEASE_DATE")]
        public DateTime ErpScheduleReleaseDate { get; set; }

        /// <summary>
        /// ERP計畫完工日
        /// </summary>
        [Column("ERP_SCHEDULE_FINSH_DATE")]
        public DateTime ErpScheduleFinishDate { get; set; }

        /// <summary>
        /// 啟用日期
        /// </summary>
        [Column("ACTIVE_DATE")]
        public DateTime ActiveDate { get; set; }

        /// <summary>
        /// 完工日期
        /// </summary>
        [Column("FINISH_DATE")]
        public DateTime FinishDate { get; set; }

        /// <summary>
        /// 產品名稱
        /// </summary>
        [Column("PRODUCT_NAME")]
        public string ProductName { get; set; }

        /// <summary>
        /// 建立資料帳號
        /// </summary>
        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        /// <summary>
        /// 建立資料時間
        /// </summary>
        [Column("CREATE_TIME")]
        public DateTime CreateTime { get; set; }

        /// <summary>
        /// 修改資料帳號
        /// </summary>
        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        /// <summary>
        /// 修改資料時間
        /// </summary>
        [Column("EDIT_TIME")]
        public DateTime EditTime { get; set; }

        /// <summary>
        /// 計畫完工日期
        /// </summary>
        [Column("SCHEDULE_DATE")]
        public DateTime ScheduleDate { get; set; }

        /// <summary>
        /// 工廠SID
        /// </summary>
        [Column("FACTORY_SID")]
        public decimal FactorySid { get; set; } = 0;

        /// <summary>
        /// 完工數量
        /// </summary>
        [Column("FINISH_QTY")]
        public decimal FinishQty { get; set; } = 0;

        /// <summary>
        /// 流程SID
        /// </summary>
        [Column("ROUTE_SID")]
        public decimal RouteSid { get; set; }

        /// <summary>
        /// 料號SID
        /// </summary>
        [Column("PART_SID")]
        public decimal PartSid { get; set; }

        /// <summary>
        /// MES說明
        /// </summary>
        [Column("COMMENT")]
        public string Comment { get; set; }

        /// <summary>
        /// ERP說明
        /// </summary>
        [Column("ERP_COMMENT")]
        public string ErpComment { get; set; }

        /// <summary>
        /// 客戶編號
        /// </summary>
        [Column("CUSTOMER_NO")]
        public string CustomerNo { get; set; }

        /// <summary>
        /// 資料來源 (預設 MES)
        /// </summary>
        [Column("DATA_SOURCE")]
        public string DataSource { get; set; } = "MES";

        /// <summary>
        /// 同步資料帳號
        /// </summary>
        [Column("SYNC_USER")]
        public string SyncUser { get; set; }

        /// <summary>
        /// 同步資料時間
        /// </summary>
        [Column("SYNC_TIME")]
        public DateTime SyncTime { get; set; } = DateTime.Now;
    }
}
