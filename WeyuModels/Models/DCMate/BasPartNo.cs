using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models
{
    /// <summary>
    /// 料號主檔
    /// </summary>
    [Table("BAS_PARTNO")]
    public partial class BasPartNo : BaseModel
    {
        [Key]
        [Column("PART_SID")]
        public decimal PartSid { get; set; }

        [Column("PART_NO")]
        public string PartNo { get; set; }

        [Column("PART_SPEC")]
        public string PartSpec { get; set; }

        [Column("SPEC")]
        public string Spec { get; set; }

        [Column("PART_TYPE")]
        public string PartType { get; set; }

        [Column("PART_CATEGORY")]
        public string PartCategory { get; set; }

        [Column("GROUP_NO1")]
        public string GroupNo1 { get; set; }

        [Column("GROUP_NO2")]
        public string GroupNo2 { get; set; }

        [Column("GROUP_NO3")]
        public string GroupNo3 { get; set; }

        [Column("GROUP_NO4")]
        public string GroupNo4 { get; set; }

        [Column("GROUP_NO5")]
        public string GroupNo5 { get; set; }

        [Column("UNIT")]
        public string Unit { get; set; }

        [Column("PRODUCT")]
        public string Product { get; set; }

        [Column("ENABLE_FLAG")]
        public string EnableFlag { get; set; }

        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        [Column("CREATE_TIME")]
        public DateTime CreateTime { get; set; }

        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        [Column("EDIT_TIME")]
        public DateTime? EditTime { get; set; }

        [Column("LOT_SIZE")]
        public decimal? LotSize { get; set; }

        [Column("BOX_MAX_QTY")]
        public decimal? BoxMaxQty { get; set; }

        [Column("CARTON_MAX_QTY")]
        public decimal? CartonMaxQty { get; set; }

        [Column("PALLET_MAX_QTY")]
        public decimal? PalletMaxQty { get; set; }

        [Column("CARTON_MAX_LEVEL")]
        public decimal? CartonMaxLevel { get; set; }

        [Column("PALLET_MAX_LEVEL")]
        public decimal? PalletMaxLevel { get; set; }

        [Column("LOT_TO_MLOT_FLAG")]
        public string LotToMlotFlag { get; set; }

        [Column("DATA_SOURCE")]
        public string DataSource { get; set; }

        [Column("SYNC_USER")]
        public string SyncUser { get; set; }

        [Column("SYNC_TIME")]
        public DateTime? SyncTime { get; set; }

        [Column("ZZ_WO_FLAG")]
        public string ZzWoFlag { get; set; }

        [Column("ZZ_RECIPE_TYPE")]
        public string ZzRecipeType { get; set; }

        [Column("ZZ_MERAGE_LOT")]
        public string ZzMerageLot { get; set; }

        [Column("ZZ_N2")]
        public string ZzN2 { get; set; }

        [Column("ZZ_TOC")]
        public string ZzToc { get; set; }

        [Column("ZZ_BARREL_MODE")]
        public string ZzBarrelMode { get; set; }

        [Column("ZZ_IS_MITUMANT")]
        public string ZzIsMitumant { get; set; }

        [Column("ZZ_IS_ZINEDIC")]
        public string ZzIsZinedic { get; set; }

        [Column("ZZ_IS_PROD_LOT")]
        public string ZzIsProdLot { get; set; }

        [Column("ZZ_IS_ORIN_LOT")]
        public string ZzIsOrinLot { get; set; }
    }
}
