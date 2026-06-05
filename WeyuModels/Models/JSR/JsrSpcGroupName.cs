using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC Group 設定檔
    /// </summary>
    [Table("ZZ_JSR_SPC_GROUPNAME")]
    public partial class JsrSpcGroupName : BaseModel
    {
        [Key]
        [Column("SID")]
        public decimal Sid { get; set; }

        [Column("SPC_GROUP_NAME")]
        public string SpcGroupName { get; set; }
        /// <summary>
        /// V:代表正常發送SPC
        /// P:代表正常發送SPC，並且不檢查完整性
        /// R:代表不發送SPC，提供外部系統參考
        /// </summary>
        [Column("FILE_TYPE")]
        public string FileType { get; set; }

        [Column("SYNC_FLAG")]
        public string SyncFlag { get; set; }

        [Column("CREATE_USER")]
        public string CreateUser { get; set; }

        [Column("CREATE_TIME")]
        public DateTime? CreateTime { get; set; }

        [Column("EDIT_USER")]
        public string EditUser { get; set; }

        [Column("EDIT_TIME")]
        public DateTime? EditTime { get; set; }

        [Column("SYNC_USER")]
        public string SyncUser { get; set; }

        [Column("SYNC_TIME")]
        public DateTime? SyncTime { get; set; }
    }
}
