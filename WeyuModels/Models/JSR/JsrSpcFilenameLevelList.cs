using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC 檔案對應層級資訊表
    /// </summary>
    [Table("ZZ_JSR_SPC_FILENAME_LEVEL_LIST")]
    public partial class JsrSpcFilenameLevelList : BaseModel
    {
        [Key]
        [Column("SID")]
        public decimal Sid { get; set; }

        [Column("SPC_FILE_NAME")]
        public string SpcFileName { get; set; }

        [Column("FILE_TYPE")]
        public string FileType { get; set; }

        [Column("SPC_GROUP_NAME")]
        public string SpcGroupName { get; set; }

        [Column("LEVEL_NAME")]
        public string LevelName { get; set; }

        [Column("LEVEL_VALUE")]
        public string LevelValue { get; set; }

        [Column("DESCRIPTION")]
        public string Description { get; set; }

        [Column("ENABLE_FLAG")]
        public string EnableFlag { get; set; }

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
