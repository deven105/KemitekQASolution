using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// SPC檔案設定
    /// </summary>
    [Table("ZZ_JSR_SPC_FILENAME")]
    public partial class JsrSpcFilename : BaseModel
    {
        [Key]
        [Column("ZZ_JSR_SPC_FILENAME_SID")]
        public decimal ZzJsrSpcFilenameSid { get; set; }

        [Column("SPC_FILE_NAME")]
        public string SpcFileName { get; set; }

        [Column("FILE_TYPE")]
        public string FileType { get; set; }

        [Column("SPC_GROUP_NAME")]
        public string SpcGroupName { get; set; }

        [Column("DESCRIPTION")]
        public string Description { get; set; }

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
