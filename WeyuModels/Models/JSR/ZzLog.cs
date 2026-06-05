using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// 系統日誌記錄
    /// </summary>
    [Table("ZZ_LOG")]
    public partial class ZzLog : BaseModel
    {
        [Key]
        [Column("LOGID")]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]

        public int LogId { get; set; }

        [Column("LOGTYPE")]
        [StringLength(35)]
        public string LogType { get; set; }

        [Column("LOGTEXT")]
        [StringLength(2000)]
        public string LogText { get; set; }

        [Column("LOGTEXT1")]
        [StringLength(2000)]
        public string LogText1 { get; set; }

        [Column("LOGTEXT2")]
        [StringLength(2000)]
        public string LogText2 { get; set; }

        [Column("PROCESS")]
        [StringLength(255)]
        public string Process { get; set; }

        [Column("CREATEUSER")]
        [StringLength(30)]
        public string CreateUser { get; set; }

        [Column("CREATETIME")]
        public DateTime? CreateTime { get; set; }
    }
}
