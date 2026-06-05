using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace WeyuCore_H5.Models.JSR
{
    /// <summary>
    /// 製程欄位對應表
    /// </summary>
    [Table("ZZ_JSR_PROC_FIELD_MAPPING")]
    public partial class JsrProcFieldMapping : BaseModel
    {
        /// <summary>
        /// 自動遞增 ID
        /// </summary>
        [Key]
        [Column("ID")]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int Id { get; set; }

        /// <summary>
        /// 製程名稱
        /// </summary>
        [Column("ProcessName")]
        [Required]
        [StringLength(100)]
        public string ProcessName { get; set; }

        /// <summary>
        /// 版本號
        /// </summary>
        [Column("VNumber")]
        [Required]
        [StringLength(50)]
        public string VNumber { get; set; }

        /// <summary>
        /// DC 名稱
        /// </summary>
        [Column("DCName")]
        [Required]
        [StringLength(100)]
        public string DCName { get; set; }

        /// <summary>
        /// 單位
        /// </summary>
        [Column("Unit")]
        [StringLength(20)]
        public string Unit { get; set; }
    }
}