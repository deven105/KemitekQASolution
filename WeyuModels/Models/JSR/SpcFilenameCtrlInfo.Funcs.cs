using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using WeyuCore_H5.Models.DCMate;

namespace WeyuCore_H5.Models
{
    
    public partial class SpcFileCtrlInfo : BaseModel
    {
        public static List<SpcFileCtrlInfo> GetSpcFileCtrlInfos(string spcGroupName,string spcFileName)
        {
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE";
            var spcCtrlInfos = dBContext.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName});
            return spcCtrlInfos;
        }
        /// <summary>
        /// 獲取 SPC 控制上限值 (UCL - Upper Control Limit)
        /// </summary>
        /// <returns>
        /// 返回控制上限值：
        /// - 優先從 SPC 資料庫的 CTRLBOUNDARY 表中獲取最新的 UCL 值
        /// - 如果資料庫中沒有找到對應的控制邊界資料，則使用本實體的 CtrlUsl 屬性值作為預設值
        /// - 查詢條件包括檔案名稱、檔案群組、控制項目名稱，且工作日期不超過今天
        /// </returns>
        /// <remarks>
        /// 此方法會執行以下步驟：
        /// 1. 連接到 SPC 資料庫 (midfun_spc)
        /// 2. 查詢 FILENAME、VCTRL、CTRLBOUNDARY 三個表的關聯資料
        /// 3. 依據工作日期降序排列，取得最新的控制邊界資料
        /// 4. 如果查詢結果為 NaN，則回退使用 CtrlUsl 屬性值
        /// 5. 查詢條件：CtrlType = 0 且 WorkDate <= 當前日期
        /// </remarks>
        public double GetCtrlUcl()
        {
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = @"SELECT TOP (1) cb.UCL
                        FROM SPC.midfun_spc.dbo.FILENAME      AS f
                        JOIN SPC.midfun_spc.dbo.VCTRL         AS v ON v.FILEID  = f.FILEID
                        JOIN SPC.midfun_spc.dbo.CTRLBOUNDARY  AS cb ON cb.VCTRLID = v.vctrlid
                        JOIN SPC.midfun_spc.dbo.CTRLSETTING AS cs  ON cs.VCTRLID = v.vctrlid
                        WHERE f.Filename  = @SPCFILE
                          AND f.fileGroup = @SPCGROUPNAME
                          AND v.CTRLITEM  =@CTRLNAME
	                      and cb.CtrlType=4
                          and cs.CtrlType=1 and cs.CTRLX=1
                          AND cb.WorkDate <= CAST(GETDATE() AS DATE)   -- 到今天為止
                          and cb.WorkDate <>'1900-01-01 00:00:00.000'
                        ORDER BY cb.WorkDate DESC";
            var ucl = dBContext.GetSingleResult<double>(sql, new {SPCGROUPNAME=this.SpcGroupName, SPCFILE =this.SpcFileName,CTRLNAME=this.CtrlName},double.NaN);
            if (double.IsNaN(ucl))
                ucl = double.TryParse(this.CtrlUsl, out var uslValue) ? uslValue : double.NaN;

            return ucl;
        }
        /// <summary>
        /// 獲取 SPC 控制下限值 (LCL - Lower Control Limit)
        /// </summary>
        /// <returns>
        /// 返回控制下限值：
        /// - 優先從 SPC 資料庫的 CTRLBOUNDARY 表中獲取最新的 LCL 值
        /// - 如果資料庫中沒有找到對應的控制邊界資料，則使用本實體的 CtrlLsl 屬性值作為預設值
        /// - 查詢條件包括檔案名稱、檔案群組、控制項目名稱，且工作日期不超過今天
        /// </returns>
        /// <remarks>
        /// 此方法會執行以下步驟：
        /// 1. 連接到 SPC 資料庫 (midfun_spc)
        /// 2. 查詢 FILENAME、VCTRL、CTRLBOUNDARY 三個表的關聯資料
        /// 3. 依據工作日期降序排列，取得最新的控制邊界資料
        /// 4. 如果查詢結果為 NaN，則回退使用 CtrlLsl 屬性值
        /// 5. 查詢條件：CtrlType = 0 且 WorkDate <= 當前日期
        /// </remarks>
        public double GetCtrlLcl()
        {
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = @"SELECT TOP (1) cb.LCL
                        FROM SPC.midfun_spc.dbo.FILENAME      AS f
                        JOIN SPC.midfun_spc.dbo.VCTRL         AS v ON v.FILEID  = f.FILEID
                        JOIN SPC.midfun_spc.dbo.CTRLBOUNDARY  AS cb ON cb.VCTRLID = v.vctrlid
                        JOIN SPC.midfun_spc.dbo.CTRLSETTING AS cs  ON cs.VCTRLID = v.vctrlid
                        WHERE f.Filename  = @SPCFILE
                          AND f.fileGroup = @SPCGROUPNAME
                          AND v.CTRLITEM  =@CTRLNAME
	                      and cb.CtrlType=4
                          and cs.CtrlType=1 and cs.CTRLX=1
                          AND cb.WorkDate <= CAST(GETDATE() AS DATE)   -- 到今天為止
                          and cb.WorkDate <>'1900-01-01 00:00:00.000'
                        ORDER BY cb.WorkDate DESC";
            var lcl = dBContext.GetSingleResult<double>(sql, new {SPCGROUPNAME=this.SpcGroupName, SPCFILE =this.SpcFileName,CTRLNAME=this.CtrlName},double.NaN);
            if (double.IsNaN(lcl))
                lcl = double.TryParse(this.CtrlLsl, out var lslValue) ? lslValue : double.NaN;

            return lcl;
        }        
        public static List<SpcFileCtrlInfo> GetSpcFileCtrlInfo(string spcGroupName,string spcFileName,string equipName)
        { 
            WeyuDBContext dBContext = WeyuDBContext.CretaeInstance();
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE AND EQP_NAME like @EQP_NAME";
            if (equipName=="%")
                sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE";

            var spcCtrlInfos = dBContext.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = $"{spcFileName}", EQP_NAME =  $"%{equipName}%" });
            if (spcCtrlInfos.Count==0)
            { 
                 sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME like @SPCFILE AND EQP_NAME like @EQP_NAME";
                 spcCtrlInfos = dBContext.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = $"%{spcFileName}%", EQP_NAME =  $"%{equipName}%" });
            }

            if (spcCtrlInfos.Count==0)
            { 
                sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME like @SPCFILE ";
                spcCtrlInfos = dBContext.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE =  $"%{spcFileName}%"});
            }
            return spcCtrlInfos;
        }
    }
}
