using Microsoft.Extensions.DependencyInjection;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Linq;
using WeyuCore_H5.Models.DCMate;

namespace WeyuCore_H5.Models.JSR
{
    public partial class JSRService
    {
        private readonly WeyuDBContext _db;
        private DCMateService _dCMateService;
        public JSRService(WeyuDBContext db)
        {
            _db = db;
            _dCMateService = new DCMateService(db);
        }
        /// <summary>
        /// 產生 DCMateService 類別，並建立資料庫連線。
        /// </summary>
        /// <param name="connectionString">可選的連線字串，若為 null 則使用預設連線字串。如果設定中沒有，則表示為一般連線字串</param>
        public static JSRService CretaeInstance(string connectionString = null)
        {
            try
            {
                var context = new WeyuDBContext(connectionString);
                return new JSRService(context);
            }
            catch (Exception ex)
            {
                WeyuLogger<DCMateService>.Error($"初始化 DCMateService 時失敗（來源：{connectionString ?? "預設"}）", ex);
                throw;
            }
        }
        /// <summary>
        /// 根據料號取得 PartNoCategorySetup 物件
        /// </summary>
        /// <param name="partNo">料號</param>
        /// <returns>PartNoCategorySetup 物件</returns>
        public PartNoCategorySetup GetPartNoCategorySetupByPartNo(string partNo)
        {
            var sql = "SELECT * FROM GET_ZZ_JSR_LOT_PN_CATEGORY_NO WHERE PART_NO = @PartNo";
            return _db.QueryModel<PartNoCategorySetup>(sql, new { PartNo = partNo });
        }
        /// <summary>
        /// 根據工單取得 PartNoCategory
        /// </summary>
        /// <param name="wo">工單號</param>
        /// <returns>PartNoCategory</returns>
        public string GetPartNoCategorySetupByWO(string wo)
        {
            string sql = "SELECT dbo.GET_ZZ_JSR_LOT_PN_CATEGORY_NO(@WO)";
            return _db.GetSingleResult<string>(sql, new { WO = wo });
        }
        public BasPartNo GetLotBasPartNo(string lot)
        {
            var sql = "SELECT * FROM WOR_MASTER WHERE ZZ_TA_SFB05 = @LOT";
            WorkOrderMaster wo= _db.QueryModel<WorkOrderMaster>(sql, new { LOT = lot });
            if (wo == null) return null;
            sql = "SELECT * FROM BAS_PARTNO WHERE PART_NO = @PartNo";
            var partNo = _db.QueryModel<BasPartNo>(sql, new { PartNo = wo.PartNo });
            if (partNo.PartCategory=="")
            { 
                using (var db = new WeyuDBContext("ERPConnection"))
                { 
                    var sqlPartCategory = "select imaud03 from IMA_FILE where ima01 =:PartNo";
                    partNo.PartCategory = db.GetSingleResult<string>(sqlPartCategory, new {  PartNo = wo.PartNo }); 
                }
            }
            return partNo;
        }


        /// <summary>
        /// 取得機台與SPC檔案名稱對應的SPC Control Info
        /// </summary>
        /// <param name="spcGroupName">SPC群組名稱</param>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <param name="equipName">機台名稱</param>
        /// <returns></returns>
        public List<SpcFileCtrlInfo> GetSPCControlInfos(string spcGroupName,string spcFileName,string equipName)
        { 
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE AND EQP_NAME like @EQP_NAME";
            var spcCtrlInfos = _db.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName, EQP_NAME = "%"+equipName+"%" });
            return spcCtrlInfos;
        }
        /// <summary>
        /// SPC檔案名稱對應的SPC Control Info
        /// </summary>
        /// <param name="spcGroupName">SPC群組名稱</param>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <returns></returns>
        public List<SpcFileCtrlInfo> GetSPCControlInfos(string spcGroupName,string spcFileName)
        { 
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE";
            var spcCtrlInfos = _db.QueryModels<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName });
            return spcCtrlInfos;
        }


        public SpcFileCtrlInfo GetSPCControlInfo(string spcGroupName,string spcFileName,string ctrlName)
        { 
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME_CTRL_INFO WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE AND CTRL_NAME=@CTRL_NAME";
            var spcCtrlInfo = _db.QueryModel<SpcFileCtrlInfo>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName, CTRL_NAME = ctrlName });
            return spcCtrlInfo;
        }

        public JsrSpcFilename GetSPCFileInfo(string spcGroupName,string spcFileName)
        { 
            var sql = "SELECT * FROM ZZ_JSR_SPC_FILENAME WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME AND SPC_FILE_NAME = @SPCFILE";
            var spcFile = _db.QueryModel<JsrSpcFilename>(sql, new {SPC_GROUP_NAME=spcGroupName, SPCFILE = spcFileName });
            return spcFile;
        }
        public JsrSpcGroupName GetSPCGroupInfo(string spcGroupName)
        { 
            var sql = "SELECT * FROM ZZ_JSR_SPC_GROUPNAME WHERE SPC_GROUP_NAME=@SPC_GROUP_NAME";
            var spcGroup= _db.QueryModel<JsrSpcGroupName>(sql, new {SPC_GROUP_NAME=spcGroupName });
            return spcGroup;
        }
        
        public WorkOrderMaster GetWOByLot(string lot)
        {
            var sql = "SELECT * FROM WOR_MASTER WHERE ZZ_TA_SFB05 = @LOT";
            return _db.QueryModel<WorkOrderMaster>(sql, new { LOT = lot });
        }
        /// <summary>
        /// 根據 WorkOrderMaster 判斷產品類型 (ZZ_PROD_TYPE)
        /// </summary>
        /// <param name="wo">工單主檔物件</param>
        /// <returns>產品類型字串 ("SFGI" 或 "FGI")</returns>
        public string GetZZProductType(WorkOrderMaster wo)
        {
            if (wo == null || string.IsNullOrWhiteSpace(wo.PartNo))
                return null;

            string prodType;

            // 根據料號首碼判斷
            if (wo.PartNo.Trim().ToUpper().StartsWith("B"))
                prodType = "SFGI"; // 半成品
            else
                prodType = "FGI";  // 成品

            // 若資料來源是 MES 或 DCMATE，強制為半成品
            if (!string.IsNullOrWhiteSpace(wo.DataSource) &&
                (wo.DataSource.Equals("MES", StringComparison.OrdinalIgnoreCase) ||
                 wo.DataSource.Equals("DCMATE", StringComparison.OrdinalIgnoreCase)))
            {
                prodType = "SFGI";
            }

            return prodType;
        }

        /// <summary>
        /// 根據工單號 (WO) 查詢對應的料號分類編號（PN_CATEGORY_NO）
        /// </summary>
        /// <param name="wo">工單號 (Work Order)</param>
        /// <returns>料號分類編號（PN_CATEGORY_NO），查不到時為 null</returns>
        public string GetPnCategroyNo(string wo)
        {
            // 使用 JSR 專用的資料庫連線
            using (var db = new WeyuDBContext("WeYuConnectionJSR"))
            {
                // 呼叫 SQL Server User-defined Function，取得對應的料號分類
                var sql = "SELECT dbo.GET_ZZ_JSR_LOT_PN_CATEGORY_NO(@WO)";
                return db.GetSingleResult<string>(sql, new { WO = wo });
            }
        }
       /// <summary>
        /// 根據工單號 (WO) 查詢對應的料號分類編號（PN_CATEGORY_NO）
        /// </summary>
        /// <param name="wo">工單號 (Work Order)</param>
        /// <returns>料號分類編號（PN_CATEGORY_NO），查不到時為 null</returns>
        public List<JsrSpcFilename> GetJsrSpcFiles(string wo,string spcGroup)
        {
            // 使用 JSR 專用的資料庫連線
            using (var db = new WeyuDBContext("WeYuConnectionJSR"))
            {
                // 呼叫 SQL Server User-defined Function，取得對應的料號分類
                var sql = @"SELECT spcfile.* from ZZ_JSR_SPC_FILENAME spcfile
                            , ZZ_JSR_PARTNO_CATEGORY_SPC_FILENAME_SETUP spcsetup,
                             BAS_PARTNO_CATEGORY pnctgr,WOR_MASTER wom,
                             ZZ_JSR_PARTNO_CATEGORY_SETUP pnctgrSetup
                            where spcfile.ZZ_JSR_SPC_FILENAME_SID=spcsetup.ZZ_JSR_SPC_FILENAME_SID
                            and pnctgr.PN_CATEGORY_SID=spcsetup.PN_CATEGORY_SID
                            and wom.PART_NO=pnctgrSetup.PART_NO and wom.ZZ_TA_SFB06= pnctgrSetup.ZZ_TA_SFB06
                            and pnctgrSetup.PN_CATEGORY_NO=pnctgr.PN_CATEGORY_NO
                            and wom.wo=@WO and spcfile.SPC_GROUP_NAME=@SPCGROUP ";
                return db.QueryModels<JsrSpcFilename>(sql, new { WO = wo,SPCGROUP= spcGroup });
            }
        }


        public string GetZZPnCategoryNo(WorkOrderMaster wo)
        {             
            //var sql = "SELECT dbo.GET_ZZ_JSR_LOT_PN_CATEGORY_NO(@WO) AS PN_CATEGORY_NO;";

            //return _db.GetTable(sql, new { WO = wo.Wo });
            return "";
            
        }

        /// <summary>
        /// 根據批號取得日期，如 5A141AV 共7碼
        /// </summary>
        /// <param name="batchNo"></param>
        /// <returns></returns>
        public DateTime? ConvertBatchNoToDate(string batchNo)
        {
            if (string.IsNullOrWhiteSpace(batchNo) || batchNo.Length < 5)
                return null;

            // 第1碼：年份尾碼
            char yearChar = batchNo[0];
            int currentYear = DateTime.Now.Year;
            int century = currentYear / 10 * 10; // 取當前十年作基準，例如 2020 ~ 2029

            if (!char.IsDigit(yearChar)) return null;

            int yearTail = int.Parse(yearChar.ToString());
            int year = (century - (century % 10)) + yearTail;
            if (year > currentYear + 1) year -= 10; // 修正可能過未來十年

            // 第2碼：月份代碼（跳過中間固定符號）
            char monthChar = batchNo[1];
            string monthMap = "ABCDEFGHJKL"; // A=1, B=2, ..., L=11, M=12
            int month = monthMap.IndexOf(monthChar) + 1;

            if (monthChar == 'M') month = 12; // 可能代表 12 月或特殊月

            if (month < 1 || month > 12) return null;

            // 第4、5碼：日（兩位數）
            string dayStr = batchNo.Substring(2, 2);
            if (!int.TryParse(dayStr, out int day) || day < 1 || day > 31)
                return null;

            try
            {
                return new DateTime(year, month, day);
            }
            catch
            {
                return null;
            }
        }
    }
}
