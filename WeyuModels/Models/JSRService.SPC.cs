using Microsoft.Extensions.DependencyInjection;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using WeyuCore_H5.Models.DCMate;

namespace WeyuCore_H5.Models.JSR
{
    public partial class JSRService
    {
        /// <summary>
        /// 根據工單對應的批號(ZZ_TA_SFB05)取得 JsrSpcUploadInfo，如果不存在則建立新的，並且加入一筆 Item
        /// </summary>
        /// <param name="wo">工單</param>
        /// <param name="spcFileCtrl">SPC檔案控制資訊</param>
        /// <returns>JsrSpcUploadInfo 物件</returns>
        public JsrSpcUploadInfo GetOrCreateSpcUploadInfoByLot(WorkOrderMaster wo, SpcFileCtrlInfo spcFileCtrl,string reportUser,DateTime reportTime,string summaryFlag="PROCESS" )
        {
            string lot= wo["ZZ_TA_SFB05"].ToStringSafe();
            // 1. 先查詢是否存在
            var sql = $@"SELECT * FROM ZZ_JSR_SPC_UPLOAD_INFO WHERE LOT = @LOT 
                            AND SPC_FILE_NAME= @SPC_FILE_NAME 
                            AND SPC_GROUP_NAME= @SPC_GROUP_NAME
                            AND JSR_SPC_SUMMARY_FLAG='{summaryFlag}' ORDER BY 1 DESC";
            var uploadInfo = _db.QueryModel<JsrSpcUploadInfo>(sql, 
                new { LOT = lot,
                      SPC_GROUP_NAME = spcFileCtrl.SpcGroupName,
                      SPC_FILE_NAME = spcFileCtrl.SpcFileName}
                );

            if (uploadInfo == null)
            {
                var id=_dCMateService.GetDBSid();
                // 2. 不存在就新增一筆
                uploadInfo = new JsrSpcUploadInfo
                {
                    JsrSpcUploadInfoSid = id,
                    DataLinkSid = id,
                    Lot = lot,
                    Wo = wo.Wo,
                    SpcFileName = spcFileCtrl.SpcFileName,
                    SpcGroupName = spcFileCtrl.SpcGroupName,
                    ZzProdType = GetZZProductType(wo),
                    PnCategoryNo = GetPnCategroyNo(wo.Wo),
                    PartCategory= _dCMateService.GetWOBasPartNo(wo.Wo).PartCategory,
                    JsrSpcSummaryFlag = summaryFlag,
                    IsFormula = "N",
                    DataSourceStringSpc = spcFileCtrl.DataSourceStringSpc,
                    WoDataSource=wo.DataSource,
                    ZzIsMitumant = "N",
                    ZzMesWoSpcMergeLot = "N", // 根據需要設置
                    ReportUser = reportUser,
                    ReportTime = reportTime,
                };

                // 3. 寫入主表
                _db.Insert(uploadInfo);
            }
            return uploadInfo;
        }
        /// <summary>
        /// 根據工單對應的批號(ZZ_TA_SFB05)取得 JsrSpcUploadInfo，如果不存在則建立新的，並且加入一筆 Item
        /// </summary>
        /// <param name="wo">工單</param>
        /// <param name="spcFileCtrl">SPC檔案控制資訊</param>
        /// <returns>JsrSpcUploadInfo 物件</returns>
        public JsrSpcUploadInfo GetOrCreateSpcUploadInfoByLot(WorkOrderMaster wo, JsrSpcFilename spcFilename, string reportUser, DateTime reportTime)
        {
            string lot= wo["ZZ_TA_SFB05"].ToStringSafe();
            // 1. 先查詢是否存在
            var sql = $@"SELECT * FROM ZZ_JSR_SPC_UPLOAD_INFO WHERE LOT = @LOT 
                            AND SPC_FILE_NAME= @SPC_FILE_NAME 
                            AND SPC_GROUP_NAME= @SPC_GROUP_NAME
                            AND JSR_SPC_SUMMARY_FLAG<>'COMPLETE' ORDER BY ZZ_JSR_SPC_UPLOAD_INFO_SID DESC";
            var uploadInfo = _db.QueryModel<JsrSpcUploadInfo>(sql, 
                new { LOT = lot,
                      SPC_GROUP_NAME = spcFilename.SpcGroupName,
                      SPC_FILE_NAME = spcFilename.SpcFileName}
                );

            if (uploadInfo == null)
            {
                var id=_dCMateService.GetDBSid();
                // 2. 不存在就新增一筆
                uploadInfo = new JsrSpcUploadInfo
                {
                    JsrSpcUploadInfoSid = id,
                    DataLinkSid = id,
                    Lot = lot,
                    Wo = wo.Wo,
                    SpcFileName = spcFilename.SpcFileName,
                    SpcGroupName = spcFilename.SpcGroupName,
                    ZzProdType = GetZZProductType(wo),
                    PnCategoryNo = GetPnCategroyNo(wo.Wo),
                    PartCategory= _dCMateService.GetWOBasPartNo(wo.Wo).PartCategory,
                    JsrSpcSummaryFlag = "PROCESS",
                    IsFormula = "N",
                    DataSourceStringSpc = "",
                    WoDataSource=wo.DataSource,
                    ZzIsMitumant = "N",
                    ZzMesWoSpcMergeLot = "N", // 根據需要設置
                    ReportUser = reportUser,
                    ReportTime = reportTime,

                };

                // 3. 寫入主表
                _db.Insert(uploadInfo);
            }
            return uploadInfo;
        }

        /// <summary>
        /// 根據批號(LOT)取得 JsrSpcUploadInfoItem
        /// </summary>
        /// <param name="lot">批號</param>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <param name="spcGroupName">SPC群組名稱</param>
        /// <param name="controlName">控制項名稱</param>
        /// <param name="summaryFlag">是否已經拋轉SPC彙整</param>
        /// <returns></returns>
        public JsrSpcUploadInfoItem GetSpcUploadInfoItemByLot(string lot, string spcFileName, string spcGroupName,string controlName,string summaryFlag)
        {
            var sql = $@"SELECT item.*
                            FROM ZZ_JSR_SPC_UPLOAD_INFO info
                            JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                                ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
                            WHERE info.SPC_GROUP_NAME = @SpcGroupName
                              AND info.SPC_FILE_NAME = @SpcFileName
                              AND info.LOT = @Lot
                              AND info.JSR_SPC_SUMMARY_FLAG = @SummaryFlag
                              AND item.DC_ITEM_NAME = @CtrlName
                              AND item.LOT = @Lot
                            ORDER BY item.DC_ITEM_NAME 
                            ";
            var uploadInfoItem = _db.QueryModel<JsrSpcUploadInfoItem>(sql,
                new
                {
                    Lot = lot,
                    SpcGroupName = spcGroupName,
                    SpcFileName = spcFileName,
                    SummaryFlag = summaryFlag ,
                    CtrlName = controlName
                }
            );
            return uploadInfoItem;
        }
        /// <summary>
        /// 取得所有的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        /// <param name="summaryFlag">是否已經拋轉SPC彙整</param>
        public List<JsrSpcUploadInfo> GetSpcUploadInfosBySummaryFlag(string summaryFlag)
        {
            //取得所有summaryFlag='N' 的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem，並依據JsrSpcUploadInfo和itmes傳回
            var sql = $@"SELECT info.*
                            FROM ZZ_JSR_SPC_UPLOAD_INFO info,ZZ_JSR_SPC_GROUPNAME spcgroup
                            WHERE info.JSR_SPC_SUMMARY_FLAG = @SummaryFlag 
                            and info.SPC_GROUP_NAME=spcgroup.SPC_GROUP_NAME
                            and spcgroup.FILE_TYPE in ('V','P')
                            order by wo";
            var uploadInfos = _db.QueryModels<JsrSpcUploadInfo>(sql,
                new
                {
                    SummaryFlag = summaryFlag 
                }
            );

            // 取得所有的 JsrSpcUploadInfoItem
         foreach (var uploadInfo in uploadInfos)
            {
                var sqlItem = $@"SELECT item.*
                            FROM ZZ_JSR_SPC_UPLOAD_INFO info
                            JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                                ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
                            WHERE info.SPC_GROUP_NAME = @SpcGroupName
                              AND info.SPC_FILE_NAME = @SpcFileName
                              AND info.LOT = @Lot
                              AND info.JSR_SPC_SUMMARY_FLAG = @SummaryFlag
                              AND item.LOT = @Lot
                              AND info.ZZ_JSR_SPC_UPLOAD_INFO_SID = @ZZ_JSR_SPC_UPLOAD_INFO_SID
                            ORDER BY item.DC_ITEM_NAME 
                            ";
                var uploadInfoItem = _db.QueryModels<JsrSpcUploadInfoItem>(sqlItem,
                    new
                    {
                        Lot = uploadInfo.Lot,
                        SpcGroupName = uploadInfo.SpcGroupName,
                        SpcFileName = uploadInfo.SpcFileName,
                        SummaryFlag = summaryFlag ,
                        ZZ_JSR_SPC_UPLOAD_INFO_SID= uploadInfo.JsrSpcUploadInfoSid
                    }
                );
                uploadInfo.Items.AddRange(uploadInfoItem);

            }

            return uploadInfos;

        }

        /// <summary>
        /// 取得所有的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        /// <param name="lot">批號</param>
        /// <param name="spcGroupName">SPC群組名稱</param>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <param name="summaryFlag">是否已經拋轉SPC彙整</param>
        public List<JsrSpcUploadInfo> GetSpcUploadInfosByLot(string lot, string spcGroupName, string spcFileName,string summaryFlag="%")
        {
            //取得所有summaryFlag='N' 的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem，並依據JsrSpcUploadInfo和itmes傳回
            var sql = $@"SELECT info.*
                        FROM ZZ_JSR_SPC_UPLOAD_INFO info
                        WHERE info.LOT=@LOT
                        and info.SPC_FILE_NAME=@SPC_FILE_NAME
                        and info.SPC_GROUP_NAME=@SPC_GROUP_NAME
                        and info.JSR_SPC_SUMMARY_FLAG Like @SUMMARYFLAG order by wo";
            var uploadInfos = _db.QueryModels<JsrSpcUploadInfo>(sql,
                new
                {
                    LOT=lot,
                    SPC_GROUP_NAME = spcGroupName,
                    SPC_FILE_NAME = spcFileName,
                    SUMMARYFLAG = "%"+summaryFlag+"%",
                }
            );

            // 取得所有的 JsrSpcUploadInfoItem
            foreach (var uploadInfo in uploadInfos)
            {
                var sqlItem = $@"SELECT item.*
                            FROM ZZ_JSR_SPC_UPLOAD_INFO info
                            JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                                ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
                            WHERE info.SPC_GROUP_NAME = @SpcGroupName
                              AND info.SPC_FILE_NAME = @SpcFileName
                              AND info.LOT = @Lot
                              AND info.JSR_SPC_SUMMARY_FLAG = @SummaryFlag
                              AND item.LOT = @Lot
                              AND info.ZZ_JSR_SPC_UPLOAD_INFO_SID = @ZZ_JSR_SPC_UPLOAD_INFO_SID
                            ORDER BY item.DC_ITEM_NAME 
                            ";
                var uploadInfoItem = _db.QueryModels<JsrSpcUploadInfoItem>(sqlItem,
                    new
                    {
                        Lot = uploadInfo.Lot,
                        SpcGroupName = uploadInfo.SpcGroupName,
                        SpcFileName = uploadInfo.SpcFileName,
                        SUMMARYFLAG = "%"+summaryFlag+"%",
                        ZZ_JSR_SPC_UPLOAD_INFO_SID= uploadInfo.JsrSpcUploadInfoSid
                    }
                );
                uploadInfo.Items.AddRange(uploadInfoItem);

            }

            return uploadInfos;

        }

        
        /// <summary>
        /// 取得對應 SID 的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        /// <param name="SpcUploadInfoSID">SpcUploadInfoSID</param>
        public JsrSpcUploadInfo GetSpcUploadInfosBySID(string spcUploadInfoSID)
        {
            //取得所有summaryFlag='N' 的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem，並依據JsrSpcUploadInfo和itmes傳回
            var sql = $@"SELECT info.*
                        FROM ZZ_JSR_SPC_UPLOAD_INFO info
                        WHERE info.ZZ_JSR_SPC_UPLOAD_INFO_SID=@SPCUPLOADINFOSID";
            var uploadInfo = _db.QueryModel<JsrSpcUploadInfo>(sql,
                new
                {
                    SPCUPLOADINFOSID=spcUploadInfoSID
                }
            );

            // 取得所有的 JsrSpcUploadInfoItem

            var sqlItem = $@"SELECT item.*
                        FROM ZZ_JSR_SPC_UPLOAD_INFO info
                        JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                            ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
						JOIN ZZ_JSR_SPC_FILENAME_CTRL_INFO CtrLInfo
                            ON info.SPC_GROUP_NAME = CtrLInfo.SPC_GROUP_NAME and info.SPC_FILE_NAME = CtrLInfo.SPC_FILE_NAME and item.DC_ITEM_NAME=CtrLInfo.CTRL_NAME
							WHERE info.ZZ_JSR_SPC_UPLOAD_INFO_SID = @ZZ_JSR_SPC_UPLOAD_INFO_SID
                        ORDER BY CtrLInfo.ZZ_JSR_SPC_FILENAME_CTRL_INFO_SID 
                        ";
            var uploadInfoItem = _db.QueryModels<JsrSpcUploadInfoItem>(sqlItem,
                new
                {
                    ZZ_JSR_SPC_UPLOAD_INFO_SID= uploadInfo.JsrSpcUploadInfoSid
                }
            );
            uploadInfo.Items.AddRange(uploadInfoItem);

       

            return uploadInfo;

        }


        /// <summary>
        /// 取得待上傳的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        public List<JsrSpcUploadInfo> GetSpcWaitUploadInfos()
        {
            var infos= GetSpcUploadInfosBySummaryFlag("WAIT_COMPLETE");
            infos.AddRange(GetSpcUploadInfosBySummaryFlag("FORCE_COMPLETE"));
            return infos;
        }
        /// <summary>
        /// 取得待上傳的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        public List<JsrSpcUploadInfoItem> GetSpcWaitUploadInfoItems(JsrSpcUploadInfo uploadInfo)
        {

                // 取得尚未處理的 JsrSpcUploadInfoItem
                var sqlItem = $@"SELECT item.*
                            FROM ZZ_JSR_SPC_UPLOAD_INFO info
                            JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                                ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
							JOIN ZZ_JSR_SPC_FILENAME_CTRL_INFO CtrLInfo
								ON info.SPC_GROUP_NAME = CtrLInfo.SPC_GROUP_NAME and info.SPC_FILE_NAME = CtrLInfo.SPC_FILE_NAME and item.DC_ITEM_NAME=CtrLInfo.CTRL_NAME
                            WHERE info.SPC_GROUP_NAME = @SpcGroupName
                              AND info.SPC_FILE_NAME = @SpcFileName
                              AND info.LOT = @Lot
                              AND item.JSR_SPC_SUMMARY_FLAG = @SummaryFlag
                              AND item.LOT = @Lot
                              AND info.ZZ_JSR_SPC_UPLOAD_INFO_SID = @ZZ_JSR_SPC_UPLOAD_INFO_SID
                            ORDER BY CtrLInfo.ZZ_JSR_SPC_FILENAME_CTRL_INFO_SID  
                            ";
                return _db.QueryModels<JsrSpcUploadInfoItem>(sqlItem,
                    new
                    {
                        Lot = uploadInfo.Lot,
                        SpcGroupName = uploadInfo.SpcGroupName,
                        SpcFileName = uploadInfo.SpcFileName,
                        SummaryFlag = "PROCESS",
                        ZZ_JSR_SPC_UPLOAD_INFO_SID= uploadInfo.JsrSpcUploadInfoSid
                    }
                );
             
           

           

        }
        public List<JsrSpcUploadInfoItem> GetSpcUploadInfoItems(JsrSpcUploadInfo uploadInfo)
        {

            // 取得所有的 JsrSpcUploadInfoItem
            var sqlItem = $@"SELECT item.*
                        FROM ZZ_JSR_SPC_UPLOAD_INFO info
                        JOIN ZZ_JSR_SPC_UPLOAD_INFO_ITEMS item
                            ON info.ZZ_JSR_SPC_UPLOAD_INFO_SID = item.ZZ_JSR_SPC_UPLOAD_INFO_SID
						JOIN ZZ_JSR_SPC_FILENAME_CTRL_INFO CtrLInfo
								ON info.SPC_GROUP_NAME = CtrLInfo.SPC_GROUP_NAME and info.SPC_FILE_NAME = CtrLInfo.SPC_FILE_NAME and item.DC_ITEM_NAME=CtrLInfo.CTRL_NAME
                        WHERE info.SPC_GROUP_NAME = @SpcGroupName
                            AND info.SPC_FILE_NAME = @SpcFileName
                            AND info.LOT = @Lot
                            AND item.LOT = @Lot
                            AND info.ZZ_JSR_SPC_UPLOAD_INFO_SID = @ZZ_JSR_SPC_UPLOAD_INFO_SID
                        ORDER BY CtrLInfo.ZZ_JSR_SPC_FILENAME_CTRL_INFO_SID 
                        ";
            return _db.QueryModels<JsrSpcUploadInfoItem>(sqlItem,
                new
                {
                    Lot = uploadInfo.Lot,
                    SpcGroupName = uploadInfo.SpcGroupName,
                    SpcFileName = uploadInfo.SpcFileName,
                    ZZ_JSR_SPC_UPLOAD_INFO_SID= uploadInfo.JsrSpcUploadInfoSid
                }
            );
        }

        /// <summary>
        /// 取得已上傳的 JsrSpcUploadInfo 與 JsrSpcUploadInfoItem
        /// </summary>
        public List<JsrSpcUploadInfo> GetSpcUploadedInfos(string summaryFlag)
        {
            return GetSpcUploadInfosBySummaryFlag(summaryFlag);
        }

        
        /// <summary>
        /// 根據批號 (LOT)、SPC群組名稱與SPC檔案名稱，回傳 LevelName 與 LevelValue 的集合
        /// </summary>
        /// <param name="lot">批號</param>
        /// <param name="spcGroupName">SPC群組名稱</param>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <returns>LevelName 與 LevelValue 的物件集合</returns>
        public List<SpcLevelInfo> GetJsrSPCLevelValues(string lot, string spcGroupName, string spcFileName)
        {
            var levels = GetJsrSPCLevelInfosByFile(spcGroupName, spcFileName);
            if (levels == null || levels.Count == 0) return new List<SpcLevelInfo>();

            var levelNames = levels
                .Select(x => x.LevelName)
                .Where(name => !string.IsNullOrWhiteSpace(name))
                .Distinct()
                .ToList();
            var kemitekHost=ConfigurationManager.AppSettings["KemitekHost"];
            if (kemitekHost=="AGC")
            { 
                using (var db = new WeyuDBContext("ERPConnection"))
                {
                    var result = new List<SpcLevelInfo>();

                    foreach (var name in levelNames)
                    {
                        var sql = "SELECT weyu_agc_get_rawlot(:lot, :levelName) FROM dual";
                        var value = db.GetSingleResult<string>(sql, new { lot, levelName = name });
                        if (value?.ToUpper() == "ERROR")
                            value = "";
                        result.Add(new SpcLevelInfo
                        {
                            LevelName = name,
                            LevelValue = value ?? ""
                        });
                    }

                    return result;
                }
            }
            else
            { 
                using (var db = new WeyuDBContext("WeYuConnectionJSR"))
            {
                var sql = @"
                    SELECT A.LEVEL_NAME, A.LEVEL_VALUE, A.CREATE_TIME
                    FROM ZZ_JSR_SPC_UPLOAD_LEVEL_INFO_DATA A
                    WHERE A.ZZ_TA_SFB05 = @LOT
                      AND A.LEVEL_NAME IN @LevelNames";

                var records = db.QueryList<(string LevelName, string LevelValue, DateTime CreateTime)>(sql, new { LOT = lot, LevelNames = levelNames });

                var latestValues = records
                    .GroupBy(r => r.LevelName)
                    .ToDictionary(
                        g => g.Key,
                        g => g.OrderByDescending(x => x.CreateTime).First().LevelValue
                    );

                var result = levelNames
                    .Select(name => new SpcLevelInfo
                    {
                        LevelName = name,
                        LevelValue = latestValues.ContainsKey(name) ? latestValues[name] : ""
                    })
                    .ToList();

                return result;
            }
            }
        }




        /// <summary>
        /// 根據 SPC 檔案名稱取得對應的層級資訊
        /// </summary>
        /// <param name="spcFileName">SPC檔案名稱</param>
        /// <returns></returns>
        public List<JsrSpcFilenameLevelList> GetJsrSPCLevelInfosByFile(string spcGroupName ,string spcFileName)
        {
            var sql = @"SELECT * 
                        FROM ZZ_JSR_SPC_FILENAME_LEVEL_LIST 
                        WHERE SPC_GROUP_NAME  = @SPC_GROUP_NAME 
                        AND SPC_FILE_NAME = @SPC_FILE_NAME 
                        AND ENABLE_FLAG = 'Y'";

            return _db.QueryModels<JsrSpcFilenameLevelList>(sql, new { SPC_GROUP_NAME = spcGroupName , SPC_FILE_NAME = spcFileName });
        }
        public List<JsrQcDcData> GetLotDcDatasByBatch(string batchSID,EqpMaster eqpMaster, SpcFileCtrlInfo spcFileCtrlInfo,TimeSpan LastPeriod,int sampleSize)
        {
            var lastTime=DateTime.Now.Subtract(LastPeriod);
            var sql = @"SELECT * 
                        FROM ZZ_JSR_QC_DC_DATA 
                        WHERE BATCH = @BATCH 
                        AND EQUIP_NAME = @EQUIP_NAME 
                        AND PARAMETER = @PARAMETER
                        AND PROCESS_FLAG='N'
                        AND DC_TIME >= @LASTTIME   
                        ORDER BY DC_TIME DESC";
            
            var result=new List<JsrQcDcData>();
            var dcDatas= _db.QueryModels<JsrQcDcData>(sql, 
                                                    new { BATCH = batchSID, 
                                                        EQUIP_NAME = eqpMaster.EqpNo, 
                                                        PARAMETER = spcFileCtrlInfo.DataSourceStringSpc,
                                                        LASTTIME=lastTime});

            var resultDatas=dcDatas;
            
           
            if (resultDatas.Count==0 && sampleSize==1) 
               result= dcDatas.Take(sampleSize).ToList();
            else
            { 
                if (resultDatas.Count>sampleSize)
                    result= resultDatas;
                else
                    result= dcDatas;
            }
            foreach (var item in result)
            {
                if (item.Unit==null || item.Unit=="")
                    item.Unit = spcFileCtrlInfo.CtrlUnit;
            }
            return result;
        }   

        public List<JsrQcDcData> GetLotDcDatasBySPC(string lot,EqpMaster eqpMaster, SpcFileCtrlInfo spcFileCtrlInfo,TimeSpan LastPeriod,int sampleSize)
        {
            var lastTime=DateTime.Now.Subtract(LastPeriod);
            var sql = @"SELECT * 
                        FROM ZZ_JSR_QC_DC_DATA 
                        WHERE LOT = @LOT 
                        AND EQUIP_NAME = @EQUIP_NAME 
                        AND PARAMETER = @PARAMETER
                        AND PROCESS_FLAG='N'
                        AND DC_TIME >= @LASTTIME   
                        ORDER BY DC_TIME DESC";
            
            var result=new List<JsrQcDcData>();
            var dcDatas= _db.QueryModels<JsrQcDcData>(sql, 
                                                    new { LOT = lot, 
                                                        EQUIP_NAME = eqpMaster.EqpNo, 
                                                        PARAMETER = spcFileCtrlInfo.DataSourceStringSpc,
                                                        LASTTIME=lastTime});
            //var production = Convert.ToString(ConfigurationManager.AppSettings["Production"]).ToUpper();
            //if (production != "Y")
            //{
            //    //LastPeriod=new TimeSpan(0, 720, 0); // For debugging, set a shorter period
            //    if (dcDatas.Count == 0)
            //    {
            //        var sqlDebug = @"SELECT * 
            //                FROM ZZ_JSR_QC_DC_DATA 
            //                WHERE EQUIP_NAME = @EQUIP_NAME 
            //                AND PARAMETER = @PARAMETER
            //                AND PROCESS_FLAG='N'
            //                AND DC_TIME >= @LASTTIME    
            //                ORDER BY DC_TIME DESC";
            //        dcDatas = _db.QueryModels<JsrQcDcData>(sqlDebug,
            //                                                new
            //                                                {
            //                                                    EQUIP_NAME = eqpMaster.EqpNo,
            //                                                    PARAMETER = spcFileCtrlInfo.DataSourceStringSpc,
            //                                                    LASTTIME = lastTime
            //                                                });
            //    }
            //}

            var resultDatas=dcDatas;
            
           
            if (resultDatas.Count==0 && sampleSize==1) 
               result= dcDatas.Take(sampleSize).ToList();
            else
            { 
                if (resultDatas.Count>sampleSize)
                    result= resultDatas;
                else
                    result= dcDatas;
            }
            foreach (var item in result)
            {
                if (item.Unit==null || item.Unit=="")
                    item.Unit = spcFileCtrlInfo.CtrlUnit;
            }
            return result;
        }   
        public List<JsrQcDcData> GetLotDcAllDatasBySPC(string lot,EqpMaster eqpMaster,TimeSpan LastPeriod)
        {
          
            var lastTime=DateTime.Now.Subtract(LastPeriod);
            var sql = @"SELECT * 
                        FROM ZZ_JSR_QC_DC_DATA 
                        WHERE LOT = @LOT 
                        AND EQUIP_NAME = @EQUIP_NAME 
                        AND PROCESS_FLAG='N'
                        AND DC_TIME >= @LASTTIME   
                        ORDER BY DC_TIME DESC";
          
            var dcDatas= _db.QueryModels<JsrQcDcData>(sql, 
                                                    new { LOT = lot, 
                                                        EQUIP_NAME = eqpMaster.EqpNo, 
                                                        LASTTIME=lastTime});
            var production = Convert.ToString(ConfigurationManager.AppSettings["Production"]).ToUpper();
            if (production != "Y")
            {
                var sqlDebug = @"SELECT * 
                        FROM ZZ_JSR_QC_DC_DATA 
                        WHERE EQUIP_NAME = @EQUIP_NAME 
                        AND PROCESS_FLAG='N'
                        AND DC_TIME >= @LASTTIME    
                        ORDER BY DC_TIME DESC";
                if (dcDatas.Count == 0)
                {
                    dcDatas = _db.QueryModels<JsrQcDcData>(sqlDebug,
                                                            new
                                                            {
                                                                EQUIP_NAME = eqpMaster.EqpNo,
                                                                LASTTIME = lastTime
                                                            });
                }
            }

            return dcDatas;
        }   
    }
}
