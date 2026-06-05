using MiD_MDCAPI;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Diagnostics;
using System.Linq;
using System.Runtime.Remoting.Contexts;
using System.Text;
using System.Text.RegularExpressions;
using System.Transactions;
using System.Windows;
using System.Windows.Threading;
using System.Xml.Linq;
using WeyuCore_H5;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;
using WeyuFileParserForSPC;
using static iTextSharp.text.pdf.AcroFields;

namespace WeyuSPCService
{
    public partial class SpcUploader
    {
        private readonly WeyuDBContext _dbContext;
        private DCMateService _dCMateService;
        private JSRService _jsrService;
        public event EventHandler<LogEventArgs> LogEvent;

        // 添加上傳開始和完成事件
        public event EventHandler UploadStarted;
        public event EventHandler UploadCompleted;

        protected virtual void OnLogEvent(LogEventArgs e)
        {
            switch (e.LogType)
            {
                case LogType.Warn:
                    WeyuLogger<SpcWorker>.Warn(e.Message);
                    break;
                case LogType.Error:
                    WeyuLogger<SpcWorker>.Error(e.Message);
                    break;
                default:
                    WeyuLogger<SpcWorker>.Info(e.Message);
                    break;
            }

            if (e.LogEntry != null)
            {
                foreach (var detail in e.LogEntry.SubMessages)
                {
                    switch (detail.Type)
                    {
                        case LogType.Warn:
                            WeyuLogger<SpcWorker>.Warn(detail.Message);
                            break;
                        case LogType.Error:
                            WeyuLogger<SpcWorker>.Error(detail.Message);
                            break;
                        default:
                            WeyuLogger<SpcWorker>.Info(detail.Message);
                            break;
                    }
                }
            }

            LogEvent?.Invoke(this, e);
        }

        // 觸發上傳開始的事件
        protected virtual void OnUploadStarted()
        {
            UploadStarted?.Invoke(this, EventArgs.Empty);
        }

        // 觸發上傳完成的事件
        protected virtual void OnUploadCompleted()
        {
            UploadCompleted?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// SPC Api物件
        /// </summary>
        MiD_SPCAPI spcapi;

        /// <summary>
        /// SPC Server Ip
        /// </summary>
        public string SPCServerIP
        {
            get
            {
                return ConfigurationSettings.AppSettings["SPCServerIP"].ToString();
            }
        }

        /// <summary>
        /// SPC Port
        /// </summary>
        public int SPCServerPort
        {
            get
            {
                int port;
                if (int.TryParse(ConfigurationSettings.AppSettings["SPCServerPort"], out port))
                {
                    return port;
                }
                return 7768; // default value
            }
        }

        /// <summary>
        /// 連線用SPC帳號
        /// </summary>
        public string SPCServerAccount
        {
            get
            {
                return ConfigurationSettings.AppSettings["SPCServerAccount"].ToString();
            }
        }

        public string SPCConnectFailMail
        {
            get
            {
                return ConfigurationManager.AppSettings["SPCConnectFailMail"].ToString();
            }
        }
        public string SPCAlarmMail
        {
            get
            {
                return ConfigurationManager.AppSettings["SPCAlarmMail"].ToString();
            }
        }
        LogEntry LogEntry { get; set; }

        public SpcUploader(WeyuDBContext dbContext, LogEntry logEntry)
        {
            _dbContext = dbContext;
            _dCMateService = new DCMateService(dbContext);
            _jsrService = new JSRService(dbContext);
            LogEntry = logEntry;


        }
        public SpcUploader(WeyuDBContext dbContext) : this(dbContext, null)
        {
        }

        private void LogInfo(string message)
        {
            if (LogEntry != null)
            {
                var action = new Action(() =>
                {
                    LogEntry.SubMessages.Add(new LogDetail
                    {
                        Message = message,
                        Type = LogType.Info
                    });
                    WeyuLogger<SpcUploader>.Info(message);
                });
                if (Application.Current != null)
                {
                    if (Application.Current.Dispatcher.CheckAccess())
                    {
                        action();
                    }
                    else
                    {
                        Application.Current.Dispatcher.Invoke(action);
                    }
                }
            }
            else
            {
                WeyuLogger<SpcUploader>.Info(message);
            }
        }

        private void LogError(string message, Exception ex = null)
        {
            if (LogEntry != null)
            {
                var action = new Action(() =>
                {
                    LogEntry.SubMessages.Add(new LogDetail
                    {
                        Message = message,
                        Type = LogType.Error
                    });
                     WeyuLogger<SpcUploader>.Error(message);
                });

                if (Application.Current != null)
                {
                    if (Application.Current.Dispatcher.CheckAccess())
                    {
                        action();
                    }
                    else
                    {
                        Application.Current.Dispatcher.Invoke(action);
                    }
                }
            }
            else
            {
                WeyuLogger<SpcUploader>.Error(message);
            }
        }
        public void SpcInit()
        {
            try
            {

                spcapi = new MiD_SPCAPI();
                LogInfo($"SPC 連線 : {SPCServerIP} {SPCServerPort} - {spcapi.DBConnectOption}");

                /*
                 nRet 回傳值 : 
                    0 : 表示成功, 才可開始使用其他各Function.
                -100: 表示與TQM_LServer連線失敗.
                -101: 表示與 SPC DB連線失敗.
                -102: 表示 ServerIP.INI讀取失敗.
                -103: SPC DB 重新連線失敗
                -104: 版更權限日期過舊, 無法執行此版次API
                -999: TQM_LS 無法登入.
                  */
                var spcInitResult = spcapi.MDCAPIInit(SPCServerIP, SPCServerPort);

                switch (spcInitResult)
                {
                    case 0:
                        LogInfo("SPC 初始化成功");
                        break;
                    case -100:
                        throw new Exception("SPC 初始化失敗: 與 TQM_LServer 連線失敗");
                    case -101:
                        throw new Exception("SPC 初始化失敗: 與 SPC DB 連線失敗");
                    case -102:
                        throw new Exception("SPC 初始化失敗: ServerIP.INI 讀取失敗");
                    case -103:
                        throw new Exception("SPC 初始化失敗: SPC DB 重新連線失敗");
                    case -104:
                        throw new Exception("SPC 初始化失敗: 版更權限日期過舊，無法執行此版次 API");
                    case -999:
                        throw new Exception("SPC 初始化失敗: TQM_LS 無法登入");
                    default:
                        throw new Exception($"SPC 初始化失敗: 未知錯誤 (代碼: {spcInitResult})");
                }
            }
            catch (Exception ex)
            {
                LogError(ex.Message, ex);
                OnLogEvent(new LogEventArgs(LogEntry));
            }

        }

        /// <summary>
        /// 上傳 SPC 資料至 SPC Server，並根據指定的 <paramref name="jsrSpcUploadInfo"/> 進行處理。
        /// </summary>
        /// <param name="jsrSpcUploadInfo">指定要上傳的 JsrSpcUploadInfo，若為 null 則處理所有待上傳資料。</param>
        /// <param name="forceComplete">是否標記為完成，預設為 true。</param>
        /// <remarks>
        /// 此方法會：
        /// <list type="number">
        /// <item>觸發上傳開始事件。</item>
        /// <item>初始化 SPC 連線。</item>
        /// <item>取得待上傳的 SPC 資料，逐筆進行上傳。</item>
        /// <item>根據 SPC 控制資訊進行資料比對與補足，並呼叫 SPC API 上傳。</item>
        /// <item>記錄上傳結果與異常，並更新資料庫狀態。</item>
        /// <item>觸發上傳完成事件。</item>
        /// </list>
        /// </remarks>
        public void UploadSPC(JsrSpcUploadInfo jsrSpcUploadInfo, bool forceComplete = false,SpcFileCtrlInfo spcFileCtrlInfo = null,LogEntry logEntry = null)
        {
         
            // 通知 UI 上傳開始
            OnUploadStarted();
            
            OnLogEvent(new LogEventArgs(LogEntry));

            var totalClock = Stopwatch.StartNew();
            try
            {
                // 初始化 SPC 連線
                SpcInit();
                // 取得所有待上傳的 SPC 資料
                var uploadInfos = _jsrService.GetSpcWaitUploadInfos();


                /// <summary>
                /// 如果指定了特定的 SPC 上傳資訊，則只處理該筆資料
                /// </summary>
                /// <remarks>
                /// 當 jsrSpcUploadInfo 參數不為 null 時，表示要針對特定的上傳資訊進行處理，
                /// 此時會清除從資料庫取得的所有待上傳資料列表，並只添加指定的單筆資料進行處理。
                /// 這樣可以實現對特定 SPC 資料的單獨上傳操作。
                /// </remarks>
                if (jsrSpcUploadInfo!=null)
                { 
                    uploadInfos.Clear();
                    uploadInfos.Add(jsrSpcUploadInfo);
                }
                

                // 沒有資料就不上傳
                if (uploadInfos.Count == 0)
                {
                    LogInfo($"無資料上傳。");
                    return;
                }
                LogInfo($"準備上傳 : {uploadInfos.Count} 筆。");

                // 取得 i-Star 控制資訊
                var iStarCtrlInfos = _jsrService.GetSPCControlInfos("JSR  i-Star", "N10  &  N7   Slurries 自20170531開始使用");

                SpcApiResult apiResult = null;
                
                //不啟用分散式交易

                foreach (JsrSpcUploadInfo uploadInfo in uploadInfos)
                {
                    try
                    {
                        bool complete = true;

                        // 如果有指定特定的上傳資訊，就只處理那一筆
                        if (jsrSpcUploadInfo != null && jsrSpcUploadInfo.JsrSpcUploadInfoSid != uploadInfo.JsrSpcUploadInfoSid)
                            continue;
                     
                        if (logEntry == null)// 如果外部沒有傳入 LogEntry，就自己建立一個新的
                            LogEntry = new LogEntry { Title = DateTime.Now.ToString() + $"上傳: [{uploadInfo.Lot}-{uploadInfo.SpcGroupName}:{uploadInfo.SpcFileName}]" };

                        OnLogEvent(new LogEventArgs(LogEntry));

                        // 取得 SPC Group 設定
                        var spcGroupInfo = _jsrService.GetSPCGroupInfo(uploadInfo.SpcGroupName);
                        // 取得 SPC 檔案控制資訊
                        var spcFileCtrlInfos = SpcFileCtrlInfo.GetSpcFileCtrlInfos(uploadInfo.SpcGroupName, uploadInfo.SpcFileName);

                        // 檢查所有項目是否與 SPC 控制資訊相符，在偵錯模式下，會假設已經收集 SPC 控制資訊所需上傳的所有項目，不管是否已經滿足 SPC 控制資訊
                        if (spcFileCtrlInfos.Count > 0 && AreAllItemsMatchingSpcFileCtrlInfos(uploadInfo.Items, spcFileCtrlInfos))
                        {
                            LogInfo(message: $"已收集項目上傳 SPC : ---------------開始");

                            // 處理SPCFileCtrlInfos 中，有收集到的項目，先拋轉SPC
                            foreach (JsrSpcUploadInfoItem uploadInfoItem in uploadInfo.Items)
                            {
                                if (spcFileCtrlInfo!=null)
                                {
                                    if (uploadInfoItem.DcItemName != spcFileCtrlInfo.CtrlName)
                                        continue;
                                }
                                // 已經上傳過的項目不再重複上傳
                                if (uploadInfoItem.SendSPCTime != null)
                                {
                                    LogInfo(message: $"     [{uploadInfoItem.DcItemName} : {uploadInfoItem.SpcItemValue}] 已於 {uploadInfoItem.SendSPCTime} 上傳過。");
                                    continue;
                                }

                                // 取得 SPC 控制資訊
                                var spcFilenameCtrlInfo = _jsrService.GetSPCControlInfo(uploadInfo.SpcGroupName, uploadInfo.SpcFileName, uploadInfoItem.DcItemName);
                                if (spcFilenameCtrlInfo == null)
                                {
                                    LogError($"     [{uploadInfoItem.DcItemName}] 未取得 SPC Cntrol Info 設定，不執行處置!");
                                    continue;
                                }
                                // 需要拋轉的項目

                                if ((spcGroupInfo.FileType == "V" || spcGroupInfo.FileType == "P") && spcFilenameCtrlInfo.ThrowSpc == "Y")
                                {
                                    var originalValue = uploadInfoItem.SpcItemValue;
                                    ////如果 uploadInfoItem 的 Formula 有值，代表是nano的倍數資料，進行數字有效位數計算轉換
                                    //if (!String.IsNullOrEmpty(uploadInfoItem.Formula) && uploadInfoItem.Formula != "-1")
                                    //{
                                    //    // 使用 SmartRound 方法進行四捨五入處理
                                    //    var oldValue = uploadInfoItem.SpcItemValue;
                                    //    uploadInfoItem.SpcItemValue = SmartRound(uploadInfoItem.SpcItemValue);
                                    //    LogInfo($"     [{uploadInfoItem.DcItemName}] : {oldValue} -> {uploadInfoItem.SpcItemValue} 轉換。");
                                    //}
                                    ////如果 spcFilenameCtrlInfo 的 Formula 有值，代表是SPC的上傳的倍數資料，進行數字倍數計算轉換
                                    //if (!String.IsNullOrEmpty(spcFilenameCtrlInfo.Formula) && uploadInfoItem.Formula.Contains("X"))
                                    //{
                                    //    int formulaValue = Convert.ToInt32(spcFilenameCtrlInfo.Formula.Replace("X", ""));
                                    //    var oldValue = uploadInfoItem.SpcItemValue;
                                    //    uploadInfoItem.SpcItemValue = (Convert.ToDecimal(uploadInfoItem.SpcItemValue) * formulaValue).ToString();
                                    //    LogInfo($"     [{uploadInfoItem.DcItemName}] : {oldValue} ->{spcFilenameCtrlInfo.Formula}-> {uploadInfoItem.SpcItemValue} 轉換。");
                                    //}

                                    if (ConfigurationManager.AppSettings["KemitekHost"] == "JSR")
                                    {
                                        // 在現有的 ucl 和 lcl 取得代碼後添加檢查邏輯
                                        double ucl = spcFilenameCtrlInfo.GetCtrlUcl();
                                        double lcl = spcFilenameCtrlInfo.GetCtrlLcl();

                                        // 檢查數值是否在控制限內
                                        //if (!double.IsNaN(ucl) && !double.IsNaN(lcl))
                                        //{
                                        //    if (double.TryParse(uploadInfoItem.DcItemValue, out double itemValue))
                                        //    {
                                        //        if (itemValue > ucl || itemValue < lcl)
                                        //        {
                                        //            //如果沒有指定 SPC Function ，才進行轉換 -- 超規
                                        //            if (spcFilenameCtrlInfo.SpcFunctionDescription == "")
                                        //            {
                                        //                LogError($"     [{uploadInfoItem.DcItemName}] 數值 {uploadInfoItem.DcItemValue} 超出控制限 (LCL: {lcl}, UCL: {ucl})，設為 --");
                                        //                uploadInfoItem.DcItemValue = "--";
                                        //                uploadInfoItem.Notes += "(OOC => Convert To --)";
                                        //            }
                                        //        }
                                        //    }
                                        //}
                                    }
                                    apiResult = SendSingleRowToSPC(spcFilenameCtrlInfo, uploadInfo, uploadInfoItem);

                                   
                                    uploadInfoItem.SpcItemValue = originalValue; // 恢復原始值
                                    uploadInfoItem.JsrSpcSummaryFlag = apiResult.Result; // 更新結果狀態
                                }
                                else if (spcGroupInfo.FileType == "R") //IPQC 給JSR參考用
                                {
                                    // 不需要拋轉的項目標記為 IGNORE
                                    uploadInfoItem.JsrSpcSummaryFlag = "IGNORE";
                                    // JSR i-Star 特殊處理
                                    if (spcFilenameCtrlInfo.FileType == "I")
                                    {
                                        // 處理 MV 項目
                                        if (spcFilenameCtrlInfo.CtrlName.Contains("MV"))
                                        {
                                            var partNo = _dCMateService.GetWOBasPartNo(uploadInfoItem.Wo);
                                            var iStarCtrl = iStarCtrlInfos.Find(x => x.CtrlName.Contains(partNo.PartCategory) && x.CtrlName.Contains("TSC"));
                                            if (iStarCtrl != null)
                                            {
                                                apiResult = SendSingleRowToSPC(iStarCtrl, uploadInfo, uploadInfoItem);

                                            }
                                        }
                                        // 處理 pH 項目
                                        if (spcFilenameCtrlInfo.CtrlName.Contains("pH"))
                                        {
                                            var partNo = _dCMateService.GetWOBasPartNo(uploadInfoItem.Wo);
                                            var iStarCtrl = iStarCtrlInfos.Find(x => x.CtrlName.Contains(partNo.PartCategory) && x.CtrlName.Contains("pH"));
                                            if (iStarCtrl != null)
                                            {
                                                apiResult = SendSingleRowToSPC(iStarCtrl, uploadInfo, uploadInfoItem);

                                            }
                                        }
                                    }
                                }

                                // 記錄上傳時間
                                uploadInfoItem.SendSPCTime = _dCMateService.GetDBTime();
                                _dbContext.Update(uploadInfoItem);
                                if (uploadInfoItem.JsrSpcSummaryFlag != "IGNORE")
                                {
                                    var resultMessage= $"({apiResult?.Result ?? ""} {apiResult?.InputErr ?? ""} - {apiResult?.ToSummaryString() ?? ""}" +
                                            $"{(string.IsNullOrWhiteSpace(apiResult?.ExceptionCode) && string.IsNullOrWhiteSpace(apiResult?.ExceptionMessage) ? "" : $" | 例外代碼: {apiResult.ExceptionCode}, 訊息: {apiResult.ExceptionMessage}")})";
                                    if (resultMessage =="(SUCCESS  - )")
                                        resultMessage = "(OK)";

                                    LogInfo($"     [{uploadInfoItem.DcItemName} : {FormatValue(uploadInfoItem.SpcItemValue, Convert.ToInt16(spcFilenameCtrlInfo.CtrlPoint))}]發送SPC。{uploadInfoItem.Notes} {resultMessage}");
                                    SendMattermostNotification(apiResult, uploadInfo, uploadInfoItem); 
                                }
                                else
                                {
                                    LogInfo($"     [{uploadInfoItem.DcItemName} : {FormatValue(uploadInfoItem.SpcItemValue, Convert.ToInt16(spcFilenameCtrlInfo.CtrlPoint))}]不需要拋轉SPC。");
                                }
                            }
                            LogInfo(message: $"已收集項目上傳 SPC : ---------------結束");
                            // 只有 FileType 為 V 的，才需要補足檔案中所有未收集的 SPC 項目
                            if (spcGroupInfo.FileType == "V")
                            {

                                // 取得未對應的 SPC 控制項
                                var unmatchedSpcFileCtrlInfos = GetUnmatchedSpcFileCtrlInfos(uploadInfo.Items, spcFileCtrlInfos);
                                if (unmatchedSpcFileCtrlInfos.Count > 0)
                                {
                                    LogInfo(message: $"SPC 群組 {spcGroupInfo.SpcGroupName} 判斷未收集項目: ---------------開始");

                                    foreach (var unmatched in unmatchedSpcFileCtrlInfos)
                                    {
                                        var itemValue = "--";
                                        // 處理 X-Chart(SPGR) 項目
                                        if (unmatched.CtrlName != null && unmatched.CtrlName.Contains("X-Chart("))
                                        {
                                            // 從 X-Chart(SPGR) 抽取出 SPGR
                                            var match = Regex.Match(unmatched.CtrlName, @"X-Chart\((.+?)\)");
                                            if (match.Success)
                                            {
                                                var prefix = match.Groups[1].Value.Trim();
                                                var candidateNames = new[] { $"{prefix}-初", $"{prefix}-中", $"{prefix}-後" };

                                                // 過濾掉 "--" 和無法轉成 double 的項目
                                                var validValues = uploadInfo.Items
                                                    .Where(x => candidateNames.Contains(x.DcItemName) && x.SpcItemValue != "--")
                                                    .Select(x =>
                                                    {
                                                        if (double.TryParse(x.SpcItemValue, out var val))
                                                            return val;
                                                        return (double?)null;
                                                    })
                                                    .Where(v => v.HasValue)
                                                    .Select(v => v.Value)
                                                    .ToList();

                                                if (validValues.Count >= 2)
                                                {
                                                    var range = validValues.Max() - validValues.Min();
                                                    itemValue = range.ToString("0.###");
                                                }
                                                else
                                                {
                                                    LogInfo($"[{unmatched.CtrlName}] 可用資料不足（需至少2筆），略過 Max-Min 計算。");
                                                    continue; // 跳過這個項目
                                                }
                                            }
                                        }
                                        // 處理 -中 項目
                                        else if (unmatched.CtrlName != null && unmatched.CtrlName.Contains("-中") && unmatched.SpcGroupName == "JSR-OQC(Analysis)")
                                        {
                                            itemValue = "--";
                                        }
                                        else if (unmatched.EqpName == "--")
                                        {
                                            itemValue = "--";
                                        }
                                        // FORCE_COMPLETE 是由網頁端，指定要關閉SPC檔案了，先存檔等LOADER進行處理
                                        // forceComplete 是由LOADER畫面強制執行
                                        // 如果這些 complete 為 true，表示要完成了所有對應的 SPC 控制項目，
                                        else if (uploadInfo.JsrSpcSummaryFlag == "FORCE_COMPLETE" || forceComplete)
                                        {
                                            if (spcGroupInfo.SpcGroupName=="AGC-In Process／IPQC-量產品")
                                            {   
                                                LogInfo($" AGC-In Process／IPQC-量產品 [{unmatched.CtrlName}] 不處理。"); 
                                                itemValue = "";
                                            }
                                            else
                                            {
                                                itemValue = "--"; // 強制完成的 SPC 項目，預設值為 --
                                            }


                                        }
                                        // 如果 complete 為 false 且 forceComplete 也為 false，表示有未對應的 SPC 控制項目，
                                        // 此時不標記為完成，並記錄尚未完成的訊息，然後跳過這個項目的自動補足處理。
                                        else
                                        {
                                            // 有未對應的項目則不標記為完成
                                            complete = false;
                                            LogInfo($"     [{unmatched.CtrlName}] 尚未完成。");
                                            continue; // 跳過這個項目
                                        }


                                        LogInfo($"     [{unmatched.CtrlName} : {itemValue}]。(協助自動補足 {itemValue} )");
                                        // 自動補足的 SPC 項目
                                        JsrSpcUploadInfoItem uploadInfoItem = new JsrSpcUploadInfoItem
                                        {
                                            JsrSpcUploadInfoItemSid = _dCMateService.GetDBSid(),
                                            JsrSpcUploadInfoSid = uploadInfo.JsrSpcUploadInfoSid,
                                            DcItemName = unmatched.CtrlName,
                                            DcItemValue = itemValue,
                                            SpcItemValue = itemValue,
                                            Lot = uploadInfo.Lot, // 新增 LOT
                                            Wo = uploadInfo.Wo, // 新增 WO
                                            ReportTime = _dCMateService.GetDBTime(),
                                            ReportUser = "Auto",
                                            EquipName = "NA",
                                            Valid = true, // 預設為有效
                                            Notes = "自動補足的SPC項目",
                                            JsrSpcSummaryFlag = "PROCESS",
                                            SendSPCTime = null
                                        };
                                        _dbContext.Insert(uploadInfoItem);
                                        var spcFilenameCtrlInfo = _jsrService.GetSPCControlInfo(uploadInfo.SpcGroupName, uploadInfo.SpcFileName, uploadInfoItem.DcItemName);
                                        if (spcFilenameCtrlInfo == null)
                                        {
                                            LogError($"     [{uploadInfoItem.DcItemName}] 未取得 SPC Cntrol Info 設定，不執行處置!");
                                            continue;
                                        }
                                        if (spcFilenameCtrlInfo.ThrowSpc == "Y")
                                        {
                                            apiResult = SendSingleRowToSPC(spcFilenameCtrlInfo, uploadInfo, uploadInfoItem);
                                            uploadInfoItem.JsrSpcSummaryFlag = apiResult.Result; // 更新結果狀態

                                        }
                                        else
                                        {
                                            uploadInfoItem.JsrSpcSummaryFlag = "IGNORE"; // 不需要拋轉的項目標記為 N/A
                                        }
                                        uploadInfoItem.SendSPCTime = _dCMateService.GetDBTime();
                                        _dbContext.Update(uploadInfoItem);
                                        LogInfo($"     [{unmatched.CtrlName} : {itemValue}]。(發送自動補足 SPC)" +
                                                $"({apiResult?.Result ?? ""} {apiResult?.InputErr ?? ""} - {apiResult?.ToSummaryString() ?? ""})");
                                    }
                                    LogInfo(message: $"SPC 群組 {spcGroupInfo.SpcGroupName} 判斷未收集項目: ---------------結束");
                                }
                            }

                            // 標記為完成
                            if (complete)
                            { 
                                uploadInfo.JsrSpcSummaryFlag = "COMPLETE";
                                uploadInfo.ReportTime= _dCMateService.GetDBTime();
                                uploadInfo.ReportUser = "AutoComplete";
                                LogInfo($"上傳: [{uploadInfo.Lot}-{uploadInfo.SpcGroupName}:{uploadInfo.SpcFileName}]，已完成所有項目。");

                            }
                            _dbContext.Update(uploadInfo);
                        }
                        else
                        {
                            LogError($"上傳: [{uploadInfo.Lot}-{uploadInfo.SpcGroupName}:{uploadInfo.SpcFileName}]，SPC檔案與資料不符，請檢查。");
                            continue;
                        }
                    }
                    catch (Exception ex)
                    {
                        LogError($"WO: {uploadInfo.Wo}, {ex.Message}", ex);
                    }
                }

                // 上傳結束
                if (logEntry == null)// 如果外部沒有傳入 LogEntry，就自己建立一個新的
                    LogEntry = new LogEntry { Title = DateTime.Now.ToString() + $"SPC 結束上傳" };
                OnLogEvent(new LogEventArgs(LogEntry));
                LogInfo($"結束上傳 : {uploadInfos.Count} 筆。");
            }
            catch (Exception ex)
            {
                LogError(ex.Message, ex);
            }
            finally
            {
                totalClock.Stop();
                LogInfo($"上傳共花時 : {totalClock.Elapsed.TotalSeconds} 秒。");
                // 通知 UI 上傳結束
                OnUploadCompleted();
            }
        }
        private void SendMattermostNotification(SpcApiResult apiResult, JsrSpcUploadInfo uploadInfo, JsrSpcUploadInfoItem uploadInfoItem)
        {
            if (apiResult?.Result=="SUCCESS")
                return;

            try
            {
                // 從 config 取得 Mattermost 設定
                var serverUrl = ConfigurationManager.AppSettings["MattermostServerUrl"]?.ToString();
                var token = ConfigurationManager.AppSettings["MattermostToken"]?.ToString();

                if (string.IsNullOrWhiteSpace(serverUrl) || string.IsNullOrWhiteSpace(token))
                {
                    LogError("Mattermost 設定不完整，無法發送通知");
                    return;
                }

                // 從 EQP_MASTER 取得 channelID
                var sql = "SELECT EQP_ATTR01 FROM EQP_MASTER WHERE EQP_NO = @EqpNo";
                var channelId = _dbContext.GetSingleResult<string>(sql, new { EqpNo = uploadInfoItem.EquipName });
              
                if (string.IsNullOrWhiteSpace(channelId))
                {
                    LogError($"設備 {uploadInfoItem.EquipName} 未設定 Mattermost Channel ID");
                    return;
                }
                var channelIds = channelId?.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                // 建立例外項目資訊字串
                var exceptionItemsInfo = "";
                if (apiResult.ExceptionItems != null && apiResult.ExceptionItems.Count > 0)
                {
                    exceptionItemsInfo = $"- 例外項目: {apiResult.GetExceptionItemsSummary()}\n";
                }
                foreach (var channel in channelIds)
                {
                    // 建立通知訊息
                    var message = $"**SPC 上傳異常通知**\n" +
                                 //$"- 工單: {uploadInfo.Wo}\n" +
                                 $"- 批號: {uploadInfo.Lot}\n" +
                                 //$"- SPC群組: {uploadInfo.SpcGroupName}\n" +
                                 //$"- SPC檔案: {uploadInfo.SpcFileName}\n" +
                                 //$"- 項目名稱: {uploadInfoItem.DcItemName}\n" +
                                 //$"- 項目值: {uploadInfoItem.DcItemValue}\n" +
                                 //$"- 設備: {uploadInfoItem.EquipName}\n" +
                                 //$"- 例外代碼: {apiResult.ExceptionCode}\n" +
                                 //$"- 例外訊息: {apiResult.ExceptionMessage}\n" +
                                 exceptionItemsInfo;
                    //$"- 時間: {DateTime.Now:yyyy-MM-dd HH:mm:ss}";
                    // 發送 Mattermost 通知
                    var notifier = new MattermostNotifier(serverUrl, channel, token);
                    notifier.SendAlertAsync(message);
                    LogInfo($"已發送 Mattermost 通知至頻道 {channel}");
                }
               
            }
            catch (Exception ex)
            {
                LogError($"發送 Mattermost 通知失敗: {ex.Message}", ex);
            }
        }
        // 修改 SmartRound 方法：小數點後的數值不算在 length 計算
        public static string SmartRound(string input)
        {
            // 特殊符號判斷（如 "--"）
            if (input == "--")
                return "--";

            // 嘗試轉成數字
            if (!double.TryParse(input, out double number))
                return input; // 無法轉成數字，原樣回傳

            // 只計算小數點前的長度
            int integerLength = input.Contains(".") ? input.Split('.')[0].Length : input.Length;

            // 根據整數位數決定保留幾位（這邊保留 2 位有效位數）
            if (integerLength <= 2)
            {
                return input; // 不進行四捨五入
            }
            else if (integerLength <= 4)
            {
                int roundTo = integerLength - 2;
                double factor = Math.Pow(10, roundTo);
                double rounded = Math.Round(number / factor, MidpointRounding.AwayFromZero) * factor;
                return ((long)rounded).ToString(); // 去掉小數點
            }
            else
            {
                int roundTo = integerLength - 3;
                double factor = Math.Pow(10, roundTo);
                double rounded = Math.Round(number / factor, MidpointRounding.AwayFromZero) * factor;
                return ((long)rounded).ToString(); // 去掉小數點
            }
        }


        private SpcApiResult SendSingleRowToSPC(SpcFileCtrlInfo spcFileCtrlInfo, JsrSpcUploadInfo uploadInfo, JsrSpcUploadInfoItem uploadInfoItem)
        {
            string wo = uploadInfo.Wo;
            string fileName = spcFileCtrlInfo.SpcFileName;
            string groupName = spcFileCtrlInfo.SpcGroupName;
            string ctrlName = spcFileCtrlInfo?.CtrlName;
            string now = _dCMateService.GetDBTime().ToString("yyyy-MM-dd HH:mm:ss.fff");
            //因為有可能會用i-Star的SPC Control Info，所以這裡直接用 uploadInfo.SpcGroupName 和 uploadInfo.SpcFileName 取 LEVEL
            var levelInfos = _jsrService.GetJsrSPCLevelValues(uploadInfo.Lot, uploadInfo.SpcGroupName, uploadInfo.SpcFileName);
            if (levelInfos == null || levelInfos.Count == 0)
                throw new Exception("找不到拋轉spc Level 資訊");

            var kemitekHost=ConfigurationManager.AppSettings["KemitekHost"];
            var production = Convert.ToString(ConfigurationManager.AppSettings["Production"]).ToUpper();
            if (production!="Y")
                groupName = kemitekHost+"-QC 威友測試";


            string levelXml = BuildLevelInfoXml(levelInfos);
            string inputData = uploadInfoItem?.SpcItemValue;

            string formattedData = FormatValue(inputData, Convert.ToInt32(spcFileCtrlInfo.CtrlPoint));
            string ctrlXml = BuildCtrlItemXml(ctrlName, formattedData, now);
            string dataXml = BuildUploadXml(groupName, fileName, levelXml, ctrlXml);
            string sendXml = BuildSendXml(SPCServerAccount, SPCAlarmMail, dataXml);
            string resultXml = spcapi.InputVariableData(sendXml);
            var parsed = ParseSpcApiResult(resultXml);
            InsertSpcResultHist(_dbContext, uploadInfo, parsed, fileName, groupName, ctrlName, inputData, now, uploadInfoItem.JsrSpcUploadInfoItemSid);
            return parsed;
        }

        private static string FormatValue(string inputData, int precision)
        {
            var formattedData = inputData;
            if (decimal.TryParse(inputData, out var value))
            {
                formattedData = value.ToString("F" + precision);
            }

            return formattedData;
        }
        private string XmlEscape(string s)
        {
            return System.Security.SecurityElement.Escape(s) ?? "";
        }

        private string BuildLevelInfoXml(List<SpcLevelInfo> levelInfos)
        {
            StringBuilder xml = new StringBuilder("<level_info>");
            foreach (var level in levelInfos)
            {
                xml.Append("<level_item>")
                   .AppendFormat("<level_name>{0}</level_name>", XmlEscape(level.LevelName))
                   .AppendFormat("<level_value>{0}</level_value>", XmlEscape(level.LevelValue))
                   .Append("</level_item>");
            }
            xml.Append("</level_info>");
            return xml.ToString();
        }


        private string BuildCtrlItemXml(string ctrlName, string inputData, string inputTime)
        {
            return $@"
        <ctrl_item>
            <ctrl_name>{XmlEscape(ctrlName)}</ctrl_name>
            <input_value>
                <input_time>{XmlEscape(inputTime)}</input_time>
                <input_data>{XmlEscape(inputData)}</input_data>
            </input_value>
        </ctrl_item>";
        }


        private string BuildUploadXml(string groupName, string fileName, string levelInfoXml, string ctrlItemXml)
        {
            return $@"
<file_group>{XmlEscape(groupName)}</file_group>
<filename>{XmlEscape(fileName)}</filename>
{levelInfoXml}
{ctrlItemXml}";
        }
        private string BuildSendXml(string spcServerAccount, string spcAlarmMail, string dataXml)
        {


            return $@"
<request>
    <identity>
        <account>{spcServerAccount}</account>
        <system_id>2</system_id>
    </identity>
    <parameter>
        <alarm_mail>{spcAlarmMail}</alarm_mail>
        <file_name>
            {dataXml}
        </file_name>
    </parameter>
</request>";
        }


        private SpcApiResult ParseSpcApiResult(string resultXml)
        {
            var xdoc = XDocument.Parse(resultXml);

            var exceptionElement = xdoc.Descendants().FirstOrDefault(x => x.Name.LocalName.Equals("exception", StringComparison.OrdinalIgnoreCase));

            var result = new SpcApiResult
            {
                Result = xdoc.Descendants().FirstOrDefault(z => z.Name.LocalName.Equals("result", StringComparison.OrdinalIgnoreCase))?.Value?.ToUpper().Trim(),
                ApiSn = xdoc.Descendants().FirstOrDefault(z => z.Name.LocalName.Equals("api_sn", StringComparison.OrdinalIgnoreCase))?.Value,
                AlarmMail = xdoc.Descendants().FirstOrDefault(z => z.Name.LocalName.Equals("alarm_mail", StringComparison.OrdinalIgnoreCase))?.Value,
                InputErr = xdoc.Descendants().FirstOrDefault(z => z.Name.LocalName.Equals("input_err", StringComparison.OrdinalIgnoreCase))?.Value,

                ExceptionCode = exceptionElement?.Element("code")?.Value,
                ExceptionMessage = exceptionElement?.Element("message")?.Value,

                Exceptions = exceptionElement?.Elements()
                    .Where(x => x.Name.LocalName.Equals("ctrl_item", StringComparison.OrdinalIgnoreCase))
                    .ToList() ?? new List<XElement>()
            };

            return result;
        }



        private SpcResultHistQc BuildSpcResultHistRecord(
            JsrSpcUploadInfo uploadInfo,
            SpcApiResult parsed,
            string fileName,
            string groupName,
            string ctrlName,
            string inputData,
            string now,
            decimal spcResultLinkSid)
        {
            var version = System.Reflection.Assembly.GetEntryAssembly()?.GetName().Version?.ToString() ?? "";
            var hostName = System.Environment.MachineName;
            var processName = System.Diagnostics.Process.GetCurrentProcess().ProcessName;
            var processPath = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName ?? "";
            var processInfo = $"{hostName}/{version}/{processName}({processPath})";
            if (processInfo.Length > 100)
                processInfo = processInfo.Substring(0, 100);
            return new SpcResultHistQc
            {
                SpcResultHistQcSid = _dCMateService.GetDBSid(),
                SpcFileName = fileName,
                FileType = "V",
                SpcGroupName = groupName,
                CtrlName = ctrlName,
                SpcResultLinkSid = spcResultLinkSid,
                ApiSn = parsed.ApiSn,
                AlarmMail = parsed.AlarmMail,
                SpcResult = parsed.Result,
                SpcInputErr = parsed.InputErr,
                Wo = uploadInfo.Wo,
                InputData = inputData,
                InputTime = now,
                JsrSpcUploadInfoSid = uploadInfo.JsrSpcUploadInfoSid,
                Process = processInfo,
            };
        }

        private void InsertSpcResultHist(
            WeyuDBContext db,
            JsrSpcUploadInfo uploadInfo,
            SpcApiResult parsed,
            string fileName,
            string groupName,
            string ctrlName,
            string inputData,
            string now,
            decimal spcResultLinkSid)
        {
            if (parsed.Result == "SUCCESS")
            {
                var record = BuildSpcResultHistRecord(uploadInfo, parsed, fileName, groupName, ctrlName, inputData, now, spcResultLinkSid);
                db.Insert(record);
            }
            else if (parsed.Result == "ERROR")
            {
                foreach (var ex in parsed.ExceptionItems)
                {
                    var record = BuildSpcResultHistRecord(uploadInfo, parsed, fileName, groupName, ex.CtrlName, inputData, now, spcResultLinkSid);
                    record.AlarmNo = ex.AlarmNo;
                    record.ErrId = ex.ErrId;
                    record.SpcInputErr = parsed.InputErr;
                    db.Insert(record);
                    InsertSpcViolations(db, ex, spcResultLinkSid, DateTime.Parse(now));
                }
            }
            else if (parsed.Result == "FAIL")
            {
                var ex = parsed.Exceptions.FirstOrDefault();
                var record = BuildSpcResultHistRecord(uploadInfo, parsed, fileName, groupName, ctrlName, inputData, now, spcResultLinkSid);
                if (ex != null)
                {
                    record.ErrorCode = ex.Element("code").ToStringSafe();
                    record.ErrorMessage = ex.Element("message").ToStringSafe();
                }
                db.Insert(record);
            }
            else
            {
                throw new Exception($"Unknown SPC result: {parsed.Result}");
            }
        }

        public void InsertSpcViolations(WeyuDBContext db, CtrlItem item, decimal spcResultLinkSid, DateTime now)
        {

            // ➤ OOS（Out of Spec）
            foreach (var oos in item.OosOccurrences)
            {
                db.Insert(new SpcResultHistOos
                {
                    SpcResultHistOosSid = _dCMateService.GetDBSid(),
                    SpcResultLinkSid = spcResultLinkSid,
                    CtrlName = item.CtrlName,
                    OosNo = oos.OosNo,
                    OosData = oos.OosData,
                    OosTime = oos.OosTime,
                    CreateTime = now
                });
            }

            // ➤ OOW（Out of Warning）
            foreach (var oow in item.OowOccurrences)
            {
                db.Insert(new SpcResultHistOow
                {
                    SpcResultHistOowSid = _dCMateService.GetDBSid(),
                    SpcResultLinkSid = spcResultLinkSid,
                    CtrlName = item.CtrlName,
                    OowNo = oow.OowNo,
                    OowData = oow.OowData,
                    OowTime = oow.OowTime,
                    CreateTime = now
                });
            }

            // ➤ OOC（Out of Control）
            foreach (var v in item.OocUpperViolations)
            {
                db.Insert(new SpcResultHistOoc
                {
                    SpcResultHistOocSid = _dCMateService.GetDBSid(),
                    SpcResultLinkSid = spcResultLinkSid,
                    CtrlName = item.CtrlName,
                    OocTime = item.OocTime,
                    OocType = "ooc_upper",
                    RuleNo = v.RuleNo,
                    RuleMsg = v.RuleMsg,
                    CreateTime = now
                });
            }

            foreach (var v in item.OocLowerViolations)
            {
                db.Insert(new SpcResultHistOoc
                {
                    SpcResultHistOocSid = _dCMateService.GetDBSid(),
                    SpcResultLinkSid = spcResultLinkSid,
                    CtrlName = item.CtrlName,
                    OocTime = item.OocTime,
                    OocType = "ooc_lower",
                    RuleNo = v.RuleNo,
                    RuleMsg = v.RuleMsg,
                    CreateTime = now
                });
            }

        }

        private bool AreAllItemsMatchingSpcFileCtrlInfos(List<JsrSpcUploadInfoItem> uploadInfoItems, List<SpcFileCtrlInfo> spcFileCtrlInfos)
        {

            var production = Convert.ToString(ConfigurationManager.AppSettings["Production"]).ToUpper();
            if (production != "Y")
            {

                LogInfo(message: $"偵錯模式檢查 SPC 項目是否完整 : ---------------開始");

                var unmatchedCtrlInfos = spcFileCtrlInfos
                .Where(ctrlInfo =>
                    ctrlInfo.EqpName != "" &&
                    !uploadInfoItems.Any(item => item.DcItemName == ctrlInfo.CtrlName))
                .ToList();
                foreach (var item in unmatchedCtrlInfos)
                {
                    LogInfo(message: $"     SPC 控制項 [{item.CtrlName}] 待收集。");
                }
                LogInfo(message: $"偵錯模式檢查 SPC 項目是否完整 : ---------------結束");

                return true;
            }
            else
            {
                // 比對 uploadInfoItems 是否全部滿足 spcFileCtrlInfos
                return uploadInfoItems.All(item =>
                    spcFileCtrlInfos.Any(ctrlInfo =>
                        ctrlInfo.CtrlName == item.DcItemName
                        && ctrlInfo.EqpName != ""));
            }
        }

        private List<SpcFileCtrlInfo> GetUnmatchedSpcFileCtrlInfos(List<JsrSpcUploadInfoItem> uploadInfoItems, List<SpcFileCtrlInfo> spcFileCtrlInfos)
        {
            // 過濾出不在 uploadInfoItems 中的 spcFileCtrlInfos
            return spcFileCtrlInfos.Where(ctrlInfo =>
                !uploadInfoItems.Any(item => item.DcItemName == ctrlInfo.CtrlName)).ToList();
        }
        private void AddUnmatchedSpcFileCtrlInfosToItems(JsrSpcUploadInfo uploadInfo, List<SpcFileCtrlInfo> spcFileCtrlInfos)
        {
            var unmatchedSpcFileCtrlInfos = GetUnmatchedSpcFileCtrlInfos(uploadInfo.Items, spcFileCtrlInfos);

            foreach (var unmatched in unmatchedSpcFileCtrlInfos)
            {
                uploadInfo.Items.Add(new JsrSpcUploadInfoItem
                {
                    JsrSpcUploadInfoSid = uploadInfo.JsrSpcUploadInfoSid,
                    DcItemName = unmatched.CtrlName,
                    DcItemValue = unmatched.CtrlSpec,
                    SpcItemValue = unmatched.CtrlSpec,
                    DataLinkSid = _dCMateService.GetDBSid(),
                    Lot = uploadInfo.Lot,
                    Wo = uploadInfo.Wo,
                    ReportTime = DateTime.Now,
                    ReportUser = "Test",
                    JsrSpcUploadInfoItemSid = _dCMateService.GetDBSid()
                });
            }
            LogInfo($"新增未匹配的 SPC 控制項: [{unmatchedSpcFileCtrlInfos.Count}] 至 uploadInfo.Items 中。");

        }

    }

}