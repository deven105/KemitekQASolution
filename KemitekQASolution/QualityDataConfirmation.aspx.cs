using NPOI.OpenXmlFormats.Dml;
using NPOI.SS.Formula.Functions;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Org.BouncyCastle.Tls.Crypto;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Transactions;
using System.Web;
using System.Web.Configuration;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml.Linq;
using WeyuCore_H5;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;
using WeyuSPCService;

namespace SPCQualitySystem
{

    public partial class QualityDataConfirmation : System.Web.UI.Page
    {
        #region Session Base
        public object this[string key]
        {
            get
            {
                string sessionKey = BuildSessionKey(key);
                return Session[sessionKey];
            }
            set
            {
                string sessionKey = BuildSessionKey(key);
                Session[sessionKey] = value;
            }
        }

        /// <summary>
        /// 建立 Session 中的唯一 Key，加上目前 Page 的路徑
        /// 確保不同頁面即使 key 一樣也互不干擾
        /// </summary>
        private string BuildSessionKey(string key)
        {
            string pagePath = Request.Path; // 例如 /KICQC/JSR_SPC/QualityDataConfirmation.aspx
            return $"{pagePath}:{key}";
        }
        #endregion

        #region 頁面屬性
        private int DCPeriodMinutes
        {
            get
            {
                if (this["DCPeriodMinutes"] == null)
                {
                    // 從 web.config 讀取設定，預設 30 分鐘
                    int periodMinutes = 30;
                    string configValue = ConfigurationManager.AppSettings["DCPeriodMinutes"];

                    if (!string.IsNullOrEmpty(configValue) && int.TryParse(configValue, out int parsedValue))
                    {
                        periodMinutes = parsedValue;
                    }

                    this["DCPeriodMinutes"] = periodMinutes;
                }
                return (int)this["DCPeriodMinutes"];
            }
            set
            {
                this["DCPeriodMinutes"] = value;
            }
        }
        private List<JsrProcFieldMapping> ProcFieldMapping
        {
            get
            {
                if (this["ProcFieldMapping"] == null)
                {
                    this["ProcFieldMapping"] = new List<JsrProcFieldMapping>();
                }
                return (List<JsrProcFieldMapping>)this["ProcFieldMapping"];
            }
            set
            {
                this["ProcFieldMapping"] = value;
            }
        }
        private List<DcData> DCDatas
        {
            get
            {
                if (this["DCDatas"] == null)
                {
                    this["DCDatas"] = new List<DcData>();
                }
                return (List<DcData>)this["DCDatas"];
            }
            set
            {
                this["DCDatas"] = value;
            }
        }

        private string KemitekHost
        {
            get
            {
                return ConfigurationManager.AppSettings["KemitekHost"];
            }
        }
        private List<JsrQcDcData> DCAllDatas
        {
            get
            {
                if (this["DCAllDatas"] == null)
                {
                    this["DCAllDatas"] = new List<DcData>();
                }
                return (List<JsrQcDcData>)this["DCAllDatas"];
            }
            set
            {
                this["DCAllDatas"] = value;
            }
        }
        private List<DcData> SelectedDCDatas
        {
            get
            {
                if (this["SelectedDCDatas"] == null)
                {
                    this["SelectedDCDatas"] = new List<DcData>();
                }
                return (List<DcData>)this["SelectedDCDatas"];
            }
            set
            {
                this["SelectedDCDatas"] = value;
            }
        }
        private List<JsrSpcUploadInfoItem> JsrSpcUploadInfoItems
        {
            get
            {
                if (this["JsrSpcUploadInfoItems"] == null)
                {
                    this["JsrSpcUploadInfoItems"] = new List<JsrSpcUploadInfoItem>();
                }
                return (List<JsrSpcUploadInfoItem>)this["JsrSpcUploadInfoItems"];
            }
            set
            {
                this["JsrSpcUploadInfoItems"] = value;
            }
        }
        private JsrSpcFilename JsrSpcFilename
        {
            get
            {
                if (this["JsrSpcFilename"] == null)
                {
                    return null;
                }
                return (JsrSpcFilename)this["JsrSpcFilename"];
            }
            set
            {
                this["JsrSpcFilename"] = value;
            }
        }
        private String UserID
        {
            get
            {
                if (this["UserID"] == null)
                {
                    return null;
                }
                return (String)this["UserID"];
            }
            set
            {
                this["UserID"] = value;
            }
        }
        private String GroupNames
        {
            get
            {
                if (this["GroupNames"] == null)
                {
                    return null;
                }
                return (String)this["GroupNames"];
            }
            set
            {
                this["GroupNames"] = value;
            }
        }
        private SpcFileCtrlInfo JsrSpcFileCtrlInfo
        {
            get
            {
                if (this["JsrSpcFileCtrlInfo"] == null)
                {
                    return null;
                }
                return (SpcFileCtrlInfo)this["JsrSpcFileCtrlInfo"];
            }
            set
            {
                this["JsrSpcFileCtrlInfo"] = value;
                if (value != null)
                {
                    if (KemitekHost == "JSR")
                    {
                        LCL = value.GetCtrlLcl();
                        UCL = value.GetCtrlUcl();
                    }
                    else
                    {
                        LCL = double.TryParse(value.CtrlLsl, out var lclValue) ? lclValue : double.NaN;
                        UCL = double.TryParse(value.CtrlUsl, out var uclValue) ? uclValue : double.NaN;
                    }
                }
            }
        }
        private double UCL
        {
            get
            {
                if (this["UCL"] == null)
                {
                    return double.NaN;
                }
                return (double)this["UCL"];
            }
            set
            {
                this["UCL"] = value;
                spanUcl.InnerText = double.IsNaN(value) ? "NA" : value.ToString();
            }
        }
        private double LCL
        {
            get
            {
                if (this["LCL"] == null)
                {
                    return double.NaN;
                }
                return (double)this["LCL"];
            }
            set
            {
                this["LCL"] = value;
                spanLcl.InnerText = double.IsNaN(value) ? "NA" : value.ToString();

            }
        }
        private JsrSpcUploadInfo SpcUploadInfo
        {
            get
            {
                if (this["SpcUploadInfo"] == null)
                {
                    return null;
                }
                return (JsrSpcUploadInfo)this["SpcUploadInfo"];
            }
            set
            {
                this["SpcUploadInfo"] = value;
            }
        }

        private EqpMaster EqpInfo
        {
            get
            {
                if (this["EqpInfo"] == null)
                {
                    return null;
                }
                return (EqpMaster)this["EqpInfo"];
            }
            set
            {
                this["EqpInfo"] = value;
            }
        }

        private WorkOrderMaster WoInfo
        {
            get
            {
                if (this["WoInfo"] == null)
                {
                    return null;
                }
                return (WorkOrderMaster)this["WoInfo"];
            }
            set
            {
                this["WoInfo"] = value;
            }
        }
        private string BatchNumber
        {
            get
            {
                if (this["BatchNumber"] == null)
                {
                    return null;
                }
                return (string)this["BatchNumber"];
            }
            set
            {
                this["BatchNumber"] = value;
            }
        }
        private string FullBatchNumber
        {
            get
            {
                if (this["FullBatchNumber"] == null)
                {
                    return null;
                }
                return (string)this["FullBatchNumber"];
            }
            set
            {
                this["FullBatchNumber"] = value;
            }
        }
        private string SPCGroup
        {
            get
            {
                if (Request["SPCGroup"] == null)
                {
                    return "";
                }
                return (string)Request["SPCGroup"];
            }
        }
        public bool MetalType
        {
            get
            {
                if (Request["Type"] == null)
                {
                    return false;
                }
                return Request["Type"].ToUpper() == "METAL";
            }
        }
        public bool HPLCType
        {
            get
            {
                if (Request["Type"] == null)
                {
                    return false;
                }
                return Request["Type"].ToUpper() == "HPLC";
            }
        }
        public bool ADJType
        {
            get
            {
                if (Request["Type"] == null)
                {
                    return false;
                }
                return Request["Type"].ToUpper() == "ADJ";
            }
        }
        public bool FILLType
        {
            get
            {
                if (Request["Type"] == null)
                {
                    return false;
                }
                return Request["Type"].ToUpper() == "FILL";
            }
        }
        public bool RawType
        {
            get
            {
                if (Request["Type"] == null)
                {
                    return false;
                }
                return Request["Type"].ToUpper() == "Raw";
            }
        }
        #endregion

        #region 頁面事件

        protected void Page_Load(object sender, EventArgs e)
        {
            RefreshSSOCookieIfExists();
            UserID = GetUserIdFromCookie();
            lblKemitekHost.Text = KemitekHost;
            if (!IsPostBack)
            {
                if (!string.IsNullOrEmpty(UserID))
                {
                    string userName = GetUserNameFromDB(UserID);
                    GroupNames = GetUserGroupFromDB(UserID);
                    litUserInfo.Text = $"<i class='fas fa-user-circle me-1'></i>{UserID} [{userName}][{GroupNames}]";
                    if (!GroupNames.Contains("JSR_QA") && !GroupNames.Contains("AGC_QA") && !GroupNames.Contains("ADMIN"))
                    {
                        gvSpcTransfer.Columns[8].Visible = false; // 隱藏強制完成欄位
                    }
                }
                else
                {
                    litUserInfo.Text = "<i class='fas fa-user-circle me-1'></i> 未登入";
                }

                /// <summary>
                /// 從 QueryString 取得 SPC 群組參數並設定頁面相關控制項的顯示與行為
                /// </summary>
                /// <remarks>
                /// 此方法會執行以下動作：
                /// 1. 從 QueryString["spcGroup"] 取得 SPC 群組名稱
                /// 2. 設定頁面標題與顯示文字
                /// 3. 根據不同的 SPC 群組類型調整控制項狀態：
                ///    - 洗槽水群組：修改按鈕文字，隱藏完成選項
                ///    - JSR-In Process 群組：隱藏完成選項
                /// </remarks>
                string spcGroup = Request.QueryString["spcGroup"];
                string title = Request.QueryString["Title"];
                if (!string.IsNullOrEmpty(spcGroup))
                {
                    // 設定 SPC 群組文字框與顯示標籤
                    txtSPCGroup.Text = spcGroup;
                    litSPCGroup.Text = title;

                    // 在頁面標題後加上 SPC 群組名稱
                    Title = Title + $" {spcGroup}";

                    /// <summary>
                    /// 針對洗槽水 SPC 群組的特殊設定
                    /// </summary>
                    /// <remarks>
                    /// 洗槽水群組具有以下特性：
                    /// - 修改完成按鈕文字為專用描述
                    /// - 取消勾選完成選項並隱藏該控制項
                    /// </remarks>
                    if (spcGroup.Contains("洗槽水"))
                    {
                        btnCompleteSPC.Text = "完成洗槽水 SPC 資料發送";
                        chkCompleteSpc.Checked = false;
                        chkCompleteSpc.Visible = false;
                    }

                    /// <summary>
                    /// 針對 JSR-In Process SPC 群組的特殊設定
                    /// </summary>
                    /// <remarks>
                    /// JSR-In Process 群組（即製程中品質控制）具有以下特性：
                    /// - 取消勾選完成選項並隱藏該控制項
                    /// - 此群組通常用於生產過程中的即時品質監控
                    /// </remarks>
                    if (spcGroup.Contains("JSR-In Process"))
                    {
                        chkCompleteSpc.Checked = false;
                        chkCompleteSpc.Visible = false;
                    }
                }

                //取得資料庫所有ProcFieldMapping
                this.DataBind();

                // 設定頁面載入時的焦點邏輯
                SetInitialFocus();
            }
            GetAllProcFieldMapping();

            // 設定選項卡顯示狀態
            SetTabVisibilityBasedOnMachineIP();
        }

        /// <summary>
        /// 設定頁面載入時的焦點邏輯
        /// 優先級：機台欄位 > 批號欄位（當機台已填入但批號為空時）
        /// </summary>
        private void SetInitialFocus()
        {
            string machineValue = txtMachine.Text.Trim();
            string batchValue = txtBatchNumber.Text.Trim();

            if (string.IsNullOrEmpty(machineValue))
            {
                // 機台欄位為空，設定焦點到機台欄位
                ScriptManager.RegisterStartupScript(this, GetType(), "setInitialFocus",
                    "setTimeout(function() { setFocusToMachine(); }, 100);", true);
            }
            else if (string.IsNullOrEmpty(batchValue))
            {
                // 機台欄位已填入但批號欄位為空，設定焦點到批號欄位
                ScriptManager.RegisterStartupScript(this, GetType(), "setInitialFocus",
                    "setTimeout(function() { setFocusToBatch(); }, 100);", true);
            }
        }

        private void GetAllProcFieldMapping()
        {
            // 已有快取，直接返回
            if (this["ProcFieldMapping"] != null && ((List<JsrProcFieldMapping>)this["ProcFieldMapping"]).Count > 0)
                return;

            try
            {
                using (WeyuDBContext db = new WeyuDBContext())
                {
                    string sql = "SELECT * FROM ZZ_JSR_PROC_FIELD_MAPPING ORDER BY ProcessName, VNumber";
                    ProcFieldMapping = db.QueryModels<JsrProcFieldMapping>(sql);
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "載入製程欄位對應資料失敗！");
            }
        }

        private string GetUserIdFromCookie()
        {
            HttpCookie cookie = Request.Cookies["SSO_User"];
            if (cookie != null)
            {
                return HttpUtility.UrlDecode(cookie.Value);
            }
            return null;
        }
        private string GetUserNameFromDB(string userId)
        {
            string userName = "未知使用者";
            string sql = "SELECT TOP 1 User_Name FROM SEC_USER WHERE ACCOUNT_NO = @userId";

            using (WeyuDBContext db = new WeyuDBContext())
            {
                var dt = db.GetTable(sql, new { userId = userId });
                if (dt != null && dt.Rows.Count > 0)
                {
                    userName = dt.Rows[0]["User_Name"].ToString();
                }
                else
                {
                    // 如果找不到使用者名稱，則使用 userId 作為名稱
                    userName = userId;
                }
            }

            return userName;
        }
        private string GetUserGroupFromDB(string userId)
        {
            string grpNames = "Unknow";
            string sql = @"SELECT secgroup.GROUP_NAME FROM SEC_USER secuser,SEC_USERGROUP secgroup,SEC_USERGROUP_USER_LIST secusers WHERE secuser.ACCOUNT_NO =  @userId 
                            and secuser.USER_SID=secusers.USER_SID and secusers.GROUP_SID=secgroup.GROUP_SID";

            using (WeyuDBContext db = new WeyuDBContext())
            {
                var dt = db.GetTable(sql, new { userId = userId });
                if (dt != null && dt.Rows.Count > 0)
                {
                    grpNames = string.Join(",", dt.AsEnumerable().Select(r => r["GROUP_NAME"].ToString()).ToArray());
                }
            }

            return grpNames;
        }
        private void RefreshSSOCookieIfExists()
        {
            HttpCookie cookie = Request.Cookies["SSO_User"];
            if (cookie != null)
            {
                cookie.Expires = DateTime.Now.AddMinutes(30); // 延長 30 分鐘
                cookie.Path = "/";
                // 若你之前有設 Domain（如用於跨站），這邊也要補上
                // cookie.Domain = ".yourdomain.com";

                Response.Cookies.Set(cookie);
            }

        }
        #endregion

        #region 機台與批號操作

        /// <summary>
        /// 機台文字輸入框變更事件
        /// </summary>
        protected void txtMachine_TextChanged(object sender, EventArgs e)
        {
            try
            {
                string machineCode = txtMachine.Text.Trim().ToUpper();

                if (string.IsNullOrEmpty(machineCode))
                {
                    // 如果機台代號為空，重設畫面狀態
                    ClearScreen();
                    lblMachineStatus.Text = "未綁定";
                    lblMachineStatus.CssClass = "status-badge status-waiting";
                    ttbMachineType.Text = string.Empty;
                    return;
                }

                ClearScreen();
                txtMachine.Text = machineCode;

                // 模擬後端檢查機台是否存在
                if (CheckMachineExists(machineCode))
                {

                    ttbMachineType.Text = EqpInfo.EqpName;
                    // 檢查機台是否已綁定批號
                    string boundBatch = GetBoundBatch(machineCode);

                    if (!string.IsNullOrEmpty(boundBatch))
                    {
                        boundBatch= boundBatch.Trim().ToUpper();
                        // 機台已綁定批號，顯示批號相關資訊
                        DisplayBoundBatchInfo(boundBatch);
                        lblMachineStatus.Text = "已綁定";
                        lblMachineStatus.CssClass = "status-badge status-complete";

                        pnlProductInfoSection.Visible = true;

                        // 啟用解綁按鈕，禁用綁定按鈕
                        btnUnbind.Visible = true;
                        btnSaveSPC.Visible = false; // 需要先選擇檢驗項目才啟用

                        // 啟用 SPC 檔名下拉選單
                        ddlSPCFileName.Enabled = true;
                        LoadSpcFileNames();
                    }
                    else
                    {
                        // 機台未綁定批號，要求使用者輸入批號
                        lblMachineStatus.Text = "未綁定";
                        lblMachineStatus.CssClass = "status-badge status-waiting";
                        txtBatchNumber.ReadOnly = false;


                        pnlProductInfoSection.Visible = false;

                        // 禁用按鈕
                        btnUnbind.Visible = false;
                        btnSaveSPC.Visible = false;

                    }
                }
                else
                {
                    throw new Exception($"機台{machineCode}不存在！");
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex);
                lblMachineStatus.Text = "錯誤";
                lblMachineStatus.CssClass = "status-badge status-error";
                pnlProductInfoSection.Visible = false;
            }
        }

        /// <summary>
        /// 查詢機台按鈕點擊事件
        /// </summary>
        protected void btnCheckMachine_Click(object sender, EventArgs e)
        {
            // 調用 txtMachine_TextChanged 方法以保持向後兼容性
            txtMachine_TextChanged(sender, e);
        }

        /// <summary>
        /// 批號文字框變更事件 - 整合原有的查詢按鈕功能
        /// </summary>
        protected void txtBatchNumber_TextChanged(object sender, EventArgs e)
        {
            try
            {
                string inputBatch = txtBatchNumber.Text.Trim().ToUpper();

                // 防止內容未變更時重複觸發
                if (string.IsNullOrEmpty(inputBatch))
                    return;

                // 直接調用原有的查詢批號邏輯
                btnCheckBatch_Click(sender, e);
                if (EqpInfo != null)
                    BindBatchToEqp(); // 自動觸發綁定操作
                if (DCDatas.Count > 0)
                    btnSaveSPC.Visible = true;
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "批號驗證失敗！\n" + ex.Message);
            }
        }

        /// <summary>
        /// 查詢批號按鈕點擊事件
        /// </summary>
        protected void btnCheckBatch_Click(object sender, EventArgs e)
        {
            try
            {
                txtBatchNumber.Text= txtBatchNumber.Text.Trim().ToUpper();
                string fullBatchNumber = txtBatchNumber.Text.Trim();
                if (lblSampleName.Text!="NA")
                    fullBatchNumber = txtBatchNumber.Text.Trim() + "-" + lblSampleName.Text;
                if (fullBatchNumber.Contains("-"))
                {
                    var parts = fullBatchNumber.Split('-');
                    BatchNumber = parts[0];
                    txtBatchNumber.Text = parts[0];
                    if (parts.Length > 1)
                    {
                        lblSampleName.Text = parts[1];
                    }
                    else
                    {
                        lblSampleName.Text = "NA";
                    }
                }
                else if (BatchNumber == fullBatchNumber && lblSampleName.Text != "")
                {
                    fullBatchNumber = BatchNumber + "-" + lblSampleName.Text;
                }
                else
                {
                    txtBatchNumber.Text = fullBatchNumber;
                    BatchNumber = fullBatchNumber;
                    lblSampleName.Text = "NA";
                }

                if (string.IsNullOrEmpty(fullBatchNumber))
                {
                    ShowClientMessage("請輸入批號！", MessageType.Error);
                    return;
                }
                if (SPCGroup.Contains("洗槽水") && lblSampleName.Text != "CL")
                {
                    throw new Exception("洗槽水批號必須包含樣品類型！請使用格式：批號-CL。");
                }
                // 後端檢查批號是否存在
                if (CheckBatchExists(BatchNumber))
                {
                    // 顯示批號相關資訊
                    DisplayBoundBatchInfo(fullBatchNumber);
                    LoadSpcFileNames();
                    // 啟用 SPC 檔名下拉選單
                    ddlSPCFileName.Enabled = true;
                    pnlProductInfoSection.Visible = true;

                }
                else
                {
                    ShowClientMessage("批號不存在！", MessageType.Error);

                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "批號驗證失敗失敗！\n" + ex.Message);
            }
        }
        /// <summary>
        /// 綁定批號按鈕點擊事件
        /// </summary>
        protected void btnBindBatch_Click(object sender, EventArgs e)
        {
            try
            {
                BindBatchToEqp();
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "綁定批號失敗！\n" + ex.Message);
            }
        }

        private void BindBatchToEqp()
        {
            string machineCode = txtMachine.Text.Trim();
            string batchNumber = txtBatchNumber.Text.Trim();
            if (lblSampleName.Text != "NA" && lblSampleName.Text != "")
                batchNumber = txtBatchNumber.Text.Trim() + "-" + lblSampleName.Text;
            if (string.IsNullOrEmpty(machineCode) || string.IsNullOrEmpty(batchNumber))
            {
                ShowClientMessage("機台代號和批號不能為空！", MessageType.Error);
                return;
            }

            // 模擬後端執行綁定操作
            if (BindBatchToMachine(machineCode, batchNumber))
            {
                // 更新按鈕狀態
                btnUnbind.Visible = true;
                btnSaveSPC.Visible = false; // 需要先選擇檢驗項目才啟用

                // 綁定成功，更新 UI
                lblMachineStatus.Text = "已綁定";
                lblMachineStatus.CssClass = "status-badge status-complete";

                ShowClientMessage("批號 " + batchNumber + " 已成功綁定到機台 " + machineCode + "。", MessageType.Success);
            }
            else
            {
                ShowClientMessage("綁定失敗！請稍後再試。", MessageType.Error);
            }
        }

        /// <summary>
        /// 解除綁定按鈕點擊事件
        /// </summary>
        protected void btnUnbind_Click(object sender, EventArgs e)
        {
            try
            {
                string machineCode = txtMachine.Text.Trim();
                string batchNumber = txtBatchNumber.Text.Trim();

                if (string.IsNullOrEmpty(machineCode))
                {
                    ShowClientMessage("機台代號不能為空！", MessageType.Error);
                    return;
                }

                // 模擬後端執行解綁操作
                if (UnbindBatchFromMachine(machineCode))
                {
                    // 解綁成功，更新 UI
                    lblMachineStatus.Text = "未綁定";
                    lblMachineStatus.CssClass = "status-badge status-waiting";
                    pnlProductInfoSection.Visible = false;


                    // 開放批號輸入框
                    txtBatchNumber.ReadOnly = false;
                    txtBatchNumber.Text = "";
                    lblSampleName.Text = "";
                    BatchNumber = null;

                    // 更新按鈕狀態
                    btnUnbind.Visible = false;

                    btnSaveSPC.Visible = false;

                    // 清空 DC 資料表格
                    DCAllDatas = new List<JsrQcDcData>();
                    DCDatas = new List<DcData>();
                    gvDcData.DataSource = DCDatas;
                    gvDcData.DataBind();
                    ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);
                    ShowClientMessage("批號 " + batchNumber + " 已成功從機台 " + machineCode + " 解除綁定。", MessageType.Success);

                }
                else
                {
                    ShowClientMessage("解除綁定失敗！請稍後再試。", MessageType.Error);
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "解除綁定失敗！請稍後再試。\n" + ex.Message);
            }
        }

        /// <summary>
        /// 重設按鈕點擊事件
        /// </summary>
        protected void btnReset_Click(object sender, EventArgs e)
        {
            ClearScreen();

            ShowClientMessage("頁面已重設。", MessageType.Info);
        }
        /// <summary>
        /// 會將 SPC 檔案主檔的狀態，由處理中PROCESS 改為待傳輸 WAIT_COMPLETE，內容
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        protected void btnCompleteSPC_Click(object sender, EventArgs e)
        {
            try
            {
                if (SpcUploadInfo != null)
                {
                    using (WeyuDBContext db = new WeyuDBContext())
                    {
                        using (TransactionScope tsc = new TransactionScope())
                        {
                            if (chkCompleteSpc.Checked)
                                SpcUploadInfo.JsrSpcSummaryFlag = "FORCE_COMPLETE";
                            else
                                SpcUploadInfo.JsrSpcSummaryFlag = "WAIT_COMPLETE";
                            db.Update(SpcUploadInfo);
                            foreach (var item in JsrSpcUploadInfoItems)
                            {
                                if (item.ReportUser == "Function")
                                {
                                    item.ReportUser = "EvalFunc";
                                    db.Insert(item);
                                }
                            }
                            tsc.Complete();
                        }
                        
                        if (!SPCGroup.Contains("洗槽水"))
                        {
                            ShowClientMessage($"已完成SPC資料收集，等待傳輸。" + ((chkCompleteSpc.Checked) ? "以及完成本輪 SPC 資料收集。" : ""), MessageType.Success);
                        }
                        else
                        {
                            DCMateService _dCMateSrv = DCMateService.CretaeInstance();
                            JSRService _jsrService = JSRService.CretaeInstance();

                            SpcUploadInfo = _jsrService.GetOrCreateSpcUploadInfoByLot(WoInfo, JsrSpcFilename, this.User.Identity.Name, _dCMateSrv.GetDBTime());
                            if (SpcUploadInfo != null)
                            {
                                var uploadItems = _jsrService.GetSpcWaitUploadInfoItems(SpcUploadInfo);
                                // 排除已經發送過 SPC 的項目
                                var itemsToUpload = uploadItems.Where(item => item.SendSPCTime == null).ToList();
                                var excludedCount = uploadItems.Count - itemsToUpload.Count;
                                if (excludedCount > 0)
                                {
                                    ShowClientMessage($"批號 {BatchNumber} - 洗槽水排除 {excludedCount} 個已發送的 SPC 項目", MessageType.Info);
                                }
                                SpcUploadInfo.Items.AddRange(itemsToUpload);
                            }
                            var spcUpoader = new SpcUploader(db);
                            spcUpoader.UploadSPC(SpcUploadInfo);
                            ShowClientMessage($"已完成洗槽水SPC資料收集，並即時傳輸 SPC。" + ((chkCompleteSpc.Checked) ? "以及完成本輪 SPC 資料收集。" : ""), MessageType.Success);
                        }
                    }
                    LoadSpcTransferData();
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "SPC資料收集標註完成失敗！\n" + ex.Message);
            }

        }
        #endregion

        #region SPC 相關操作

        /// <summary>
        /// SPC 檔名下拉選單變更事件
        /// </summary>
        protected void ddlSPCFileName_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                string selectedFileName = ddlSPCFileName.SelectedValue;

                if (!string.IsNullOrEmpty(selectedFileName))
                {
                    JSRService _jsrSerive = JSRService.CretaeInstance();
                    JsrSpcFilename = _jsrSerive.GetSPCFileInfo(txtSPCGroup.Text.Trim(), selectedFileName);

                    // 啟用檢驗項目下拉選單
                    ddlInspectionItem.Enabled = true;
                    // 載入檢驗項目列表
                    LoadInspectionItems(selectedFileName);

                    LoadSpcTransferData();

                    ddlTargetSpcFile.Items.Clear();
                    ddlTargetSpcFile.Items.Add(new ListItem("-- 請選擇 --", ""));
                    // 將所有項目加到 ddlTargetSpcFile，除了目前選中的項目
                    foreach (ListItem item in ddlSPCFileName.Items)
                    {
                        if (item.Value != selectedFileName && !string.IsNullOrEmpty(item.Value))
                        {
                            ddlTargetSpcFile.Items.Add(new ListItem(item.Text, item.Value));
                        }
                    }

                    gvSpcUpload.DataSource = null;
                    gvSpcUpload.DataBind();

                    if (txtBatchNumber.Text.Trim() != "")
                        LoadSPCUploadInfo(txtBatchNumber.Text.Trim(), txtSPCGroup.Text.Trim(), selectedFileName);
                }
                else
                {
                    ddlTargetSpcFile.Items.Clear();
                    ddlTargetSpcFile.Items.Add(new ListItem("-- 請選擇 --", ""));

                    ddlInspectionItem.Enabled = false;
                    ddlInspectionItem.Items.Clear();
                    ddlInspectionItem.Items.Add(new ListItem("-- 請選擇 --", ""));

                    // 清空 DC 資料表格
                    DCDatas = new List<DcData>();
                    DCAllDatas = new List<JsrQcDcData>();
                    gvDcData.DataSource = DCDatas;
                    gvDcData.DataBind();


                    ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);

                    // 禁用儲存按鈕
                    btnSaveSPC.Visible = false;
                }
                // 載入層別資訊
                LoadLayerInfo(txtBatchNumber.Text);


            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "載入 SPC 檔名失敗！\n" + ex.Message);
            }
        }
        private void LoadSPCUploadInfo(string batchNumber, string spcGroup, string fileName)
        {
            JSRService _jSRSrv = JSRService.CretaeInstance();


            var spcUploadInfos = _jSRSrv.GetSpcUploadInfosByLot(batchNumber, spcGroup, fileName, "COMPLETE");

            if (spcUploadInfos.Count > 0)
            {
                gvSpcUpload.DataSource = spcUploadInfos;
                gvSpcUpload.DataBind();
            }
        }
        /// <summary>
        /// 檢驗項目下拉選單變更事件
        /// </summary>
        protected void ddlInspectionItem_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (EqpInfo == null)
                {
                    ShowClientMessage("請先選擇機台！", MessageType.Error);
                    return;
                }


                string ctrlName = ddlInspectionItem.SelectedValue;
                JSRService _jSRSrv = JSRService.CretaeInstance();

                if (!string.IsNullOrEmpty(ctrlName))
                {
                    string batchNumber = txtBatchNumber.Text.Trim();
                    JsrSpcFileCtrlInfo = _jSRSrv.GetSPCControlInfo(txtSPCGroup.Text.Trim(), ddlSPCFileName.SelectedValue, ctrlName);

                    // 檢查是否為手動輸入模式
                    if (JsrSpcFileCtrlInfo != null)
                    {
                        if (JsrSpcFileCtrlInfo.InputMode == "MANUAL")
                        {
                            // 顯示手動輸入區域
                            ShowManualInputPanel();

                            // 初始化手動輸入的 DCDatas 集合
                            InitializeManualDCDatas();
                        }
                        else
                        {
                            // 隱藏手動輸入區域，載入 DC 資料
                            pnlManualInput.Visible = false;
                            LoadDcData(FullBatchNumber, JsrSpcFileCtrlInfo);
                        }

                        //檢查批號樣本名稱
                        string formula = Convert.ToString(JsrSpcFileCtrlInfo.Formula);
                        if (SPCGroup.Contains("JSR-In Process") && !string.IsNullOrEmpty(formula) && lblSampleName.Text != formula)
                        {
                            throw new Exception($"IPQC {JsrSpcFileCtrlInfo.CtrlName} 批號名稱必須包含樣品類型！請使用指定批號格式樣本：批號-{formula}。");
                        }
                    }

                    if (EqpInfo.EqpNo == "Q02-7")
                    {
                        if (ddlInspectionItem.SelectedIndex > 1)
                            btnSaveSPC.Visible = false;
                        else
                            btnSaveSPC.Visible = true;
                    }


                }
                else
                {
                    // 清空所有內容
                    ClearDCDataAndUI();
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "載入檢驗項目失敗！\n" + ex.Message);
            }
        }
        /// <summary>
        /// 顯示手動輸入面板並設定相關欄位
        /// </summary>
        private void ShowManualInputPanel()
        {
            pnlManualInput.Visible = true;

            // 設定管制限值
            txtManualLSL.Text = Convert.ToString(LCL);
            txtManualUSL.Text = Convert.ToString(UCL);
            litManualUnit.Text = JsrSpcFileCtrlInfo.CtrlUnit ?? "--";

            // 清空輸入欄位
            txtManualValue.Text = string.Empty;
            txtManualRemark.Text = string.Empty;

            // 設定參數描述
            SetParaDescription(JsrSpcFileCtrlInfo.CtrlName, EqpInfo.EqpName);

            // 獲取並設定所需取樣數量
            var sampleSize = GetParaSampleSize(JsrSpcFileCtrlInfo, EqpInfo.EqpName);
            hdnRequiredSampleCount.Value = sampleSize.ToString();
            litRequiredCount.Text = sampleSize.ToString();
        }

        /// <summary>
        /// 初始化手動輸入的 DCDatas 集合
        /// </summary>
        private void InitializeManualDCDatas()
        {
            DCAllDatas = new List<JsrQcDcData>();
            DCDatas = new List<DcData>();
            gvDcData.DataSource = DCDatas;
            gvDcData.DataBind();
            ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);

            // 初始化統計和按鈕狀態
            UpdateManualInputStats();
            UpdateDeleteButtonVisibility();
        }

        /// <summary>
        /// 手動刪除數據按鈕點擊事件
        /// </summary>
        protected void btnDeleteManualData_Click(object sender, EventArgs e)
        {
            try
            {
                // 獲取選中的項目
                List<int> selectedSeqs = new List<int>();

                foreach (GridViewRow row in gvDcData.Rows)
                {
                    CheckBox chkSelect = (CheckBox)row.FindControl("chkSelect");
                    HiddenField hdnDcId = (HiddenField)row.FindControl("hdnDcId");

                    if (chkSelect != null && chkSelect.Checked && hdnDcId != null)
                    {
                        selectedSeqs.Add(Convert.ToInt32(hdnDcId.Value));
                    }
                }

                if (selectedSeqs.Count == 0)
                {
                    ShowClientMessage("請選擇要刪除的數據項目！", MessageType.Warning);
                    return;
                }

                // 從 DCDatas 集合中移除選中的項目
                int removedCount = 0;
                foreach (int seq in selectedSeqs)
                {
                    var itemToRemove = DCDatas.FirstOrDefault(d => d.Seq == seq);
                    if (itemToRemove != null)
                    {
                        DCDatas.Remove(itemToRemove);
                        removedCount++;
                    }
                }

                // 重新編號序列
                for (int i = 0; i < DCDatas.Count; i++)
                {
                    DCDatas[i].Seq = i + 1;
                }

                // 重新綁定表格
                gvDcData.DataSource = DCDatas;
                gvDcData.DataBind();

                // 更新統計和按鈕狀態
                UpdateManualInputStats();
                UpdateDeleteButtonVisibility();
                // 自動勾選指定數量的 OK 資料
                AutoSelectDcData(JsrSpcFileCtrlInfo.SampleSize ?? 1);

                // 重新計算選擇統計
                ScriptManager.RegisterStartupScript(this, GetType(), "updateStats", "updateSelectionStats(); updateManualStats();updateSelectedCount();", true);

                ShowClientMessage($"已成功刪除 {removedCount} 筆數據", MessageType.Success);
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "刪除手動數據失敗！\n" + ex.Message);
            }
        }
        protected void btnAddManualData_Click(object sender, EventArgs e)
        {
            try
            {
                string valueText = txtManualValue.Text.Trim();

                if (string.IsNullOrEmpty(valueText))
                {
                    ShowClientMessage("請輸入測量值！", MessageType.Error);
                    return;
                }

                if (!double.TryParse(valueText, out double measuredValue))
                {
                    ShowClientMessage("測量值格式不正確！", MessageType.Error);
                    return;
                }

                // 取得管制限值
                double lowerLimit = LCL;
                double upperLimit = UCL;

                // 執行單位轉換（如果需要）
                double spcValue = measuredValue;
                if (JsrSpcFileCtrlInfo.CtrlUnit != "--" && JsrSpcFileCtrlInfo.CtrlUnit != litManualUnit.Text)
                {
                    if (EqpInfo.EqpNo != "Q02-7" && EqpInfo.EqpNo != "Q02-8")
                    {
                        var convertSrv = new UnitConversionService();
                        spcValue = convertSrv.ConvertUnit(litManualUnit.Text, JsrSpcFileCtrlInfo.CtrlUnit, measuredValue);
                    }
                }

                // 建立新的 DcData 物件
                var newDcData = new DcData
                {
                    DcDataSID = DCMateService.CretaeInstance().GetDBSid(), // 產生唯一ID
                    Seq = DCDatas.Count + 1,
                    ControlItem = JsrSpcFileCtrlInfo.CtrlName,
                    Unit = litManualUnit.Text,
                    LowerLimit = lowerLimit,
                    UpperLimit = upperLimit,
                    Machine = txtMachine.Text,
                    ParamDesc = JsrSpcFileCtrlInfo.Description,
                    MeasuredValue = measuredValue,
                    DcTime = DateTime.Now.ToString("yyyy/M/d H:mm:ss"),
                    SpcValue = spcValue,
                    Result = GetResult(spcValue, lowerLimit, upperLimit)
                };

                // 加入到 DCDatas 集合
                DCDatas.Add(newDcData);

                // 重新綁定表格
                gvDcData.DataSource = DCDatas;
                gvDcData.DataBind();

                // 更新統計和按鈕狀態
                UpdateManualInputStats();
                UpdateDeleteButtonVisibility();

                // 清空輸入欄位
                txtManualValue.Text = string.Empty;
                txtManualRemark.Text = string.Empty;
                // 自動勾選指定數量的 OK 資料
                AutoSelectDcData(JsrSpcFileCtrlInfo.SampleSize ?? 1);
                btnSaveSPC.Visible = true;
                // 重新計算選擇統計
                ScriptManager.RegisterStartupScript(this, GetType(), "updateStats", "updateSelectionStats(); updateManualStats();updateSelectedCount();", true);

                ShowClientMessage($"已成功加入測量值 {measuredValue}，結果：{newDcData.Result}", MessageType.Success);
                btnSaveSPC_Click(btnSaveSPC, null);
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "加入手動數據失敗！\n" + ex.Message);
            }
        }

        /// <summary>
        /// 更新手動輸入統計資訊
        /// </summary>
        private void UpdateManualInputStats()
        {
            if (DCDatas.Count > 0)
            {
                pnlManualStats.Visible = true;

                int okCount = DCDatas.Count(d => d.Result == "OK");
                int ngCount = DCDatas.Count(d => d.Result == "NG");

                // 使用 JavaScript 更新統計
                string script = $@"
            document.getElementById('manualDataCount').textContent = '{DCDatas.Count}';
            document.getElementById('okCount').textContent = '{okCount}';
            document.getElementById('ngCount').textContent = '{ngCount}';
        ";
                ScriptManager.RegisterStartupScript(this, GetType(), "updateManualStats", script, true);
            }
            else
            {
                pnlManualStats.Visible = false;
            }
        }

        /// <summary>
        /// 更新刪除按鈕的可見性
        /// </summary>
        private void UpdateDeleteButtonVisibility()
        {
            // 當有手動輸入的數據時才顯示刪除按鈕
            btnDeleteManualData.Visible = (DCDatas.Count > 0);
        }
        private void ClearDCDataAndUI()
        {
            // 隱藏手動輸入面板
            pnlManualInput.Visible = false;

            // 清空 DC 資料表格
            gvDcData.DataSource = null;
            gvDcData.DataBind();
            ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);

            // 重設取樣數量
            hdnRequiredSampleCount.Value = "0";
            litRequiredCount.Text = "0";

            // 隱藏參數描述
            lblParaDescr.Visible = false;
            lblParaDescr.Text = "";

            // 禁用儲存按鈕
            btnSaveSPC.Visible = false;
        }
        /// <summary>
        /// 儲存 SPC 彙整資料按鈕點擊事件
        /// </summary>
        protected void btnSaveSPC_Click(object sender, EventArgs e)
        {
            try
            {
                // 獲取選中的 DC 資料 ID
                SelectedDCDatas = new List<DcData>();

                foreach (GridViewRow row in gvDcData.Rows)
                {
                    CheckBox chkSelect = (CheckBox)row.FindControl("chkSelect");
                    HiddenField hdnDcId = (HiddenField)row.FindControl("hdnDcId");

                    if (chkSelect.Checked)
                    {
                        SelectedDCDatas.Add(DCDatas.First(p => p.Seq == Convert.ToInt16(hdnDcId.Value)));
                    }
                }

                if (SelectedDCDatas.Count == 0)
                {
                    ShowClientMessage("請選擇至少一筆 DC 資料！", MessageType.Error);
                    return;
                }
                // 建立字典來存儲每個檢驗項目的DC數據
                var inspectionItemGroups = new Dictionary<string, List<DcData>>();
                // 將目前選中的檢驗項目和其對應的DC數據加入字典
                string currentInspectionItem = ddlInspectionItem.SelectedItem.Text;
                inspectionItemGroups[currentInspectionItem] = SelectedDCDatas;
                // Q02-7 機台且選擇 0.1 um 檢驗項目的特殊處理
                if (EqpInfo.EqpNo == "Q02-7" && ddlInspectionItem.SelectedIndex == 1)
                {
                    ProcessQ027AdditionalItems(inspectionItemGroups);
                }


                string batchNumber = txtBatchNumber.Text.Trim();
                string inspectionItem = ddlInspectionItem.SelectedItem.Text;
                string fileName = ddlSPCFileName.SelectedItem.Text;

                // 模擬後端儲存 SPC 彙整資料
                if (SaveSPCData(batchNumber, inspectionItemGroups))
                {
                    // 更新 SPC 轉發表格
                    LoadSpcTransferData();
                    LoadDcData(FullBatchNumber, JsrSpcFileCtrlInfo);
                    btnUnbind_Click(btnUnbind, null); // 解除綁定以清除狀態
                    // 啟用轉發按鈕
                    btnTransferSPC.Enabled = true;
                    txtBatchNumber.Text = batchNumber;
                    txtMachine.Text = "";
                    btnCheckBatch_Click(btnCheckBatch, null); // 重新檢查批號狀態
                    if (inspectionItemGroups.Count > 1)
                    {
                        int totalProcessedItems = inspectionItemGroups.Values.Sum(list => list.Count);
                        ShowClientMessage($"Q02-7 額外檢驗項目儲存SPC完成：共處理 {inspectionItemGroups.Count} 個檢驗項目，{totalProcessedItems} 筆資料。", MessageType.Info);
                    }
                    ShowClientMessage("SPC 彙整資料已成功儲存。", MessageType.Success);
                    ScriptManager.RegisterStartupScript(this, this.GetType(), "clickTab", "$('a[href=\"#tab-spc-wait-transfer\"]').click();", true);
                }
                else
                {
                    ShowClientMessage("儲存 SPC 彙整資料失敗！請稍後再試。", MessageType.Error);
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "儲存 SPC 彙整資料失敗！\n" + ex.Message);
            }
        }

        /// <summary>
        /// 處理 Q02-7 機台 0.1 um 檢驗項目的額外項目處理
        /// </summary>
        private void ProcessQ027AdditionalItems(Dictionary<string, List<DcData>> inspectionItemGroups)
        {
            try
            {
                JSRService _jSRSrv = JSRService.CretaeInstance();
                TimeSpan lastMinutes = TimeSpan.FromMinutes(DCPeriodMinutes);

                // 獲取當前選中項目的批次ID列表
                var selectedBatchIds = SelectedDCDatas.Select(d => d.Batch).Distinct().ToList();



                // 遍歷下拉選單中第一項以外的檢驗項目
                for (int i = 2; i < ddlInspectionItem.Items.Count; i++)
                {
                    string otherInspectionItem = ddlInspectionItem.Items[i].Value;

                    // 獲取其他檢驗項目的SPC控制資訊
                    var otherSpcFileCtrlInfo = _jSRSrv.GetSPCControlInfo(txtSPCGroup.Text.Trim(), ddlSPCFileName.SelectedValue, otherInspectionItem);


                    if (otherSpcFileCtrlInfo != null)
                    {
                        var otherLCL = otherSpcFileCtrlInfo.GetCtrlLcl();
                        var otherUCL = otherSpcFileCtrlInfo.GetCtrlUcl();
                        if (KemitekHost == "AGC")
                        {
                            otherLCL = double.TryParse(otherSpcFileCtrlInfo.CtrlLsl, out var lclValue) ? lclValue : double.NaN;
                            otherUCL = double.TryParse(otherSpcFileCtrlInfo.CtrlUsl, out var uclValue) ? uclValue : double.NaN;
                        }
                        // 為當前檢驗項目建立數據列表
                        var currentInspectionDatas = new List<DcData>();

                        // 為每個選中的批次ID查找對應的DC數據
                        foreach (string batchId in selectedBatchIds)
                        {
                            // 使用GetLotDcDatasBySPC查找對應的JsrQcDcData
                            var correspondingDcDatas = _jSRSrv.GetLotDcDatasByBatch(batchId, EqpInfo, otherSpcFileCtrlInfo, lastMinutes, 1);

                            // 轉換JsrQcDcData為DCData並加入當前檢驗項目的數據列表
                            foreach (var jsrQcDcData in correspondingDcDatas)
                            {
                                var convertedDcData = ConvertJsrQcDcDataToDcData(jsrQcDcData, otherSpcFileCtrlInfo, currentInspectionDatas.Count + 1);

                                // 檢查是否已存在相同的DC數據（避免重複）
                                if (!currentInspectionDatas.Any(d => d.DcDataSID == convertedDcData.DcDataSID))
                                {
                                    currentInspectionDatas.Add(convertedDcData);
                                }
                            }
                        }

                        // 如果有找到該檢驗項目的數據，進行管制限驗證
                        if (currentInspectionDatas.Count > 0)
                        {
                            // 驗證資料是否在管制限內
                            ValidateDataWithinControlLimits(currentInspectionDatas, otherLCL, otherUCL, otherInspectionItem);

                            inspectionItemGroups[otherInspectionItem] = currentInspectionDatas;
                        }
                    }
                }


                if (inspectionItemGroups.Count > 0)
                {
                    int totalProcessedItems = inspectionItemGroups.Values.Sum(list => list.Count);
                    ShowClientMessage($"Q02-7 額外檢驗項目彙整完成：共彙整 {inspectionItemGroups.Count} 個檢驗項目，{totalProcessedItems} 筆資料。", MessageType.Info);
                }
                else
                {
                    ShowClientMessage("Q02-7 未找到其他檢驗項目的對應資料。", MessageType.Warning);
                }
            }
            catch (Exception ex)
            {
                throw new Exception("處理 Q02-7 額外檢驗項目時發生錯誤！\n" + ex.Message, ex);
            }
        }

        /// <summary>
        /// 驗證資料是否在管制限內
        /// </summary>
        /// <param name="dcDataList">要驗證的 DC 資料列表</param>
        /// <param name="lowerLimit">下管制限 (LCL)</param>
        /// <param name="upperLimit">上管制限 (UCL)</param>
        /// <param name="inspectionItemName">檢驗項目名稱</param>
        private void ValidateDataWithinControlLimits(List<DcData> dcDataList, double lowerLimit, double upperLimit, string inspectionItemName)
        {
            if (dcDataList == null || !dcDataList.Any())
            {
                return;
            }

            // 過濾掉 NaN 值的 SPC 數據
            var validSpcValues = dcDataList
                .Where(d => !double.IsNaN(d.SpcValue) && !double.IsInfinity(d.SpcValue))
                .Select(d => d.SpcValue)
                .ToList();

            if (!validSpcValues.Any())
            {
                throw new InvalidOperationException($"檢驗項目 '{inspectionItemName}' 沒有有效的測量數據（所有數據都是 NaN 或無效值）");
            }

            // 計算平均值
            double averageValue = validSpcValues.Average();

            // 建立超規資料清單
            var outOfSpecData = new List<string>();

            // 檢查下管制限（排除 NaN）
            if (!double.IsNaN(lowerLimit) && !double.IsInfinity(lowerLimit))
            {
                if (averageValue < lowerLimit)
                {
                    outOfSpecData.Add($"平均值 {averageValue:F4} 低於下管制限 {lowerLimit:F4}");
                }
            }

            // 檢查上管制限（排除 NaN）
            if (!double.IsNaN(upperLimit) && !double.IsInfinity(upperLimit))
            {
                if (averageValue > upperLimit)
                {
                    outOfSpecData.Add($"平均值 {averageValue:F4} 超過上管制限 {upperLimit:F4}");
                }
            }

            // 如果有超規情況，拋出詳細異常
            if (outOfSpecData.Any())
            {
                var detailInfo = new List<string>
                {
                    $"檢驗項目：{inspectionItemName}",
                    $"資料筆數：{validSpcValues.Count}",
                    $"平均值：{averageValue:F4}",
                    $"下管制限：{(double.IsNaN(lowerLimit) ? "未設定" : lowerLimit.ToString("F4"))}",
                    $"上管制限：{(double.IsNaN(upperLimit) ? "未設定" : upperLimit.ToString("F4"))}",
                    "超規詳情："
                };

                detailInfo.AddRange(outOfSpecData.Select(info => $"  - {info}"));

                // 加入個別資料點資訊
                detailInfo.Add("個別資料點：");
                for (int i = 0; i < Math.Min(validSpcValues.Count, 10); i++) // 最多顯示10筆
                {
                    var dcData = dcDataList.Where(d => !double.IsNaN(d.SpcValue)).Skip(i).First();
                    string status = GetResult(dcData.SpcValue, lowerLimit, upperLimit);
                    detailInfo.Add($"  第{i + 1}筆：{dcData.SpcValue:F4} ({dcData.DcTime}) - {(string.IsNullOrEmpty(status) ? "OK" : status)}");
                }

                if (validSpcValues.Count > 10)
                {
                    detailInfo.Add($"  ...共{validSpcValues.Count}筆資料");
                }

                string errorMessage = string.Join("\n", detailInfo);
                throw new InvalidOperationException($"Q02-7 額外檢驗項目管制限驗證失敗：\n{errorMessage}");
            }

            // 記錄驗證成功的資訊
            ShowClientMessage($"檢驗項目 '{inspectionItemName}' 平均值 {averageValue:F4} 通過管制限驗證（共 {validSpcValues.Count} 筆有效資料）", MessageType.Info);
        }

        /// <summary>
        /// 將 JsrQcDcData 轉換為 DcData
        /// </summary>
        /// <param name="jsrQcData">原始的 JsrQcDcData 對象</param>
        /// <param name="spcFileCtrlInfo">SPC 檔案控制資訊</param>
        /// <param name="seq">序列號</param>
        /// <returns>轉換後的 DcData 對象</returns>
        private DcData ConvertJsrQcDcDataToDcData(JsrQcDcData jsrQcData, SpcFileCtrlInfo spcFileCtrlInfo, int seq)
        {
            // 將數值轉換
            double convertedValue = Convert.ToDouble(jsrQcData.DcValue.Replace("%", ""));
            double measuredValue = Convert.ToDouble(jsrQcData.DcValue.Replace("%", ""));

            // 執行單位轉換（如果需要）
            if (spcFileCtrlInfo.CtrlUnit != "--" && spcFileCtrlInfo.CtrlUnit.ToLower() != "counts/ml" && jsrQcData.Unit != spcFileCtrlInfo.CtrlUnit)
            {
                if (EqpInfo.EqpNo != "Q02-7" && EqpInfo.EqpNo != "Q02-8")
                {
                    var convertSrv = new UnitConversionService();
                    convertedValue = convertSrv.ConvertUnit(jsrQcData.Unit, spcFileCtrlInfo.CtrlUnit, measuredValue);
                }
            }

            double spcValue = FormatValue(convertedValue.ToString(),2);
            double upperLimit = !double.IsNaN(UCL) ? UCL : (spcFileCtrlInfo.CtrlUsl == "--" ? double.NaN : UCL);
            double lowerLimit = !double.IsNaN(LCL) ? LCL : (spcFileCtrlInfo.CtrlLsl == "--" ? double.NaN : LCL);

            var dcData = new DcData
            {
                DcDataSID = jsrQcData.DcDataSID,
                Seq = seq,
                Batch = jsrQcData.Batch,
                Parameter = jsrQcData.Parameter,
                ControlItem = spcFileCtrlInfo.CtrlName,
                Unit = jsrQcData.Unit,
                UpperLimit = upperLimit,
                LowerLimit = lowerLimit,
                Machine = txtMachine.Text,
                ParamDesc = spcFileCtrlInfo.Description,
                MeasuredValue = Convert.ToDouble(jsrQcData.DcValue.Replace("%", "")),
                DcTime = jsrQcData.DcTime,
                SpcValue = spcValue,
                ProcessName = jsrQcData.ProcessName,
                Result = GetResult(spcValue, lowerLimit, upperLimit)
            };

            return dcData;
        }
        private static double FormatValue(string inputData, int precision)
        {
            if (decimal.TryParse(inputData, out var value))
            {
                return (double)Math.Round(value, precision, MidpointRounding.AwayFromZero);
            }

            // 如果無法解析，拋出例外或返回預設值
            throw new FormatException($"無法將 '{inputData}' 轉換為數值");
        }
        /// <summary>
        /// 轉發 SPC 資料按鈕點擊事件
        /// </summary>
        protected void btnTransferSPC_Click(object sender, EventArgs e)
        {
            try
            {
                string targetSpcFile = ddlTargetSpcFile.SelectedValue;

                if (string.IsNullOrEmpty(targetSpcFile))
                {
                    ShowClientMessage("請選擇目標 Spc File！", MessageType.Error);
                    return;
                }

                // 獲取選中的 SPC 資料 ID
                List<string> selectedSpcIds = new List<string>();

                foreach (GridViewRow row in gvSpcUpload.Rows)
                {
                    CheckBox chkSelect = (CheckBox)row.FindControl("chkSelectSpc");
                    HiddenField hdnSpcId = (HiddenField)row.FindControl("hdnSpcId");

                    if (chkSelect != null && chkSelect.Checked && hdnSpcId != null)
                    {
                        selectedSpcIds.Add(hdnSpcId.Value);
                    }
                }

                if (selectedSpcIds.Count == 0)
                {
                    ShowClientMessage("請選擇至少一筆 SPC 資料進行轉發！", MessageType.Error);
                    return;
                }

                // 模擬後端轉發 SPC 資料
                if (TransferSPCData(txtBatchNumber.Text, selectedSpcIds, targetSpcFile))
                {
                    // 更新 SPC 轉發表格
                    LoadSpcTransferData();

                    ShowClientMessage("SPC 資料已成功轉發至 " + ddlTargetSpcFile.SelectedItem.Text + "。", MessageType.Success);
                }
                else
                {
                    ShowClientMessage("轉發 SPC 資料失敗！請稍後再試。", MessageType.Error);
                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "轉發 SPC 資料失敗！\n" + ex.Message);
            }
        }

        #endregion

        #region 表格事件處理

        /// <summary>
        /// DC 資料表格行綁定事件
        /// </summary>
        protected void gvDcData_RowDataBound(object sender, GridViewRowEventArgs e)
        {
            try
            {
                if (e.Row.RowType == DataControlRowType.DataRow)
                {
                    DcData rowView = (DcData)e.Row.DataItem;
                    string result = rowView.Result;
                    CheckBox chkSelect = (CheckBox)e.Row.FindControl("chkSelect");

                    if (JsrSpcFileCtrlInfo.InputMode == "MANUAL")
                        chkSelect.Checked = true;

                    var dcLotDatas = DCAllDatas.FindAll(p => p.Batch == rowView.Batch);
                    Dictionary<string, string> fieldValues = new Dictionary<string, string>();
                    List<string> tooltipItems = new List<string>();

                    foreach (var item in dcLotDatas)
                    {
                        var fieldMapping = ProcFieldMapping.FirstOrDefault(p =>
                            p.ProcessName == item.ProcessName &&
                            p.VNumber == item.Parameter &&
                            !string.IsNullOrEmpty(p.DCName));

                        if (fieldMapping != null)
                        {
                            string dcName = fieldMapping.DCName;
                            string dcValue = Convert.ToString(item.DcValue);

                            fieldValues[dcName] = dcValue;

                            // 將欄位名稱和值加入工具提示項目清單
                            tooltipItems.Add($"{dcName}: {dcValue}");
                        }
                    }

                    // 設定 CheckBox 的工具提示
                    if (tooltipItems.Count > 0)
                    {
                        chkSelect.ToolTip = string.Join("\n", tooltipItems);

                    }

                    // 將 fieldValues 轉換為 JSON 字串並設定到 CheckBox 的自訂屬性
                    if (fieldValues.Count > 0)
                    {
                        string fieldValuesJson = Newtonsoft.Json.JsonConvert.SerializeObject(fieldValues);
                        chkSelect.Attributes["data-field-values"] = fieldValuesJson;
                    }

                    // 如果結果為 NG，禁用核取方塊
                    if (result == "OOC")
                    {
                        // 將結果為 NG 的行背景設為淺紅色
                        e.Row.CssClass = "table-danger";
                    }

                }
            }
            catch (Exception ex)
            {
                ShowClientMessage(ex, "DC 資料表格行綁定失敗！\n" + ex.Message);
            }
        }

        /// <summary>
        /// SPC 轉發表格行綁定事件
        /// </summary>
        protected void gvSpcTransfer_RowDataBound(object sender, GridViewRowEventArgs e)
        {

            if (e.Row.RowType == DataControlRowType.DataRow)
            {
                var rowView = (JsrSpcUploadInfoItem)e.Row.DataItem;
                // 檢查 ReportTime 欄位
                string reportTime = rowView.ReportTime?.ToString();
                string spcTime = rowView.SendSPCTime?.ToString();

                if (!string.IsNullOrEmpty(reportTime) && string.IsNullOrEmpty(spcTime))
                {
                    // 使用 Bootstrap 的表格行變體
                    e.Row.CssClass = "table-success fw-bold";
                    btnCompleteSPC.Visible = true;
                }
                else
                {
                    // 使用 Bootstrap 的表格行變體
                    e.Row.CssClass = "table-secondary";

                }

                if (SPCGroup == "JSR-OQC(Analysis)" && rowView.DcItemName.Contains("-中"))
                {
                    if (!string.IsNullOrEmpty(ddlSPCFileName.SelectedValue) &&
                          !ddlSPCFileName.SelectedValue.Contains("AC010") &&
                          !ddlSPCFileName.SelectedValue.Contains("AC015"))
                    {
                        e.Row.Visible = false; // 隱藏中間項目
                    }
                }

                if (rowView.Notes != null && (rowView.Notes != "PASS" && rowView.Notes != "自動補足的SPC項目" && rowView.Notes != ""))
                    e.Row.CssClass = "table-danger fw-bold";
            }

        }
        protected void gvSpcUpload_RowDataBound(object sender, GridViewRowEventArgs e)
        {
            if (e.Row.RowType == DataControlRowType.DataRow)
            {
                CheckBox checkBox = (CheckBox)e.Row.FindControl("chkSelectSpc");

                var rowView = (JsrSpcUploadInfo)e.Row.DataItem;
                // 檢查 ReportTime 欄位
                string spcSummaryFlag = rowView.JsrSpcSummaryFlag?.ToString();

                if (spcSummaryFlag == "COMPLETE")
                {
                    // 使用 Bootstrap 的表格行變體
                    e.Row.CssClass = "table-success fw-bold";
                }
                else
                {
                    // 使用 Bootstrap 的表格行變體
                    e.Row.CssClass = "table-secondary";
                    checkBox.Enabled = false; // 禁用核取方塊
                }
            }
        }

        protected void gvSpcUpload_RowCommand(object sender, GridViewCommandEventArgs e)
        {
            if (e.CommandName == "ExportExcel")
            {
                ExportSpcItemsToExcel(e.CommandArgument.ToString());
            }
        }
        #endregion

        #region 私有輔助方法

        /// <summary>
        /// 根據機台 IP 位址設定選項卡和按鈕的顯示狀態
        /// </summary>
        private void SetTabVisibilityBasedOnMachineIP()
        {
            bool hasValidIP = EqpInfo != null && IsValidIPAddress(EqpInfo.Ip);

            // 控制 DC 資料選擇選項卡的顯示
            liDcData.Visible = hasValidIP;
            tabdcdata.Visible = hasValidIP;
            // 控制儲存 SPC 按鈕的顯示
            btnSaveSPC.Visible = true;


            // 如果機台沒有合法 IP，則直接激活待發送 SPC 資料選項卡
            if (!hasValidIP)
            {
                // 控制儲存 SPC 按鈕的顯示
                btnSaveSPC.Visible = false;
                // 使用 JavaScript 切換到待發送 SPC 資料選項卡
                ScriptManager.RegisterStartupScript(this, GetType(), "switchToSpcTab",
                    "$('#tabs').tabs('option', 'active', 1);", true);

                // 顯示訊息提示使用者
                ShowClientMessage("進行 SPC 資料管理。", MessageType.Info);
            }
        }

        /// <summary>
        /// 驗證 IP 位址格式是否合法
        /// </summary>
        /// <param name="ipAddress">要驗證的 IP 位址</param>
        /// <returns>如果 IP 格式合法返回 true，否則返回 false</returns>
        private bool IsValidIPAddress(string ipAddress)
        {
            if (string.IsNullOrWhiteSpace(ipAddress))
                return false;

            // 使用 System.Net.IPAddress.TryParse 驗證 IP 格式
            return System.Net.IPAddress.TryParse(ipAddress.Trim(), out System.Net.IPAddress validIP);
        }

        /// <summary>
        /// 檢查機台是否存在 - 修改版本
        /// </summary>
        private bool CheckMachineExists(string machineCode)
        {
            DCMateService _dCMateSrv = DCMateService.CretaeInstance();
            EqpInfo = _dCMateSrv.GetEqpMaster(machineCode);

            bool exists = EqpInfo != null && EqpInfo.EnableFlag == "Y";


            return exists;
        }

        /// <summary>
        /// 獲取機台綁定的批號
        /// </summary>
        private string GetBoundBatch(string machineCode)
        {
            DCMateService dCMateSrv = DCMateService.CretaeInstance();
            var eqpMaster = dCMateSrv.GetEqpMaster(machineCode);
            var bookingLot = eqpMaster.BookingLot ?? "";


            return bookingLot;
        }

        /// <summary>
        /// 檢查批號是否存在
        /// </summary>
        private bool CheckBatchExists(string batchNumber)
        {
            JSRService _jSRSrv = JSRService.CretaeInstance();
            var woInfo = _jSRSrv.GetWOByLot(batchNumber);

            return woInfo != null;
        }

        /// <summary>
        /// 載入批號相關資訊
        /// </summary>
        private void LoadBatchInfo(string batchNumber)
        {
            JSRService _jSRSrv = JSRService.CretaeInstance();


            WoInfo = _jSRSrv.GetWOByLot(batchNumber);

            if (WoInfo != null)
            {
                BasPartNo partNo = _jSRSrv.GetLotBasPartNo(batchNumber);
                // 將資訊填充到隱藏欄位，但不顯示面板
                txtBatchNumber.Text = batchNumber;
                txtBatchNumber.ReadOnly = true;
                txtWorkOrder.Text = WoInfo.Wo;
                txtProductCode.Text = partNo.PartNo;
                txtProductName.Text = partNo.PartCategory;
                if (SPCGroup == "JSR-In Process")//IPQC
                {
                    txtProductCode.Text = partNo.PartNo + " / " + partNo.PartCategory;
                    txtProductName.Text = _jSRSrv.GetPnCategroyNo(WoInfo.Wo);

                    if (lblSampleName.Text != "QC" && lblSampleName.Text != "R1" && lblSampleName.Text != "R2" && lblSampleName.Text != "R3")
                    {
                        throw new Exception($"批號{batchNumber} 的樣本名稱不合法!");
                    }
                }

            }
            else
            {
                throw new Exception($"批號{batchNumber}不存在!");

            }
        }

        /// <summary>
        /// 顯示綁定批號相關資訊
        /// </summary>
        private void DisplayBoundBatchInfo(string batchNumber)
        {
            FullBatchNumber = batchNumber;

            if (batchNumber.Contains("-"))
            {
                var parts = batchNumber.Split('-');
                batchNumber = parts[0];
                txtBatchNumber.Text = parts[0];
                lblSampleName.Text = parts.Length > 1 ? parts[1] : "NA";


            }
            else
            {
                txtBatchNumber.Text = batchNumber;
                lblSampleName.Text = "NA";


            }
            // 首先載入批號資訊
            LoadBatchInfo(batchNumber);

        }

        /// <summary>
        /// 載入層別資訊
        /// </summary>
        private void LoadLayerInfo(string batchNumber)
        {
            JSRService _jSRSrv = JSRService.CretaeInstance();
            var lotLevels = _jSRSrv.GetJsrSPCLevelValues(batchNumber, txtSPCGroup.Text, ddlSPCFileName.SelectedValue);


            // 綁定到 GridView
            gvLayerInfo.DataSource = lotLevels;
            gvLayerInfo.DataBind();
        }

        /// <summary>
        /// 綁定批號到機台
        /// </summary>
        private bool BindBatchToMachine(string machineCode, string batchNumber)
        {
            // 模擬在資料庫中綁定批號到機台
            // 在實際應用中，這裡會更新資料庫
            // 模擬在資料庫中解除綁定批號
            // 在實際應用中，這裡會更新資料庫
            DCMateService _dCMateSrvJSRQC = DCMateService.CretaeInstance("WeYuConnectionJSRQC");
            DCMateService _dCMateSrvAGC = DCMateService.CretaeInstance("WeYuConnectionAGC");


            #region AGC
            if (KemitekHost == "AGC") //現在網站是AGC，將綁定批號，因此清除JSR QC系統相同名稱機台上綁定的批號
            {
                var eqpJSRQC = _dCMateSrvJSRQC.GetEqpMaster(machineCode);
                if (eqpJSRQC != null && eqpJSRQC.BookingLot != "")
                {
                    eqpJSRQC.BookingLot = null;
                    eqpJSRQC.BookingTime = null;
                    using (WeyuDBContext db = new WeyuDBContext("WeYuConnectionJSRQC"))
                    {
                        db.Update(eqpJSRQC);
                    }

                    ShowClientMessage("批號 " + eqpJSRQC.BookingLot + " 已經綁定到 JSR 機台 " + eqpJSRQC.EqpNo + "，已解除綁定。", MessageType.Info);
                }
            }
            #endregion
            #region JSR

            if (KemitekHost == "JSR") //現在網站是JSRQC，將綁定批號，因此清除AGC QC系統相同名稱機台上綁定的批號
            {
                var eqpAGC = _dCMateSrvAGC.GetEqpMaster(machineCode);
                if (eqpAGC != null && eqpAGC.BookingLot != "")
                {
                    eqpAGC.BookingLot = null;
                    eqpAGC.BookingTime = null;
                    using (WeyuDBContext db = new WeyuDBContext("WeYuConnectionAGC"))
                    {
                        db.Update(eqpAGC);
                    }

                    ShowClientMessage("關聯機台 " + eqpAGC.EqpNo + "，已解除綁定。", MessageType.Info);
                }
            }
            #endregion
            DCMateService _dCMateSrv = DCMateService.CretaeInstance();
            var eqpMaster = _dCMateSrv.GetEqpMaster(machineCode);
            if (eqpMaster != null)
            {
                eqpMaster.BookingLot = batchNumber;
                eqpMaster.BookingTime = _dCMateSrv.GetDBTime();
                eqpMaster.EditUser = UserID;
                using (WeyuDBContext db = new WeyuDBContext())
                {
                    db.Update(eqpMaster);
                }
            }


            return true;

        }

        /// <summary>
        /// 從機台解除綁定批號
        /// </summary>
        private bool UnbindBatchFromMachine(string machineCode)
        {
            // 模擬在資料庫中解除綁定批號
            // 在實際應用中，這裡會更新資料庫
            DCMateService _dCMateSrv = DCMateService.CretaeInstance();
            EqpInfo = _dCMateSrv.GetEqpMaster(machineCode);
            if (EqpInfo != null)
            {
                EqpInfo.BookingLot = null;
                EqpInfo.BookingTime = null;
                using (WeyuDBContext db = new WeyuDBContext())
                {
                    db.Update(EqpInfo);
                }
            }


            return true;
        }

        /// <summary>
        /// 載入 SPC 檔名列表
        /// </summary>
        private void LoadSpcFileNames()
        {
            // 清空下拉選單  
            ddlSPCFileName.Items.Clear();
            ddlSPCFileName.Items.Add(new ListItem("-- 請選擇 --", ""));
            ddlTargetSpcFile.Items.Clear();
            ddlTargetSpcFile.Items.Add(new ListItem("-- 請選擇 --", ""));
            JSRService _jSRSrv = JSRService.CretaeInstance();
            var spcFiles = new List<JsrSpcFilename>();
            if (KemitekHost == "JSR")
            {
                spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, txtProductName.Text);
                if (SPCGroup.Contains("洗槽水"))
                {
                    var spcFilename = "";
                    var parts = Convert.ToString(WoInfo["ZZ_TA_SFB07"]).Split('-');
                    //JSR-4T2 轉換為4T(2)
                    if (parts.Length > 1)
                    {
                        // 取第二段 "4T2"
                        var code = parts[1]; // e.g. "4T2", "4T10"
                        // 用正則分割數字與字母
                        // 改用：允許開頭為數字或字母，並將最後一位數字拆出
                        var match = Regex.Match(code, @"^(.+?)(\d+)$");
                        if (match.Success)
                        {
                            var main = match.Groups[1].Value; // 4T
                            var num = match.Groups[2].Value;  // 2
                            spcFilename = $"{main}({num})"; // 4T(2)
                            // result 就是你要的格式
                        }
                        else
                        {
                            // fallback: 直接用原字串
                            spcFilename = code;
                        }
                    }
                    spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, spcFilename);
                    if (spcFiles.Count > 0)
                    {
                        foreach (var fileName in spcFiles)
                        {
                            ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                            ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                        }
                    }

                }
                else if (SPCGroup == "JSR-OQC")//HPLC
                {
                    var parts = txtProductName.Text.Split('-');
                    var spcFilename = "";
                    if (parts.Length > 1)
                    {
                        spcFilename = parts[1];
                    }
                    else
                    {
                        spcFilename = parts[0];
                    }
                    spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, $"JSR {spcFilename} %OQC");
                    if (spcFiles.Count > 0)
                    {
                        foreach (var fileName in spcFiles)
                        {
                            ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                            ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                        }
                    }
                    else
                    {
                        spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, $"JSR {spcFilename} %HPLC");
                        if (spcFiles.Count > 0)
                        {
                            foreach (var fileName in spcFiles)
                            {
                                ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                                ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                            }
                        }
                    }

                }
                else if (SPCGroup == "JSR-In Process")//IPQC
                {
                    spcFiles = _jSRSrv.GetJsrSpcFiles(txtWorkOrder.Text, txtSPCGroup.Text);
                    if (spcFiles.Count > 0)
                    {
                        foreach (var fileName in spcFiles)
                        {
                            ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                            ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                        }
                    }

                }
                else
                {
                    spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, txtProductName.Text);
                    if (spcFiles.Count > 0)
                    {
                        var spcFind = spcFiles.Find(p => p.SpcFileName == txtProductName.Text + "_"); ;
                        if (spcFind != null && MetalType == false)
                        {
                            ddlSPCFileName.Items.Add(new ListItem(spcFind.SpcFileName, spcFind.SpcFileName));
                            ddlTargetSpcFile.Items.Add(new ListItem(spcFind.SpcFileName, spcFind.SpcFileName));
                        }
                        else
                        {
                            foreach (var fileName in spcFiles)
                            {
                                var matalFileCheck = fileName.SpcFileName.Replace("金屬", "Metal");
                                // 過濾掉包含 "Matal" 的檔案名稱  
                                if (matalFileCheck.Contains("Metal") == MetalType ||
                                    matalFileCheck.Contains("Metal") == false && MetalType == false)
                                {
                                    ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                                    ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                                }
                                // 包含 "HPLC" 的檔案名稱  
                                if (HPLCType == true && fileName.SpcFileName.Contains("HPLC") == HPLCType)
                                {
                                    ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                                    ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                                }
                            }
                        }

                    }
                }
            }
            else if (KemitekHost == "AGC")
            {
                #region AGC
                var partNo = _jSRSrv.GetLotBasPartNo(txtBatchNumber.Text);
              
                var sampleName = lblSampleName.Text;
                if (sampleName != "1")
                    sampleName = "2";
                var spcFilename = EqpInfo?.EqpAttr03 + " N" + sampleName;

                var spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.Normal, spcFilename);
                if (MetalType)
                    spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.Metal, spcFilename);
                else if (HPLCType)
                    spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.HPLC, spcFilename);
                else if (ADJType)
                    spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.Adj, spcFilename);
                else if (FILLType)
                    spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.Fill, spcFilename);
                else if (RawType)
                    spcSetting = PartSPCSetting.Find(partNo.PartSpec, SpcType.Raw, spcFilename);
                if (spcSetting != null)
                    spcFilename = spcSetting.SPCFile;
                #endregion
                spcFiles = JsrSpcFilename.GetSPCFileInfos(txtSPCGroup.Text, spcFilename);
                if (spcFiles.Count > 0)
                {
                    foreach (var fileName in spcFiles)
                    {
                        ddlSPCFileName.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                        ddlTargetSpcFile.Items.Add(new ListItem(fileName.SpcFileName, fileName.SpcFileName));
                    }
                }
            }

            // 禁用檢驗項目下拉選單，直到選擇檔名  
            ddlInspectionItem.Enabled = false;
            ddlInspectionItem.Items.Clear();
            ddlInspectionItem.Items.Add(new ListItem("-- 請選擇 --", ""));
            // 觸發 ddlSPCFileName 的 SelectedIndexChanged 事件，並選擇第2筆（索引1）
            if (ddlSPCFileName.Items.Count > 1)
            {
                var acProduct = "";
                if (txtProductCode.Text == "C02-02033")
                    acProduct = "UMCi";
                if (txtProductCode.Text == "C02-02035")
                    acProduct = "Innotron";
                if (acProduct != "")
                {
                    ListItem umciItem = null;
                    for (int i = 0; i < ddlSPCFileName.Items.Count; i++)
                    {
                        var item = ddlSPCFileName.Items[i];
                        if (!string.IsNullOrEmpty(item.Value) && item.Value.Contains(acProduct))
                        {
                            umciItem = item;
                            ddlSPCFileName.SelectedIndex = i;
                            break;
                        }
                    }
                    if (umciItem != null)
                    {
                        ddlSPCFileName_SelectedIndexChanged(ddlSPCFileName, null);
                    }
                }
                else
                {
                    ddlSPCFileName.SelectedIndex = 1;
                    ddlSPCFileName_SelectedIndexChanged(ddlSPCFileName, null);
                }
            }

        }


        /// <summary>
        /// 載入檢驗項目列表
        /// </summary>
        private void LoadInspectionItems(string fileName)
        {
            // 清空下拉選單
            ddlInspectionItem.Items.Clear();
            ddlInspectionItem.Items.Add(new ListItem("-- 請選擇 --", ""));
            JSRService _jSRSrv = JSRService.CretaeInstance();
            var spcCtrls = _jSRSrv.GetSPCControlInfos(txtSPCGroup.Text, ddlSPCFileName.SelectedValue, txtMachine.Text);
            string keyWord = "";

            if (KemitekHost == "JSR")
            {
                switch (lblSampleName.Text)
                {
                    case "I":
                        spcCtrls = spcCtrls.Where(x => !x.CtrlName.Contains("-中") && !x.CtrlName.Contains("-後")).ToList();
                        keyWord = "初";
                        break;
                    case "M":
                        spcCtrls = spcCtrls.Where(x => !x.CtrlName.Contains("-初") && !x.CtrlName.Contains("-後")).ToList();
                        keyWord = "中";
                        break;
                    case "F":
                        spcCtrls = spcCtrls.Where(x => !x.CtrlName.Contains("-初") && !x.CtrlName.Contains("-中")).ToList();
                        keyWord = "後";
                        break;
                    case "R1":
                        spcCtrls = spcCtrls.Where(x => x.Formula == "R1").ToList();
                        break;
                    case "R2":
                        spcCtrls = spcCtrls.Where(x => x.Formula == "R2").ToList();
                        break;
                    case "R3":
                        spcCtrls = spcCtrls.Where(x => x.Formula == "R3").ToList();
                        break;
                    case "QC":
                        spcCtrls = spcCtrls.Where(x => x.Formula == "QC").ToList();
                        break;
                    case "NA":
                    default:
                        break;
                }

            }
            else if (KemitekHost == "AGC")
            {

                // 檢查是否為 1-50 的數字字串
                if (int.TryParse(lblSampleName.Text, out int sampleNumber) && sampleNumber >= 1 && sampleNumber <= 50)
                {
                    var sampleName = "";
                    if (sampleNumber == 1 || sampleNumber == 49)
                        sampleName = "I";
                    else
                        sampleName = "F";
                    spcCtrls = spcCtrls.Where(x => x.CtrlName.Contains($"-{sampleName}")).ToList();
                    keyWord = lblSampleName.Text;
                }
                else
                {
                    // 處理非數字或超出範圍的情況
                    switch (lblSampleName.Text)
                    {
                        case "NA":
                        default:
                            break;
                    }
                }

            }
            if (spcCtrls.Count > 0)
            {
                foreach (var spcCtrl in spcCtrls)
                {
                    ddlInspectionItem.Items.Add(new ListItem(spcCtrl.CtrlName, spcCtrl.CtrlName));
                }
                if (KemitekHost == "JSR" && (lblSampleName.Text == "I" || lblSampleName.Text == "M" || lblSampleName.Text == "F"))
                {
                    // 如果有初流樣本，則自動選擇第一個包含初字的檢驗項目
                    var initialItem = spcCtrls.FirstOrDefault(x => x.CtrlName.Contains(keyWord));
                    if (initialItem != null)
                    {
                        ddlInspectionItem.SelectedValue = initialItem.CtrlName;
                        ddlInspectionItem_SelectedIndexChanged(ddlInspectionItem, null);
                    }
                    else
                    {
                        // 如果沒有找到包含關鍵字的項目，則選擇第一個檢驗項目
                        ddlInspectionItem.SelectedIndex = 1;
                        ddlInspectionItem_SelectedIndexChanged(ddlInspectionItem, null);
                    }
                }
                else if (KemitekHost == "AGC" && (lblSampleName.Text != "NA"))
                {
                    // 如果有初流樣本，則自動選擇第一個包含初字的檢驗項目
                    var initialItem = spcCtrls.FirstOrDefault(x => x.CtrlName.Contains("-" + keyWord));
                    if (initialItem != null)
                    {
                        ddlInspectionItem.SelectedValue = initialItem.CtrlName;
                        ddlInspectionItem_SelectedIndexChanged(ddlInspectionItem, null);
                    }
                    else
                    {
                        // 如果沒有找到包含關鍵字的項目，則選擇第一個檢驗項目
                        ddlInspectionItem.SelectedIndex = 1;
                        ddlInspectionItem_SelectedIndexChanged(ddlInspectionItem, null);
                    }
                }
                else
                {
                    // 否則選擇第一個檢驗項目
                    ddlInspectionItem.SelectedIndex = 1;
                    ddlInspectionItem_SelectedIndexChanged(ddlInspectionItem, null);
                }
            }

        }

        /// <summary>
        /// 載入 DC 資料
        /// </summary>
        private void LoadDcData(string batchNumber, SpcFileCtrlInfo spcFileCtrlInfo)
        {
            JSRService _jsrSrv = JSRService.CretaeInstance();

            // 獲取所需取樣數量

            TimeSpan lastMinutes = TimeSpan.FromMinutes(DCPeriodMinutes);
            SetParaDescription(spcFileCtrlInfo.CtrlName, EqpInfo.EqpName);
            var sampleSize = GetParaSampleSize(spcFileCtrlInfo, EqpInfo.EqpName);
            int requiredSampleCount = sampleSize;
            hdnRequiredSampleCount.Value = requiredSampleCount.ToString();
            litRequiredCount.Text = requiredSampleCount.ToString();
            string sampleLot = batchNumber ;
            var lotDcDatas = _jsrSrv.GetLotDcDatasBySPC(sampleLot, EqpInfo, spcFileCtrlInfo, lastMinutes, sampleSize);
            DCAllDatas = _jsrSrv.GetLotDcAllDatasBySPC(sampleLot, EqpInfo, lastMinutes);
            // 綁定到 GridView
            if (lotDcDatas.Count > 0)
            {

                int seq = 1;
                var dcDatas = new List<DcData>();
                lotDcDatas.ForEach(p =>
                {
                    // 將數值轉換為小數點後兩位
                    double convertedValue = Convert.ToDouble(p.DcValue.Replace("%", ""));
                    double measuredValue = Convert.ToDouble(p.DcValue.Replace("%", ""));

                    if (spcFileCtrlInfo.CtrlUnit != "--" && spcFileCtrlInfo.CtrlUnit.ToLower() != "counts/ml" && p.Unit != spcFileCtrlInfo.CtrlUnit)
                    {
                        if (EqpInfo.EqpNo != "Q02-7" && EqpInfo.EqpNo != "Q02-8")
                        {
                            var convertSrv = new UnitConversionService();
                            convertedValue = convertSrv.ConvertUnit(p.Unit, spcFileCtrlInfo.CtrlUnit, measuredValue);
                        }
                    }

                    double spcValue = convertedValue;
                    double upperLimit = !double.IsNaN(UCL) ? UCL : (spcFileCtrlInfo.CtrlUsl == "--" ? double.NaN : UCL);
                    double lowerLimit = !double.IsNaN(LCL) ? LCL : (spcFileCtrlInfo.CtrlLsl == "--" ? double.NaN : LCL);

                    var dcData = new DcData
                    {
                        DcDataSID = p.DcDataSID,
                        Seq = seq,
                        Batch = p.Batch,
                        Parameter = p.Parameter,
                        ControlItem = spcFileCtrlInfo.CtrlName,
                        Unit = p.Unit,
                        UpperLimit = upperLimit,
                        LowerLimit = lowerLimit,
                        Machine = txtMachine.Text,
                        ParamDesc = spcFileCtrlInfo.Description,
                        MeasuredValue = Convert.ToDouble(p.DcValue.Replace("%", "")),
                        DcTime = p.DcTime,
                        SpcValue = spcValue,
                        ProcessName = p.ProcessName,
                        Result = GetResult(spcValue, lowerLimit, upperLimit)
                    };
                    if (EqpInfo.EqpNo == "Q02-7")
                    {
                        //0.1 um的參數
                        if (ddlInspectionItem.SelectedIndex == 1)
                        {
                            var dcLotDatas = DCAllDatas.FindAll(q => q.Batch == dcData.Batch);
                            List<string> qcDataItems = new List<string>();
                            dcLotDatas.ForEach(q =>
                            {
                                qcDataItems.Add(q.Unit + ":" + q.DcValue);
                            });
                            dcData.BatchData = string.Join("\n", qcDataItems);
                        }
                    }
                    dcDatas.Add(dcData);
                    seq++;
                });

                DCDatas = dcDatas;
                gvDcData.DataSource = DCDatas;
                gvDcData.DataBind();

                // 自動勾選指定數量的 OK 資料
                AutoSelectDcData(requiredSampleCount);
                if (DCDatas.Count > 0)
                    btnSaveSPC.Visible = true;
            }
            else
            {
                gvDcData.DataSource = null;
                gvDcData.DataBind();
            }
            ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);

        }

        private void SetParaDescription(string parameter, string machineType)
        {

            var paraDesc = "";
            if (parameter.ToLower().IndexOf("ph") >= 0)
            {
                paraDesc = "溫度:24.9-25.1℃";
            }
            if (parameter.ToLower().IndexOf("conductivity") >= 0)
            {
                paraDesc = "溫度:24.9-25.1℃";
            }
            if (parameter.ToLower().IndexOf("粘度") >= 0)
            {
                paraDesc = "取小數位第三位四捨五入;分析三次取平均";
            }
            if (parameter.ToLower().IndexOf("surface tension") >= 0)
            {
                paraDesc = "V(uL):5.9-6.1uL";
            }
            if (machineType == "SMART5")
            {
                paraDesc = "分析連續三次取平均(MAX-MIN≤0.05%)";
            }
            if (machineType == "SMART6")
            {
                paraDesc = "分析五次;扣除最大及最小的數據;三次取平均(MAX-MIN≤0.10%)";
            }
            if (parameter.ToLower().IndexOf("≧0.56um") >= 0
                || parameter.ToLower().IndexOf("≧1.01um") >= 0
                || parameter.ToLower().IndexOf("≧1.30um") >= 0)
            {
                paraDesc = "分析兩次;數據≧0.56um之RDS≦20%;以第二次當最終數據";
            }
            if (parameter.ToLower().IndexOf("0.20-0.29um") >= 0
                || parameter.ToLower().IndexOf("0.29-0.56um") >= 0
                || parameter.ToLower().IndexOf("0.56-0.77um") >= 0
                || parameter.ToLower().IndexOf("0.77-1.03um") >= 0
                || parameter.ToLower().IndexOf("1.03-18.93um") >= 0
                )
            {
                paraDesc = @"1.分析兩筆數據，每個粒徑的MAX/MIN≦1.7<br />2.符合1.即可作平均並回乘稀釋倍率當結果";
            }
            if (parameter.ToLower().IndexOf("zeta") >= 0)
            {
                paraDesc = @"1.分析五筆數據，每筆溫度:24.8~25.2℃<br />2.五筆電位差需≦1mV<br />3.符合1.2.兩點即可五筆取平均當結果";
            }
            if (parameter.ToLower().IndexOf("cps") >= 0)
            {
                paraDesc = @"連續分析三筆由儀器試算取平均";
            }
            if (parameter.ToLower().IndexOf("sz") >= 0)
            {
                paraDesc = @"連續分析三筆由儀器試算取平均";
            }
            if (parameter.ToLower().IndexOf("0.04um") >= 0)
            {
                paraDesc = @"連續分析三筆由儀器試算取平均";
            }
            if (parameter.ToLower().IndexOf("0.10um") >= 0
                || parameter.ToLower().IndexOf("0.20um") >= 0
                || parameter.ToLower().IndexOf("0.30um") >= 0
                || parameter.ToLower().IndexOf("0.50um") >= 0
                )
            {
                paraDesc = @"連續分析五筆由儀器試算取平均";
            }
            if (parameter.ToLower().IndexOf("alkalinity") >= 0)
            {
                paraDesc = @"分析兩筆取平均";
            }
            if (paraDesc != "")
            {
                lblParaDescr.Visible = true;
                lblParaDescr.Text = paraDesc;
            }
            else
            {
                lblParaDescr.Visible = false;
                lblParaDescr.Text = "";
            }

        }
        /// <summary>
        /// 獲取檢驗項目需要的取樣數量
        /// </summary>
        private int GetParaSampleSize(SpcFileCtrlInfo spcCtrl, string machineType)
        {
            int sampleSize = spcCtrl.SampleSize ?? 1;
            string parameter = spcCtrl.CtrlName.ToLower();


            //if (machineType == "SMART5")
            //{
            //    sampleSize = 3;
            //}
            //if (machineType == "SMART6")
            //{
            //    sampleSize = 5;
            //}


            return sampleSize;

        }

        /// <summary>
        /// 自動勾選指定數量的 OK 資料
        /// </summary>
        /// <param name="requiredCount">需要勾選的數量</param>
        private void AutoSelectDcData(int requiredCount)
        {
            if (DCDatas == null || DCDatas.Count == 0 || requiredCount <= 0)
                return;

            // 只選取 Result 為空字串或 "OK" 的資料（非 "NG" 資料）
            var okData = DCDatas.Where(d => string.IsNullOrEmpty(d.Result) || d.Result == "OK").Take(requiredCount).ToList();

            if (okData.Count > 0)
            {
                // 建立要勾選的項目的 Seq 列表
                var selectedSeqs = okData.Select(d => d.Seq.ToString()).ToArray();

                // 使用 JavaScript 自動勾選這些項目
                string script = $@"
                    setTimeout(function() {{
                        var selectedSeqs = [{string.Join(",", selectedSeqs)}];
                        
                        // 遍歷所有的 checkbox
                        $('#gvDcData input[type=""checkbox""][id*=""chkSelect""]').each(function() {{
                            var checkbox = $(this);
                            var row = checkbox.closest('tr');
                            var hiddenField = row.find('input[type=""hidden""][id*=""hdnDcId""]');
                            var valueText = row.find(""td"").eq(6).text().trim();
                            var value = parseFloat(valueText);
                            if (hiddenField.length > 0) {{
                                var seqValue = parseInt(hiddenField.val());
                                
                                // 如果這個 Seq 在要勾選的列表中，就勾選它
                                if (selectedSeqs.includes(seqValue)) {{
                                    checkbox.prop('checked', true);
                                    selectedDcMap[seqValue] = value;
                                }}
                            }}
                        }});
                        validateSelectedCheckboxes();
                        // 更新統計資訊
                        if (typeof updateSelectionStats === 'function') {{
                            updateSelectionStats();
                          
                        }}
                    }}, 100);
                ";

                ScriptManager.RegisterStartupScript(this, GetType(), "autoSelectData", script, true);

                ShowClientMessage($"已自動勾選 {okData.Count} 筆 OK 資料（需要 {requiredCount} 筆）", MessageType.Info);
            }
        }

        /// <summary>
        /// 儲存 SPC 資料
        /// </summary>
        private bool SaveSPCData(string batchNumber, Dictionary<string, List<DcData>> inspectionItemGroups)
        {

            // 不啟用分散式交易
            inspectionItemGroups.AsEnumerable().ToList().ForEach(group =>
            {
                var item = group.Key;
                var selectedDcDatas = group.Value;
                if (selectedDcDatas.Count > 0)
                {

                    HandleSPCUploadData(batchNumber, selectedDcDatas);
                }
            });




            return true;
        }
        private void HandleSPCUploadData(string lot, List<DcData> selectedDcDatas)
        {
            var spcFileCtrl = JsrSpcFileCtrlInfo;
            DCMateService _dcMateService = DCMateService.CretaeInstance();
            JSRService _jsrService = JSRService.CretaeInstance();

            double upperLimit = !double.IsNaN(UCL) ? UCL : (JsrSpcFileCtrlInfo.CtrlUsl == "--" ? double.NaN : UCL);
            double lowerLimit = !double.IsNaN(LCL) ? LCL : (JsrSpcFileCtrlInfo.CtrlLsl == "--" ? double.NaN : LCL);

            using (WeyuDBContext _dbContext = new WeyuDBContext())
            {
                var rawValue = CalculateAverageSpcValue(selectedDcDatas);
                var spcValue = Math.Round(rawValue, Convert.ToInt16(spcFileCtrl.CtrlPoint), MidpointRounding.AwayFromZero);

                ParseRowData parsedRow = new ParseRowData
                {
                    Lot = lot,
                    ParameterName = selectedDcDatas[0].ControlItem,
                    Result = GetResult(rawValue, lowerLimit, upperLimit),
                    Value = rawValue,
                    Unit = selectedDcDatas[0].Unit,
                    SampleName = lblSampleName.Text

                };
                if (EqpInfo.EqpNo == "Q02-7" || EqpInfo.EqpNo == "Q02-8")
                {
                   
                    if (parsedRow.Value >= 0 && parsedRow.Value < 1)
                        spcValue = 1;
                    else
                        spcValue = Math.Round(rawValue, Convert.ToInt16(spcFileCtrl.CtrlPoint), MidpointRounding.AwayFromZero); // 傳統四捨五入
                }

                WorkOrderMaster wo = _jsrService.GetWOByLot(lot);
                if (wo == null)
                {
                    throw new Exception($"批號 {parsedRow.Lot} 找不到對應的工單資料");
                }
                //執行SPC上傳
                var uploadInfo = _jsrService.GetOrCreateSpcUploadInfoByLot(wo, spcFileCtrl, this.User.Identity.Name, _dcMateService.GetDBTime());
                if (uploadInfo != null)
                {
                    var uploadItems = _jsrService.GetSpcWaitUploadInfoItems(uploadInfo);
                    uploadInfo.Items.AddRange(uploadItems);
                }
                // 確保 Items 集合有初始化
                if (uploadInfo.Items == null)
                    uploadInfo.Items = new List<JsrSpcUploadInfoItem>();

                // 依據 ParseRowData 加入新的子項目

                // 檢查是否已存在相同的項目
                var existingRow = uploadInfo.Items.FirstOrDefault(item => item.DcItemName == parsedRow.ParameterName);

                if (existingRow == null)
                {
                    // 新增子項目
                    var newItem = new JsrSpcUploadInfoItem
                    {
                        JsrSpcUploadInfoSid = uploadInfo.JsrSpcUploadInfoSid,
                        DataLinkSid = uploadInfo.DataLinkSid,
                        JsrSpcUploadInfoItemSid = _dcMateService.GetDBSid(),
                        DcItemName = parsedRow.ParameterName,
                        DcItemValue = parsedRow.Value.ToString(),
                        SpcItemValue = spcValue.ToString(),
                        Lot = lot,
                        Wo = wo.Wo,
                        ReportTime = DateTime.Now,
                        ReportUser = UserID,
                        EquipName = EqpInfo.EqpNo,
                        Valid = parsedRow.Result == null,
                        Notes = parsedRow.Result == null ? "" : Convert.ToString(parsedRow.Result),
                        JsrSpcSummaryFlag = "PROCESS",
                        SendSPCTime = null
                    };
                    _dbContext.Insert(newItem);
                }
                else
                {
                    // 更新現有項目的值
                    existingRow.DcItemValue = parsedRow.Value.ToString();
                    existingRow.SpcItemValue = spcValue.ToString();
                    existingRow.ReportTime = DateTime.Now;
                    existingRow.ReportUser = UserID;
                    _dbContext.Update(existingRow);
                }

                // 標記 DC資料 為已處理
                selectedDcDatas.ForEach(p =>
                {
                    _dbContext.Execute($"update ZZ_JSR_QC_DC_DATA set PROCESS_FLAG='Y',  CREATE_USER='{UserID}', CREATE_TIME=GETDATE() WHERE DC_DATA_SID=@DC_DATA_SID", new { DC_DATA_SID = p.DcDataSID });
                });
            }
        }

        /// <summary>
        /// 載入 SPC 轉發資料
        /// </summary>
        private void LoadSpcTransferData()
        {
            SpcUploadInfo = null;
            DCMateService _dcMateService = DCMateService.CretaeInstance();
            JSRService _jsrService = JSRService.CretaeInstance();

            btnCompleteSPC.Visible = false;

            var spcFileName = ddlSPCFileName.SelectedValue;
            if (spcFileName == "")
            {
                //找出不是""的ddlSPCFileName.Item
                if (string.IsNullOrEmpty(spcFileName))
                {
                    foreach (ListItem item in ddlSPCFileName.Items)
                    {
                        if (!string.IsNullOrEmpty(item.Value))
                        {
                            spcFileName = item.Value;
                            break;
                        }
                    }
                }
            }
            var spcFileInfo = _jsrService.GetSPCFileInfo(txtSPCGroup.Text, spcFileName);
            if (spcFileInfo == null)
                return;
            var spcCtrls = _jsrService.GetSPCControlInfos(txtSPCGroup.Text, spcFileName);
            // 建立空的 JsrSpcUploadInfoItem 集合
            JsrSpcUploadInfoItems = new List<JsrSpcUploadInfoItem>();


            SpcUploadInfo = _jsrService.GetOrCreateSpcUploadInfoByLot(WoInfo, spcFileInfo, this.User.Identity.Name, _dcMateService.GetDBTime());
            if (SpcUploadInfo != null)
            {
                var uploadItems = _jsrService.GetSpcWaitUploadInfoItems(SpcUploadInfo);

                if (SPCGroup.Contains("洗槽水"))
                {
                    uploadItems = _jsrService.GetSpcUploadInfoItems(SpcUploadInfo);
                }
                // 遍歷 spcCtrls，檢查是否已存在於 uploadITems 中
                foreach (var ctrl in spcCtrls)
                {
                    // 檢查 uploadITems 中是否有相同的 DcItemName
                    var existingItem = uploadItems.FirstOrDefault(item => item.DcItemName == ctrl.CtrlName);

                    if (existingItem == null)
                    {


                        if (ctrl.SpcFunctionDescription != "" && ConfigurationManager.AppSettings["KemitekHost"] == "AGC")
                        {
                            // 需要進行公式計算的項目
                            // 使用改進的 CalculateFormulaValue 方法，傳入所有 SPC 控制項資訊
                            var dcItemValue = SpcFormulaCalculator.CalculateFormulaValue(
                                     ctrl.SpcFunctionDescription,
                                   uploadItems,
                                     spcCtrls);  // 傳入所有控制項，支援依賴項公式查找

                            // 格式化 dcItemValue，確保取小數點以下第二位，處理空值或 null 值
                            string formattedDcItemValue = "";
                            if (!string.IsNullOrEmpty(dcItemValue))
                            {
                                if (double.TryParse(dcItemValue, out double numericValue))
                                {
                                    formattedDcItemValue = Math.Round(numericValue, Convert.ToInt32(ctrl.CtrlPoint), MidpointRounding.AwayFromZero).ToString("F2");
                                }
                                else
                                {
                                    formattedDcItemValue = dcItemValue; // 保持原值（非數值型態）
                                }
                            }

                            // 如果不存在，新增一個空的 JsrSpcUploadInfoItem
                            uploadItems.Add(new JsrSpcUploadInfoItem
                            {
                                JsrSpcUploadInfoSid = SpcUploadInfo.JsrSpcUploadInfoSid,
                                DataLinkSid = SpcUploadInfo.DataLinkSid,
                                JsrSpcUploadInfoItemSid = _dcMateService.GetDBSid(),
                                DcItemName = ctrl.CtrlName,
                                DcItemValue = formattedDcItemValue, // 尚未傳送的資料
                                SpcItemValue = formattedDcItemValue, // 尚未傳送的資料
                                Lot = txtBatchNumber.Text,         // 可根據需求填入批號
                                Wo = txtWorkOrder.Text,          // 可根據需求填入工單
                                ReportTime = DateTime.Now,  // 尚未傳送，時間為空
                                ReportUser = UserID,  // 尚未傳送，使用者為空
                                JsrSpcSummaryFlag = "PROCESS",
                                Notes = ctrl.SpcFunctionDescription,
                                SendSPCTime = null
                            });

                        }
                        else
                        {
                            // 如果不存在，新增一個空的 JsrSpcUploadInfoItem
                            uploadItems.Add(new JsrSpcUploadInfoItem
                            {
                                DcItemName = ctrl.CtrlName,
                                DcItemValue = null, // 尚未傳送的資料
                                SpcItemValue = null, // 尚未傳送的資料
                                Lot = txtBatchNumber.Text,         // 可根據需求填入批號
                                Wo = txtWorkOrder.Text,          // 可根據需求填入工單
                                ReportTime = null,  // 尚未傳送，時間為空
                                ReportUser = null   // 尚未傳送，使用者為空
                            });
                        }
                    }
                }

                // 將未傳送的項目與已存在的項目合併
                JsrSpcUploadInfoItems.AddRange(uploadItems);
                // 建立 spcCtrls 的 CtrlName 順序索引
                var ctrlNameOrder = spcCtrls.Select((ctrl, index) => new { ctrl.CtrlName, Index = index })
                                            .ToDictionary(x => x.CtrlName, x => x.Index);
        
                // 按照 spcCtrls 的 CtrlName 順序排序 JsrSpcUploadInfoItems
                JsrSpcUploadInfoItems = JsrSpcUploadInfoItems
                    .OrderBy(item => ctrlNameOrder.ContainsKey(item.DcItemName) 
                        ? ctrlNameOrder[item.DcItemName] 
                        : int.MaxValue) // 如果找不到對應的 CtrlName，放在最後
                    .ToList();
                // 確保 Items 集合有初始化
                // 綁定到 GridView
                gvSpcTransfer.DataSource = JsrSpcUploadInfoItems;
                gvSpcTransfer.DataBind();

                if (KemitekHost == "JSR" && JsrSpcUploadInfoItems.Find(p => p.Notes != null && p.Notes.Contains("FAIL")) != null)
                {
                    btnCompleteSPC.Visible = false;
                    chkCompleteSpc.Visible = false;
                }
                else
                {
                    btnCompleteSPC.Visible = true;
                    chkCompleteSpc.Visible = true;
                }


            }
            else
            {
                JsrSpcUploadInfoItems = new List<JsrSpcUploadInfoItem>();
                gvSpcTransfer.DataSource = null;
                gvSpcTransfer.DataBind();
                btnCompleteSPC.Visible = false;
            }

        }


        /// <summary>
        /// 轉發 SPC 資料
        /// </summary>
        private bool TransferSPCData(string lot, List<string> selectedSpcIds, string targetSpcFile)
        {
            var spcFileCtrl = JsrSpcFileCtrlInfo;
            DCMateService _dcMateService = DCMateService.CretaeInstance();
            JSRService _jsrService = JSRService.CretaeInstance();
            DateTime reportTime = _dcMateService.GetDBTime();

            using (WeyuDBContext _dbContext = new WeyuDBContext())
            {

                foreach (var spcId in selectedSpcIds)
                {
                    JsrSpcUploadInfo spcUploadInfo = _jsrService.GetSpcUploadInfosBySID(spcId);
                    if (spcUploadInfo != null)
                    {
                        var id = _dcMateService.GetDBSid();
                        // 2. 不存在就新增一筆
                        var newUploadInfo = new JsrSpcUploadInfo
                        {
                            JsrSpcUploadInfoSid = id,
                            DataLinkSid = id,
                            Lot = lot,
                            Wo = spcUploadInfo.Wo,
                            SpcFileName = targetSpcFile,
                            SpcGroupName = spcUploadInfo.SpcGroupName,
                            ZzProdType = spcUploadInfo.ZzProdType,
                            PnCategoryNo = spcUploadInfo.PnCategoryNo,
                            PartCategory = spcUploadInfo.PartCategory,
                            JsrSpcSummaryFlag = "WAIT_COMPLETE",
                            IsFormula = "N",
                            DataSourceStringSpc = spcUploadInfo.DataSourceStringSpc,
                            WoDataSource = spcUploadInfo.WoDataSource,
                            ZzIsMitumant = "N",
                            ZzMesWoSpcMergeLot = "N", // 根據需要設置
                            ReportUser = UserID,
                            ReportTime = reportTime,
                        };
                        _dbContext.Insert(newUploadInfo);
                        // 確保 Items 集合有初始化
                        newUploadInfo.Items = new List<JsrSpcUploadInfoItem>();

                        spcUploadInfo.Items.ForEach(p =>
                        {
                            // 新增子項目
                            var newItem = new JsrSpcUploadInfoItem
                            {
                                JsrSpcUploadInfoSid = id,
                                DataLinkSid = id,
                                JsrSpcUploadInfoItemSid = _dcMateService.GetDBSid(),
                                DcItemName = p.DcItemName,
                                DcItemValue = p.DcItemValue,
                                SpcItemValue = p.DcItemValue,
                                Lot = txtBatchNumber.Text,         // 可根據需求填入批號
                                Wo = txtWorkOrder.Text,          // 可根據需求填入工單
                                ReportTime = reportTime,
                                ReportUser = UserID,
                                EquipName = p.EquipName,
                                Valid = p.Valid,
                                Notes = p.Notes,
                                JsrSpcSummaryFlag = "PROCESS",
                                Formula = p.Formula
                            };
                            _dbContext.Insert(newItem);
                        });

                    }
                }

                return true;
            }
        }


        /// <summary>
        /// 根據狀態獲取 CSS 類別
        /// </summary>
        protected string GetStatusClass(string status)
        {
            switch (status)
            {
                case "Pending":
                    return "status-badge status-waiting";
                case "Transferred":
                    return "status-badge status-complete";
                case "Failed":
                    return "status-badge status-error";
                default:
                    return "status-badge";
            }
        }

        /// <summary>
        /// 根據狀態獲取顯示文字
        /// </summary>
        protected string GetStatusText(string status)
        {
            switch (status)
            {
                case "Pending":
                    return "待轉發";
                case "Transferred":
                    return "已轉發";
                case "Failed":
                    return "轉發失敗";
                default:
                    return status;
            }
        }

        /// <summary>
        /// 顯示客戶端訊息
        /// </summary>
        private void ShowClientMessage(string message, MessageType messageType)
        {
            // 將換行符號轉換為 HTML 換行標籤
            string formattedMessage = message.Replace("\n", "<br>");
            string encodedMessage = HttpUtility.JavaScriptStringEncode(formattedMessage);
            string type = "info";
            switch (messageType)
            {
                case MessageType.Success:
                    type = "success";
                    break;
                case MessageType.Error:
                    type = "error";
                    break;
                case MessageType.Warning:
                    type = "warning";
                    break;
                case MessageType.Info:
                    type = "info";
                    break;
            }

            string script = $"showToast('{type}', '{encodedMessage}');";
            ScriptManager.RegisterStartupScript(this, GetType(), "toastMsg", script, true);
        }
        private void ShowClientMessage(Exception ex, string description = "")
        {
            ShowClientMessage(ex.Message, MessageType.Error);
            try
            {
                using (WeyuDBContext _dbContext = new WeyuDBContext())
                {
                    var log = new ZzLog
                    {
                        LogType = "ERROR",
                        LogText = ex.Message,
                        LogText1 = ex.StackTrace,
                        LogText2 = description,
                        Process = "ExcelParseService",
                        CreateUser = Environment.UserName, // 或自訂帳號名
                        CreateTime = DateTime.Now
                    };

                    _dbContext.Insert(log);
                }
            }
            catch
            {

            }

        }


        /// <summary>
        /// 比對測量值是否在上下限範圍內，返回結果
        /// </summary>
        /// <param name="measuredValue">測量值</param>
        /// <param name="lowerLimit">下限</param>
        /// <param name="upperLimit">上限</param>
        /// <returns>合規返回 "OK"，不合規返回 "NG"</returns>
        private string GetResult(double measuredValue, double lowerLimit, double upperLimit)
        {
            if (JsrSpcFileCtrlInfo.CtrlName.Contains("TSC"))
            {
                // TSC 特殊處理：單點不判斷管制限，結果設為空白
                return "";
            }
            // 檢查下限
            if (!double.IsNaN(lowerLimit) && measuredValue < lowerLimit)
            {
                return "OOC";
            }

            // 檢查上限
            if (!double.IsNaN(upperLimit) && measuredValue > upperLimit)
            {
                return "OOC";
            }

            return "";
        }

        private void ExportSpcItemsToExcel(string spcUploadInfoSid)
        {
            JSRService _jSRSrv = JSRService.CretaeInstance();
            var info = _jSRSrv.GetSpcUploadInfosBySID(spcUploadInfoSid);
            if (info == null || info.Items == null || info.Items.Count == 0)
                return;

            IWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet("SPC");

            IRow headerRow = sheet.CreateRow(0);
            for (int i = 0; i < info.Items.Count; i++)
            {
                headerRow.CreateCell(i).SetCellValue(info.Items[i].DcItemName);
            }

            IRow dataRow = sheet.CreateRow(1);
            for (int i = 0; i < info.Items.Count; i++)
            {
                dataRow.CreateCell(i).SetCellValue(Convert.ToString(info.Items[i].DcItemValue));
            }

            using (var ms = new MemoryStream())
            {
                workbook.Write(ms);
                Response.Clear();
                Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                string fileName = $"SPC_{info.Lot}_{info.SpcFileName}.xlsx";
                Response.AddHeader("Content-Disposition", $"attachment;filename={fileName}");
                Response.BinaryWrite(ms.ToArray());
                Response.End();
            }
        }

        /// <summary>
        /// 清除畫面所有輸入和顯示的內容
        /// </summary>
        private void ClearScreen()
        {
            // 清空輸入欄位
            txtMachine.Text = string.Empty;
            ttbMachineType.Text = string.Empty;
            txtBatchNumber.Text = string.Empty;
            txtBatchNumber.ReadOnly = false;
            lblSampleName.Text = string.Empty;
            txtWorkOrder.Text = string.Empty;
            txtProductCode.Text = string.Empty;
            txtProductName.Text = string.Empty;
            lblParaDescr.Text = string.Empty;
            lblParaDescr.Visible = false;

            EqpInfo = null;
            JsrSpcFileCtrlInfo = null;
            JsrSpcUploadInfoItems = null;
            SpcUploadInfo = null;
            WoInfo = null;
            DCAllDatas = new List<JsrQcDcData>();
            DCDatas = new List<DcData>();

            // 重設標籤狀態
            lblMachineStatus.Text = "未綁定";
            lblMachineStatus.CssClass = "status-badge status-waiting";

            // 隱藏面板
            pnlProductInfoSection.Visible = false;

            // 清空下拉選單
            ddlSPCFileName.Items.Clear();
            ddlInspectionItem.Items.Clear();

            // 禁用按鈕
            btnUnbind.Visible = false;
            btnSaveSPC.Visible = false;

            // 清空表格
            gvDcData.DataSource = null;
            gvDcData.DataBind();
            ScriptManager.RegisterStartupScript(this, GetType(), "clearSelected", "clearSelected();", true);

            gvLayerInfo.DataSource = null;
            gvLayerInfo.DataBind();
            gvSpcTransfer.DataSource = null;
            gvSpcTransfer.DataBind();

            // 重設取樣數量
            hdnRequiredSampleCount.Value = "0";
            litRequiredCount.Text = "0";


            // 清理手動輸入面板
            pnlManualInput.Visible = false;
            txtManualValue.Text = string.Empty;
            txtManualRemark.Text = string.Empty;
            txtManualLSL.Text = string.Empty;
            txtManualUSL.Text = string.Empty;
            litManualUnit.Text = "--";

            LCL = double.NaN;
            UCL = double.NaN;
        }

        private double CalculateAverageSpcValue(List<DcData> selectedDcDatas)
        {
            if (selectedDcDatas == null || !selectedDcDatas.Any())
            {
                throw new ArgumentException("selectedDcDatas 不能為空！");
            }


            // 排序數據
            var sortedValues = selectedDcDatas.Select(data => (decimal)data.SpcValue).OrderBy(value => value).ToList();

            if (EqpInfo.EqpName.ToLower() == "smart6")//smart6
            {
                // 移除最大值和最小值
                sortedValues.RemoveAt(0); // 移除最小值
                sortedValues.RemoveAt(sortedValues.Count - 1); // 移除最大值
                decimal max = sortedValues.Max();
                decimal min = sortedValues.Min();
                decimal average = sortedValues.Average();
            
                if ((max - min) > 0.1m)
                {
                    throw new InvalidOperationException("數據範圍超出允許範圍 (MAX-MIN ≤ 0.10%)！");
                }
                return (double)Math.Round(average, 2, MidpointRounding.AwayFromZero); // 傳統四捨五入
            }
            else if (EqpInfo.EqpName.ToLower() == "smart5")//smart5
            {
                decimal max = sortedValues.Max();
                decimal min = sortedValues.Min();
                decimal average = sortedValues.Average();

                if ((max - min) > 0.05m)
                {
                    throw new InvalidOperationException("數據範圍超出允許範圍 (MAX-MIN ≤ 0.05%)！");
                }

                return (double)Math.Round(average, 2, MidpointRounding.AwayFromZero); // 傳統四捨五入
            }
            if (EqpInfo.EqpNo == "Q02-7" || EqpInfo.EqpNo == "Q02-8")
            {
                //if (JsrSpcFileCtrlInfo.SpcGroupName == "JSR-In Process")
                //{
                //    var tmpvalue = (double)Math.Round(selectedDcDatas.Average(data => (decimal)data.SpcValue), 2, MidpointRounding.AwayFromZero); // 傳統四捨五入
                //    return (double)Math.Round(tmpvalue, 0, MidpointRounding.AwayFromZero); // 傳統四捨五入
                //}
                //else if (JsrSpcFileCtrlInfo.SpcGroupName.Contains("洗槽水"))
                //{
                //    return (double)Math.Ceiling(selectedDcDatas.Average(data => (decimal)data.SpcValue));
                //}
                //else
                //{
                    return (double)Math.Round(selectedDcDatas.Average(data => (decimal)data.SpcValue), 1, MidpointRounding.AwayFromZero); // 傳統四捨五入
                //}
            }
            if (selectedDcDatas[0].ControlItem.ToUpper().Contains("PH"))
            {
                if (JsrSpcFileCtrlInfo.SpcGroupName == "JSR-In Process")
                    return (double)Math.Round(selectedDcDatas.Average(data => (decimal)data.SpcValue), 2, MidpointRounding.AwayFromZero); // 傳統四捨五入
            }
            else if (selectedDcDatas[0].ControlItem.ToUpper().Contains("比重"))
            {
                return (double)Math.Round(selectedDcDatas.Average(data => (decimal)data.SpcValue), 3, MidpointRounding.AwayFromZero); // 傳統四捨五入
            }

            return (double)selectedDcDatas.Average(data => (decimal)data.SpcValue);
        }

        #endregion

        #region 自定義類別

        /// <summary>
        /// 訊息類型枚舉
        /// </summary>
        private enum MessageType
        {
            Success,
            Error,
            Warning,
            Info
        }

        /// <summary>
        /// 批號資訊類別
        /// </summary>
        private class BatchInfo
        {
            public string WorkOrder { get; set; }
            public string ProductCode { get; set; }
            public string ProductName { get; set; }
        }

        /// <summary>
        /// 檢驗項目類別
        /// </summary>
        private class InspectionItem
        {
            public string Id { get; set; }
            public string Name { get; set; }
            public int SampleCount { get; set; }
        }

        /// <summary>
        /// DC 資料類別
        /// </summary>
        private class DcData
        {
            public decimal DcDataSID { get; set; }
            public decimal Seq { get; set; }
            public string Batch { get; set; }

            public string Parameter { get; set; }
            public string ControlItem { get; set; }
            public string Unit { get; set; }
            public double LowerLimit { get; set; }
            public double UpperLimit { get; set; }
            public string Machine { get; set; }
            public string ParamDesc { get; set; }
            public double MeasuredValue { get; set; }
            public string DcTime { get; set; }
            public double SpcValue { get; set; }
            public string Result { get; set; }
            public string ProcessName { get; set; }
            public string BatchData { get; set; }
        }

        #endregion
    }
}
