using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using WeYuFunctionLibrary;
using WeYuDB;
using System.Data;
using System.IO;
using System.Drawing.Printing;
using System.Drawing.Imaging;
using System.Text;

using System.Transactions;

namespace KemitekWebSolution.ZZ_AGC
{
    public class GridViewTemplate : ITemplate
    {
        private DataControlRowType templateType;
        private string columnName;
        private bool DisplaySubTitle = false;
        public GridViewTemplate(DataControlRowType type, string colname, bool subtitle)
        {
            templateType = type;
            columnName = colname;
            DisplaySubTitle = subtitle;
        }

        public void InstantiateIn(System.Web.UI.Control container)
        {
            switch (templateType)
            {
                case DataControlRowType.Header:
                    break;
                case DataControlRowType.DataRow:
                    break;
                default:
                    break;
            }
        }
    }

    public partial class AGCDataModify : WebUIBaseClass
    {
        DataTable dtAGCItem
        {
            get
            {
                if (ViewState["dtAGCItem"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtAGCItem"];
                }
            }
            set
            {
                ViewState["dtAGCItem"] = value;
            }
        }

        DataTable dtSfa
        {
            get
            {
                if (ViewState["dtSfa"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtSfa"];
                }
            }
            set
            {
                ViewState["dtSfa"] = value;
            }
        }

        DataTable dtSfb
        {
            get
            {
                if (ViewState["dtSfb"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtSfb"];
                }
            }
            set
            {
                ViewState["dtSfb"] = value;
            }
        }

        DataTable dtSfc
        {
            get
            {
                if (ViewState["dtSfc"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtSfc"];
                }
            }
            set
            {
                ViewState["dtSfc"] = value;
            }
        }

        DataTable dtSfd
        {
            get
            {
                if (ViewState["dtSfd"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtSfd"];
                }
            }
            set
            {
                ViewState["dtSfd"] = value;
            }
        }

        DataTable dtSfe
        {
            get
            {
                if (ViewState["dtSfe"] == null)
                {
                    return null;
                }
                else
                {
                    return (DataTable)ViewState["dtSfe"];
                }
            }
            set
            {
                ViewState["dtSfe"] = value;
            }
        }

        private int DefaultPixelWidth
        {
            get
            {
                if (Request["WIDTH"] == null)
                {
                    return 110;
                }
                else
                {
                    return Request["WIDTH"].ToString().ToInt16OrDefault(80);
                }
            }
        }

        private string ReportDay
        {
            get
            {
                if (lblReportDay.Text.Length == 0)
                {
                    throw new Exception("請選擇日期!");
                }
                else if (ddlAgcGroup.SelectedValue == "AGC填充組")
                {
                    //如果是填充組則將日期條件減一天
                    return DateTime.Parse(lblReportDay.Text).AddDays(-1).ToString("yyyy-MM-dd");
                }
                return lblReportDay.Text;
            }
        }

        //public string user;

        protected void Page_Load(object sender, EventArgs e)
        {
            try
            {
                if (!Page.IsPostBack)
                {
                    initData();
                    ShowData();
                }
            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }
        private void initData()
        {
            //user's account_no
            //user = Convert.ToString(Session["UserACCOUNT"]).Trim();
            lblReportDay.Text = NowTime.ToDateTime().ToString("yyyy-MM-dd");
            btnOK.Enabled = false;
            btn_copy.Enabled = false;
            dtSfa = null;
            dtSfb = null;
            dtSfc = null;
            dtSfd = null;
            dtSfe = null;
            dtAGCItem = null;
            gvAgcData.Columns.Clear();
            gvAgcData.DataSource = null;
            gvAgcData.DataBind();
            DdlData();
        }
        public void ShowData()
        {

        }
        //依據帳號顯示群組資料
        public void DdlData()
        {
            string sql = @" SELECT GROUP_NAME FROM SEC_USERGROUP WHERE GROUP_SID IN
                            ( SELECT GROUP_SID FROM SEC_USERGROUP_USER_LIST WHERE USER_SID = 
                            (SELECT USER_SID FROM SEC_USER WHERE ACCOUNT_NO = '" + LoginUser + "')) AND AGC_FLAG = 'Y'";
            DataTable dt_GroupData = query.Get_Reader(sql);
            ddlAgcGroup.DataSource = dt_GroupData;
            ddlAgcGroup.DataTextField = "GROUP_NAME";
            ddlAgcGroup.DataValueField = "GROUP_NAME";
            ddlAgcGroup.DataBind();
        }


        protected void Button1_Click(object sender, EventArgs e)
        {
            Calendar1.Visible = true;
        }

        protected void Calendar1_SelectionChanged(object sender, EventArgs e)
        {
            try
            {
                Calendar1.Visible = false;
                lblReportDay.Text = Calendar1.SelectedDate.ToString("yyyy-MM-dd") + " ";
                log.Info("Calendar1_SelectionChanged");
                QueryData();
                log.Info("QueryData_Finish");
            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }


        protected void ddlAgcGroup_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                QueryData();
            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }

        protected void btnQueryWO_Click(object sender, EventArgs e)
        {
            try
            {
                QueryData();
            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }

        private void QueryData()
        {
            btnOK.Enabled = false;
            btn_copy.Enabled = false;
            dtAGCItem = null;
            dtSfa = null;
            dtSfb = null;
            dtSfc = null;
            dtSfd = null;
            dtSfe = null;
            gvAgcData.Columns.Clear();
            gvAgcData.DataSource = null;
            gvAgcData.DataBind();

            commfun = new CommonFunction(query);
            wipfun = new WipFunction(query);

            // string REPORT_DAY = "2021-07-20"; txtLot.Text.Trim();
            //if (LOT == "")
            //{
            //    ShowErrorMessage(lblMessage, "請輸入批號!");
            //    return;
            //}
            //DataTable dtAgcGroup = query.GetTable("ZZ_AGC_GROUP", "AGC_GROUP_TYPE_NAME", "調整組");
            //if (dtAgcGroup == null || dtAgcGroup.Rows.Count == 0)
            //{
            //    ShowErrorMessage(lblMessage, "批號不存在!");
            //    return;
            //}


            string sql = "";
            //處理一日製程
            if (ddlAgcGroup.SelectedValue == "AGC填充組")
            {
                sql = @"SELECT * FROM V_TC_SFA_FILE2 WHERE TC_SFA01='{0}' ORDER BY tc_sfd03";
            }
            else
            {
                sql = @"SELECT * FROM V_TC_SFA_FILE WHERE TC_SFA01='{0}' ORDER BY TC_SFA02";
            }
            sql = string.Format(sql, ReportDay);
            dtSfa = query.Get_Reader(sql);
            if (dtSfa == null || dtSfa.Rows.Count == 0)
            {
                throw new Exception("SFA不存在!");
            }

            sql = @"SELECT * FROM V_TC_SFB_FILE WHERE TC_SFB01='{0}'"; 
            sql = string.Format(sql, ReportDay);
            dtSfb = query.Get_Reader(sql);

            sql = @"SELECT * FROM V_TC_SFC_FILE WHERE TC_SFC01='{0}'";
            sql = string.Format(sql, ReportDay);
            dtSfc = query.Get_Reader(sql);

            sql = @"SELECT * FROM V_TC_SFD_FILE WHERE TC_SFD01='{0}'";
            sql = string.Format(sql, ReportDay);
            dtSfd = query.Get_Reader(sql);

            sql = @"SELECT * FROM V_TC_SFE_FILE WHERE TC_SFE03='{0}'";
            sql = string.Format(sql, ReportDay);
            dtSfe = query.Get_Reader(sql);


            dtAGCItem = query.GetTable("V_ZZ_AGC_GROUP_MODIFY", "AGC_GROUP_TYPE_NAME", ddlAgcGroup.SelectedValue, "DISPLAY_SEQ");
            if (dtAGCItem == null || dtAGCItem.Rows.Count == 0)
            {
                throw new Exception("請設定組別欄位設定!");
            }
            log.Info("START_動態產生GRID");
            #region 動態產生GRID

            int GridViewWidth = 0;
            gvAgcData.Columns.Clear();

            BoundField bf = new BoundField();
            bf.DataField = "DISPLAY_COLUMN_NAME";
            bf.HeaderText = "顯示名稱";
            bf.HeaderStyle.CssClass = "Lang";
            bf.ItemStyle.Width = Unit.Pixel(DefaultPixelWidth);
            bf.ItemStyle.Wrap = false;
            bf.HeaderStyle.Width = Unit.Pixel(DefaultPixelWidth);
            bf.HeaderStyle.Wrap = false;
            gvAgcData.Columns.Add(bf);
            GridViewWidth += DefaultPixelWidth;


            #region 用最大點數先產生所有的Temp Field
            int MaxTestPoint = dtSfa.Rows.Count;// dtQCItem.Compute("MAX(SAMPLE_SIZE)", "").ToInt32OrDefault(0);
            TemplateField bfield;
            for (int i = 1; i <= MaxTestPoint; i++)
            {
                bfield = new TemplateField();
                bfield.HeaderText = dtSfa.Rows[i - 1]["TC_SFA05"].ToString();
                bfield.ItemTemplate = new GridViewTemplate(DataControlRowType.DataRow, i.ToString(), true);
                bfield.ItemStyle.HorizontalAlign = HorizontalAlign.Center;
                bfield.ItemStyle.Width = Unit.Pixel(DefaultPixelWidth);
                bfield.HeaderStyle.Width = Unit.Pixel(DefaultPixelWidth);
                bfield.HeaderStyle.HorizontalAlign = HorizontalAlign.Center;
                bfield.ItemStyle.Wrap = true;
                gvAgcData.Columns.Add(bfield);
                GridViewWidth += DefaultPixelWidth;
            }
            #endregion

            gvAgcData.Width = Unit.Pixel(GridViewWidth);
            gvAgcData.DataSource = dtAGCItem;
            log.Info("START_DataBind()");
            gvAgcData.DataBind();
            log.Info("END_DataBind()");

            #endregion
            btnOK.Enabled = true;
            btn_copy.Enabled = true;
        }




        protected void gvAgcData_RowDataBound(object sender, GridViewRowEventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }

        public string DataTableFindValue(DataTable dt, string ConditionString, string ReturnColumn)
        {
            DataRow[] rows = dt.Select(ConditionString);
            if (rows != null && rows.Length >= 1)
            {
                return rows[0][ReturnColumn].ToString();
            }
            else
            {
                return "";
            }
        }


        private int InitCellIndex = 1;
        protected void gvAgcData_RowCreated(object sender, GridViewRowEventArgs e)
        {
            try
            {
                switch (e.Row.RowType)
                {
                    case DataControlRowType.DataRow:

                        #region Display Dyamic Control
                        //  int SAMPLE_SIZE = Convert.ToInt32(dtQCItem.Rows[e.Row.DataItemIndex]["SAMPLE_SIZE"]);
                        //  string DATA_TYPE = dtQCItem.Rows[e.Row.DataItemIndex]["DATA_TYPE"].ToString().ToUpper().Trim();
                        int ControlIndex = 1;

                        //string THROW_SPC = dtQCItem.Rows[e.Row.DataItemIndex]["THROW_SPC"].ToString();
                        //string UCL = dtQCItem.Rows[e.Row.DataItemIndex]["UCL"].ToString();
                        //string USL = dtQCItem.Rows[e.Row.DataItemIndex]["USL"].ToString();
                        //string LCL = dtQCItem.Rows[e.Row.DataItemIndex]["LCL"].ToString();
                        //string LSL = dtQCItem.Rows[e.Row.DataItemIndex]["LSL"].ToString();
                        //string TARGET = dtQCItem.Rows[e.Row.DataItemIndex]["TARGET"].ToString();
                        //if (DATA_TYPE == "DECIMAL" || DATA_TYPE == "INT")
                        //{
                        //    string SPEC = "";
                        //    if (USL.IsNullOrEmpty() == false) { SPEC += @"USL:" + USL + Environment.NewLine; }
                        //    if (UCL.IsNullOrEmpty() == false) { SPEC += "UCL:" + UCL + Environment.NewLine; }
                        //    if (TARGET.IsNullOrEmpty() == false) { SPEC += "TARGET:" + TARGET + Environment.NewLine; }
                        //    if (LCL.IsNullOrEmpty() == false) { SPEC += "LCL:" + LCL + Environment.NewLine; }
                        //    if (LSL.IsNullOrEmpty() == false) { SPEC += "LSL:" + LSL; }
                        //    e.Row.Cells[InitCellIndex - 1].Text = SPEC;
                        //}

                        //e.Row.Cells[InitCellIndex - 1].ToolTip = @"DATA TYPE:" + DATA_TYPE + Environment.NewLine
                        //+ "THROW_SPC:" + THROW_SPC + Environment.NewLine
                        //+ "USL:" + USL + Environment.NewLine
                        //+ "UCL:" + UCL + Environment.NewLine
                        //+ "TARGET:" + TARGET + Environment.NewLine
                        //+ "LCL:" + LCL + Environment.NewLine
                        //+ "LSL:" + LSL;

                        TextBox ttb = new TextBox();
                        //RadioButtonList rbtnlist = new RadioButtonList();
                        //rbtnlist.RepeatDirection = RepeatDirection.Horizontal;
                        //System.Web.UI.WebControls.ListItem itemY = new System.Web.UI.WebControls.ListItem("Y", "Y");
                        //System.Web.UI.WebControls.ListItem itemN = new System.Web.UI.WebControls.ListItem("N", "N");
                        //for (int i = InitCellIndex; i < (InitCellIndex + dtSfa.Rows.Count); i++)
                        string EDIT_TABLE_NAME = dtAGCItem.Rows[e.Row.DataItemIndex]["EDIT_TABLE_NAME"].ToString().ToUpper().Trim();
                        string EDIT_COLUMN_NAME = dtAGCItem.Rows[e.Row.DataItemIndex]["EDIT_COLUMN_NAME"].ToString().Trim();
                        string EDIT_WHERE_SQL = dtAGCItem.Rows[e.Row.DataItemIndex]["EDIT_WHERE_SQL"].ToString().Trim();
                        string COPY_TABLE_NAME = dtAGCItem.Rows[e.Row.DataItemIndex]["COPY_TABLE_NAME"].ToString().ToUpper().Trim();
                        string COPY_COLUMN_NAME = dtAGCItem.Rows[e.Row.DataItemIndex]["COPY_COLUMN_NAME"].ToString().ToUpper().Trim();
                        string COPY_WHERE_SQL = dtAGCItem.Rows[e.Row.DataItemIndex]["COPY_WHERE_SQL"].ToString().Trim();
                        string EditValue = "";
                        string AGC_LOT = "";
                        string CopyValue = "";
                        string ConditionString;
                        string CopyConditionString;
                        for (int i = 0; i < dtSfa.Rows.Count; i++)
                        {
                            e.Row.Cells[InitCellIndex + i].Controls.Clear();
                            AGC_LOT = dtSfa.Rows[i]["TC_SFA05"].ToString();
                           // LogMsg(i + " " + AGC_LOT);
                            ConditionString = string.Format(EDIT_WHERE_SQL, ReportDay, AGC_LOT);
                            CopyConditionString = string.Format(COPY_WHERE_SQL, ReportDay, AGC_LOT);
                            // LogMsg(i + " " + ConditionString);
                            #region Get Table Value
                            if (EDIT_TABLE_NAME == "TC_SFA_FILE")
                            {
                                EditValue = dtSfa.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                            }
                            if (EDIT_TABLE_NAME == "TC_SFB_FILE")
                            {
                                if (dtSfb != null && dtSfb.Rows.Count > 0)
                                {
                                    // dtSfb.AsEnumerable().FirstOrDefault(p => p["TC_SFB02"].ToString() == AGC_LOT AND ).ToString();
                                    // ConditionString = string.Format(EDIT_WHERE_SQL, ReportDay, AGC_LOT); // "TC_SFB01 ='"+ ReportDay+"' AND TC_SFB02='" + AGC_LOT +"'";
                                    EditValue = DataTableFindValue(dtSfb, ConditionString, EDIT_COLUMN_NAME);// dtSfb.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                }
                                
                            }
                            if (EDIT_TABLE_NAME == "TC_SFC_FILE")
                            {
                                if (dtSfc != null && dtSfc.Rows.Count > 0)
                                {
                                    EditValue = DataTableFindValue(dtSfc, ConditionString, EDIT_COLUMN_NAME);
                                    //EditValue = dtSfc.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                }
                                
                            }
                            if (EDIT_TABLE_NAME == "TC_SFD_FILE")
                            {
                                if (dtSfd != null && dtSfd.Rows.Count > 0)
                                {
                                    EditValue = DataTableFindValue(dtSfd, ConditionString, EDIT_COLUMN_NAME);
                                    // EditValue = dtSfd.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                }
                                
                            }
                            if (EDIT_TABLE_NAME == "TC_SFE_FILE")
                            {
                                if (dtSfe != null && dtSfe.Rows.Count > 0)
                                {
                                    EditValue = DataTableFindValue(dtSfe, ConditionString, EDIT_COLUMN_NAME);
                                    // EditValue = dtSfe.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                }
                               
                            }
                            #endregion

                            #region Get Table Copy Value
                            if (COPY_TABLE_NAME == "TC_SFA_FILE")
                            {
                                if(dtSfa.Rows[i][COPY_COLUMN_NAME].ToString().IsNullOrEmpty() == false)
                                {
                                    CopyValue = dtSfa.Rows[i][COPY_COLUMN_NAME].ToString().Trim();
                                }                                
                            }
                            if (COPY_TABLE_NAME == "TC_SFB_FILE")
                            {
                                if (dtSfb.Rows[i][COPY_COLUMN_NAME].ToString().IsNullOrEmpty() == false)
                                {
                                    if (dtSfb != null && dtSfb.Rows.Count > 0)
                                    {
                                        // dtSfb.AsEnumerable().FirstOrDefault(p => p["TC_SFB02"].ToString() == AGC_LOT AND ).ToString();
                                        // ConditionString = string.Format(EDIT_WHERE_SQL, ReportDay, AGC_LOT); // "TC_SFB01 ='"+ ReportDay+"' AND TC_SFB02='" + AGC_LOT +"'";
                                        CopyValue = DataTableFindValue(dtSfb, CopyConditionString, COPY_COLUMN_NAME);// dtSfb.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                    }
                                }
                            }
                            if (COPY_TABLE_NAME == "TC_SFC_FILE")
                            {
                                if (dtSfc.Rows[i][COPY_COLUMN_NAME].ToString().IsNullOrEmpty() == false)
                                {
                                    if (dtSfc != null && dtSfc.Rows.Count > 0)
                                    {
                                        CopyValue = DataTableFindValue(dtSfc, CopyConditionString, COPY_COLUMN_NAME);
                                        //EditValue = dtSfc.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                    }
                                }
                            }
                            if (COPY_TABLE_NAME == "TC_SFD_FILE")
                            {
                                if (dtSfd.Rows[i][COPY_COLUMN_NAME].ToString().IsNullOrEmpty() == false)
                                {
                                    if (dtSfd != null && dtSfd.Rows.Count > 0)
                                    {
                                        CopyValue = DataTableFindValue(dtSfd, CopyConditionString, COPY_COLUMN_NAME);
                                        // EditValue = dtSfd.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                    }
                                }
                            }
                            if (COPY_TABLE_NAME == "TC_SFE_FILE")
                            {
                                if (dtSfe.Rows[i][COPY_COLUMN_NAME].ToString().IsNullOrEmpty() == false)
                                {
                                    if (dtSfe != null && dtSfe.Rows.Count > 0)
                                    {
                                        CopyValue = DataTableFindValue(dtSfe, CopyConditionString, COPY_COLUMN_NAME);
                                        // EditValue = dtSfe.Rows[i][EDIT_COLUMN_NAME].ToString().Trim();
                                    }
                                }
                            }
                            #endregion

                            if (dtAGCItem.Rows[e.Row.DataItemIndex]["EDIT_FLAG"].ToString() == "Y")
                            {
                                #region TextBox
                                ttb = new TextBox();
                                ttb.Width = Unit.Pixel(DefaultPixelWidth);
                                ttb.Visible = true;

                                // type='number' pattern='[0-9.]*' step='0.0001' min='1'
                                //if (DATA_TYPE == "DECIMAL" || DATA_TYPE == "INT")
                                //{
                                //    ttb.Attributes.Add("type", "number");
                                //    ttb.Attributes.Add("pattern", "[0-9.]*");
                                //    ttb.Attributes.Add("step", "0.00001");
                                //    if (DATA_TYPE == "INT")
                                //    {
                                //        ttb.Attributes.Add("pattern", "\\d*");
                                //        ttb.Attributes.Add("step", "1");
                                //        //ttb.Attributes.Add("min", "0");
                                //    }
                                //}
                                ttb.ID = "ttb_" + ControlIndex.ToString();// +"_" + e.Row.DataItemIndex + "_" + i;      
                                ttb.Text = EditValue;
                                //ttb.Text = "ttb_" + ControlIndex.ToString(); 
                                ttb.ToolTip = CopyValue;
                                CopyValue = "";
                                e.Row.Cells[InitCellIndex + i].Controls.Add(ttb);
                                #endregion
                            }
                            else
                            {
                                e.Row.Cells[InitCellIndex + i].Wrap = true;
                                e.Row.Cells[InitCellIndex + i].Attributes.Add("style", "word-break:break-all; word-wrap:break-word");
                                e.Row.Cells[InitCellIndex + i].Text = EditValue;
                            }
                            ControlIndex++;
                        }
                        #endregion

                        break;
                    default:
                        break;
                }
            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }



        protected void btnOK_Click(object sender, EventArgs e)
        {
            try
            {
                LogMsg("btnOK Click Start");
                string INPUT_USER = LoginUser;
                if (INPUT_USER == "")
                {
                    throw new Exception("請輸入使用者!");
                }
                DataTable dtInputUser = query.GetTable("SEC_USER", "ACCOUNT_NO", INPUT_USER);
                if (dtInputUser == null || dtInputUser.Rows.Count == 0)
                {
                    throw new Exception("帳號" + INPUT_USER + "不存在!");
                }
                List<string> sqls = new List<string>();
                string now = NowTime;
                TextBox ttb = new TextBox();
                UpdateBuilder ub = null;
                InsertBuilder ib = null;
                DataTable dtTables = dtAGCItem.DefaultView.ToTable(true, "EDIT_TABLE_NAME", "EDIT_FLAG");
                string AGC_LOT = "";
                string sql = "";
                string SelectSql = "";

                #region save 5 tables edit hist
                string sql_hist_a;
                string sql_hist_b;
                string sql_hist_c;
                string sql_hist_d;
                string sql_hist_e;
                sql_hist_a = @"INSERT INTO tc_sfa_file_hist (
                            tc_sfa01,
                            tc_sfa02,
                            tc_sfa03,
                            tc_sfa04,
                            tc_sfa05,
                            tc_sfa06,
                            tc_sfa07,
                            tc_sfa08,
                            tc_sfa09,
                            tc_sfa10,
                            tc_sfa11,
                            tc_sfa12,
                            tc_sfa13,
                            tc_sfa14,
                            tc_sfa15,
                            tc_sfa16,
                            tc_sfa17,
                            tc_sfa18,
                            tc_sfa19,
                            tc_sfa20,
                            tc_sfa21,
                            tc_sfa22,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            MODIFY_USER,
                            MODIFY_TIME
                            )
                            SELECT 
                            tc_sfa01,
                            tc_sfa02,
                            tc_sfa03,
                            tc_sfa04,
                            tc_sfa05,
                            tc_sfa06,
                            tc_sfa07,
                            tc_sfa08,
                            tc_sfa09,
                            tc_sfa10,
                            tc_sfa11,
                            tc_sfa12,
                            tc_sfa13,
                            tc_sfa14,
                            tc_sfa15,
                            tc_sfa16,
                            tc_sfa17,
                            tc_sfa18,
                            tc_sfa19,
                            tc_sfa20,
                            tc_sfa21,
                            tc_sfa22,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            '" + LoginUser + @"',
                            '" + now + @"'
                            FROM tc_sfa_file
                            WHERE TC_SFA01 = '" + ReportDay + "';";

                sql_hist_b = @"INSERT INTO tc_sfb_file_hist (
                            tc_sfb01,
                            tc_sfb02,
                            tc_sfb03,
                            tc_sfb04,
                            tc_sfb05,
                            tc_sfb06,
                            tc_sfb07,
                            tc_sfb08,
                            tc_sfb09,
                            tc_sfb10,
                            tc_sfb11,
                            tc_sfb12,
                            tc_sfb13,
                            tc_sfb14,
                            tc_sfb15,
                            tc_sfb16,
                            tc_sfb17,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            MODIFY_USER,
                            MODIFY_TIME
                            )
                            SELECT 
                            tc_sfb01,
                            tc_sfb02,
                            tc_sfb03,
                            tc_sfb04,
                            tc_sfb05,
                            tc_sfb06,
                            tc_sfb07,
                            tc_sfb08,
                            tc_sfb09,
                            tc_sfb10,
                            tc_sfb11,
                            tc_sfb12,
                            tc_sfb13,
                            tc_sfb14,
                            tc_sfb15,
                            tc_sfb16,
                            tc_sfb17,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            '" + LoginUser + @"',
                            '" + now + @"'
                            FROM tc_sfb_file
                            WHERE TC_SFB01 = '" + ReportDay + "';";

                sql_hist_c = @"INSERT INTO tc_sfc_file_hist (
                            tc_sfc01,
                            tc_sfc02,
                            tc_sfc03,
                            tc_sfc04,
                            tc_sfc05,
                            tc_sfc06,
                            tc_sfc07,
                            tc_sfc08,
                            tc_sfc09,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            MODIFY_USER,
                            MODIFY_TIME
                            )
                            SELECT 
                            tc_sfc01,
                            tc_sfc02,
                            tc_sfc03,
                            tc_sfc04,
                            tc_sfc05,
                            tc_sfc06,
                            tc_sfc07,
                            tc_sfc08,
                            tc_sfc09,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            '" + LoginUser + @"',
                            '" + now + @"'
                            FROM tc_sfc_file
                            WHERE TC_SFC01 = '" + ReportDay + "';";

                sql_hist_d = @"INSERT INTO tc_sfd_file_hist (
                            tc_sfd01,
                            tc_sfd02,
                            tc_sfd03,
                            tc_sfd04,
                            tc_sfd05,
                            tc_sfd06,
                            tc_sfd07,
                            tc_sfd08,
                            tc_sfd09,
                            tc_sfd10,
                            tc_sfd11,
                            tc_sfd12,
                            tc_sfd13,
                            tc_sfd14,
                            tc_sfd15,
                            tc_sfd16,
                            tc_sfd17,
                            tc_sfd18,
                            tc_sfd19,
                            tc_sfd20,
                            tc_sfd21,
                            tc_sfd22,
                            tc_sfd23,
                            tc_sfd24,
                            tc_sfd25,
                            tc_sfd26,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            MODIFY_USER,
                            MODIFY_TIME
                            )
                            SELECT 
                            tc_sfd01,
                            tc_sfd02,
                            tc_sfd03,
                            tc_sfd04,
                            tc_sfd05,
                            tc_sfd06,
                            tc_sfd07,
                            tc_sfd08,
                            tc_sfd09,
                            tc_sfd10,
                            tc_sfd11,
                            tc_sfd12,
                            tc_sfd13,
                            tc_sfd14,
                            tc_sfd15,
                            tc_sfd16,
                            tc_sfd17,
                            tc_sfd18,
                            tc_sfd19,
                            tc_sfd20,
                            tc_sfd21,
                            tc_sfd22,
                            tc_sfd23,
                            tc_sfd24,
                            tc_sfd25,
                            tc_sfd26,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            '" + LoginUser + @"',
                            '" + now + @"'
                            FROM tc_sfd_file
                            WHERE TC_SFD01 = '" + ReportDay + "';";


                sql_hist_e = @"INSERT INTO tc_sfe_file_hist (
                            tc_sfe01,
                            tc_sfe02,
                            tc_sfe03,
                            tc_sfe04,
                            tc_sfe05,
                            tc_sfe06,
                            tc_sfe07,
                            tc_sfe08,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            MODIFY_USER,
                            MODIFY_TIME
                            )
                            SELECT 
                            tc_sfe01,
                            tc_sfe02,
                            tc_sfe03,
                            tc_sfe04,
                            tc_sfe05,
                            tc_sfe06,
                            tc_sfe07,
                            tc_sfe08,
                            CREATE_USER,
                            CREATE_TIME,
                            EDIT_USER,
                            EDIT_TIME,
                            '" + LoginUser + @"',
                            '" + now + @"'
                            FROM tc_sfe_file
                            WHERE TC_SFE03 = '" + ReportDay + "';";

                //防止資料型態錯誤
                sql_hist_a = sql_hist_a.Replace("''", "NULL");
                sql_hist_b = sql_hist_b.Replace("''", "NULL");
                sql_hist_c = sql_hist_c.Replace("''", "NULL");
                sql_hist_d = sql_hist_d.Replace("''", "NULL");
                sql_hist_e = sql_hist_e.Replace("''", "NULL");

                LogMsg("" + sql_hist_a);
                LogMsg("" + sql_hist_b);
                LogMsg("" + sql_hist_c);
                LogMsg("" + sql_hist_d);
                LogMsg("" + sql_hist_e);

                sqls.Add(sql_hist_a);
                sqls.Add(sql_hist_b);
                sqls.Add(sql_hist_c);
                sqls.Add(sql_hist_d);
                sqls.Add(sql_hist_e);

                #endregion


                LogMsg("Check Exist Tables :" + dtTables.Rows.Count);
                for (int d = 0; d < dtTables.Rows.Count; d++)
                {
                    if (dtTables.Rows[d]["EDIT_FLAG"].ToString().ToUpper() != "Y")
                    {
                        continue;
                    }
                    string EDIT_TABLE_NAME = dtTables.Rows[d]["EDIT_TABLE_NAME"].ToString().ToUpper().Trim();
                    for (int a = 0; a < dtSfa.Rows.Count; a++)
                    {
                        AGC_LOT = dtSfa.Rows[a]["TC_SFA05"].ToString();
                        if (EDIT_TABLE_NAME == "TC_SFB_FILE")
                        {
                            #region
                            //SelectSql = "SELECT * FROM {0} WHERE TC_SFB01='{1}' AND TC_SFB02='{2}'";
                            //sql = string.Format(SelectSql, EDIT_TABLE_NAME, ReportDay, AGC_LOT);
                            //LogMsg(sql);
                            //bool ExistFlag = query.CheckExistData(sql);
                            //if (ExistFlag == false)
                            //{
                            //    ib = new InsertBuilder(EDIT_TABLE_NAME);
                            //    ib.Values("TC_SFB01", ReportDay);
                            //    ib.Values("TC_SFB02", AGC_LOT);
                            //    ib.Values("CREATE_USER", INPUT_USER);
                            //    ib.Values("CREATE_TIME", now);
                            //    ib.Values("EDIT_USER", INPUT_USER);
                            //    ib.Values("EDIT_TIME", now);
                            //    LogMsg("" + ib.GetStringSql());
                            //    sqls.Add(ib.GetStringSql());
                            //}
                            #endregion
                        }
                        else if (EDIT_TABLE_NAME == "TC_SFC_FILE")
                        {
                            #region
                            //SelectSql = "SELECT * FROM {0} WHERE TC_SFC01='{1}' AND TC_SFC04='{2}'";
                            //sql = string.Format(SelectSql, EDIT_TABLE_NAME, ReportDay, AGC_LOT);
                            //LogMsg(sql);
                            //bool ExistFlag = query.CheckExistData(sql);
                            //if (ExistFlag == false)
                            //{
                            //    ib = new InsertBuilder(EDIT_TABLE_NAME);
                            //    ib.Values("TC_SFC01", ReportDay);
                            //    ib.Values("TC_SFC02", AGC_LOT);
                            //    ib.Values("CREATE_USER", INPUT_USER);
                            //    ib.Values("CREATE_TIME", now);
                            //    ib.Values("EDIT_USER", INPUT_USER);
                            //    ib.Values("EDIT_TIME", now);
                            //    LogMsg("" + ib.GetStringSql());
                            //    sqls.Add(ib.GetStringSql());
                            //}
                            #endregion
                        }
                        else if (EDIT_TABLE_NAME == "TC_SFD_FILE")
                        {
                            #region
                            SelectSql = "SELECT * FROM {0} WHERE TC_SFD01='{1}' AND TC_SFD02='{2}'";
                            sql = string.Format(SelectSql, EDIT_TABLE_NAME, ReportDay, AGC_LOT);
                            LogMsg(sql);
                            bool ExistFlag = query.CheckExistData(sql);
                            if (ExistFlag == false)
                            {
                                ib = new InsertBuilder(EDIT_TABLE_NAME);
                                ib.Values("TC_SFD01", ReportDay);
                                ib.Values("TC_SFD02", AGC_LOT);
                                ib.Values("CREATE_USER", INPUT_USER);
                                ib.Values("CREATE_TIME", now);
                                ib.Values("EDIT_USER", INPUT_USER);
                                ib.Values("EDIT_TIME", now);
                                //防止資料型態錯誤 replace空白
                                LogMsg("" + ib.GetStringSql().Replace("''", "NULL"));
                                sqls.Add(ib.GetStringSql().Replace("''", "NULL"));
                            }
                            #endregion
                        }

                        else if (EDIT_TABLE_NAME == "TC_SFE_FILE")
                        {
                            #region
                            //SelectSql = "SELECT * FROM {0} WHERE TC_SFE03='{1}' AND TC_SFE02='{2}'";
                            //sql = string.Format(SelectSql, EDIT_TABLE_NAME, ReportDay, AGC_LOT);
                            //LogMsg(sql);
                            //bool ExistFlag = query.CheckExistData(sql);
                            //if (ExistFlag == false)
                            //{
                            //    ib = new InsertBuilder(EDIT_TABLE_NAME);
                            //    ib.Values("TC_SFE03", ReportDay);
                            //    ib.Values("TC_SFE02", AGC_LOT);
                            //    ib.Values("CREATE_USER", INPUT_USER);
                            //    ib.Values("CREATE_TIME", now);
                            //    ib.Values("EDIT_USER", INPUT_USER);
                            //    ib.Values("EDIT_TIME", now);
                            //    LogMsg("" + ib.GetStringSql());
                            //    sqls.Add(ib.GetStringSql());
                            //}
                            #endregion
                        }
                    }
                }


                LogMsg(" dtAGCItem :" + dtAGCItem.Rows.Count);
                for (int i = 0; i < dtAGCItem.Rows.Count; i++)
                {
                    if (dtAGCItem.Rows[i]["EDIT_FLAG"].ToString().ToUpper() != "Y")
                    {
                        continue;
                    }
                    string EDIT_TABLE_NAME = dtAGCItem.Rows[i]["EDIT_TABLE_NAME"].ToString().ToUpper().Trim();
                    string EDIT_COLUMN_NAME = dtAGCItem.Rows[i]["EDIT_COLUMN_NAME"].ToString().Trim();
                    string EDIT_WHERE_SQL = dtAGCItem.Rows[i]["EDIT_WHERE_SQL"].ToString().Trim();
                    string UpdateSqlFormat = @"UPDATE {0} SET {1}='{2}',EDIT_USER = '"+ INPUT_USER+"',EDIT_TIME = '"+now+"' WHERE {3}";
                    string DataValue = "";
                    //if (EDIT_TABLE_NAME == "TC_SFA_FILE")
                    //{
                    for (int d = 0; d < dtSfa.Rows.Count; d++)
                    {
                        AGC_LOT = dtSfa.Rows[d]["TC_SFA05"].ToString();
                        ttb = (TextBox)gvAgcData.Rows[i].FindControl("ttb_" + (d+1).ToString());
                        DataValue = ttb.Text.Trim();
                        sql = string.Format(UpdateSqlFormat, EDIT_TABLE_NAME, EDIT_COLUMN_NAME, DataValue.Replace("\t", " "), EDIT_WHERE_SQL);

                        sql = string.Format(sql, ReportDay, AGC_LOT);

                        //防止資料型態錯誤
                        sql = sql.Replace("''", "NULL");

                        sqls.Add(sql);
                        LogMsg("" + sql);
                    }

                    //}
                }

                LogMsg("Report Day:" + ReportDay + "sqls:" + sqls.Count + "");
                commfun = new CommonFunction(query);

                decimal HIST_SID = query.GetDBSid();
                decimal DATA_LINK_SID = HIST_SID;
                bool bResult = false;
                query.CloseDBConnection();
                using (TransactionScope ts = new TransactionScope())
                {
                    try
                    {
                        using (query = new DBQuery())
                        {
                            #region 

                            int r = 0;
                            for (int i = 0; i < sqls.Count; i++)
                            {
                                r += query.doExecute(sqls[i]);
                            }
                            if (r < sqls.Count)
                            {
                                throw new Exception("Report Day:" + ReportDay + ", Update Fail!");
                            }
                            #endregion
                            LogMsg("Report Day:" + ReportDay + ",r" + r);
                        }
                         ts.Complete();
                        LogMsg("Report Day:" + ReportDay + ",Save Success");
                    }
                    catch (Exception eee)
                    {
                        throw eee;
                    }
                }
                //btnOK.Enabled = false;
                ShowMessage(lblMessage, "資料" + ReportDay + "儲存成功");
                LogMsg("btnOK Click End");

                //Refresh Data
                try
                {
                    QueryData();
                }
                catch (Exception ex)
                {
                    ShowErrorMessage(lblMessage, ex.Message);
                }

            }
            catch (Exception ex)
            {
                ShowErrorMessage(lblMessage, ex.Message);
            }
        }

        protected void btnClear_Click(object sender, EventArgs e)
        {
            try
            {
                initData();
            }
            catch (Exception ex)
            {
                ShowErrorMessageNotAlert(lblMessage, ex.Message);
            }
        }

        protected void btn_copy_Click(object sender, EventArgs e)
        {
            for (int i = 0; i < gvAgcData.Rows.Count; i++)
            {
                for (int j = 0; j < gvAgcData.Rows[0].Cells.Count; j++)
                {
                    TextBox txtbox = (TextBox)gvAgcData.Rows[i].Cells[j].FindControl("ttb_" + (j + 1).ToString());
                    if (txtbox != null)
                    {
                        txtbox.Text = txtbox.ToolTip;
                    }

                }
            }
        }
    }
}