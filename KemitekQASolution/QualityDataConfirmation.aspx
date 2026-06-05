<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="QualityDataConfirmation.aspx.cs" Inherits="SPCQualitySystem.QualityDataConfirmation" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <!-- 防止瀏覽器快取 -->
    <meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate" />
    <meta http-equiv="Pragma" content="no-cache" />
    <meta http-equiv="Expires" content="0" />

    <title>[<%: System.Configuration.ConfigurationManager.AppSettings["KemitekHost"] %>]品質數據確認系統</title>
    <!-- jQuery -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/jquery/3.6.4/jquery.min.js"></script>

    <!-- jQuery UI -->
    <link href="https://cdnjs.cloudflare.com/ajax/libs/jqueryui/1.13.2/themes/smoothness/jquery-ui.min.css" rel="stylesheet" />
    <script src="https://cdnjs.cloudflare.com/ajax/libs/jqueryui/1.13.2/jquery-ui.min.js"></script>

    <!-- Bootstrap CSS -->
    <link href="https://cdnjs.cloudflare.com/ajax/libs/bootstrap/5.3.0/css/bootstrap.min.css" rel="stylesheet" />

    <!-- Font Awesome -->
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet" />

    <!-- DataTables -->
    <link href="https://cdn.datatables.net/1.13.6/css/dataTables.bootstrap5.min.css" rel="stylesheet" />
    <script src="https://cdn.datatables.net/1.13.6/js/jquery.dataTables.min.js"></script>
    <script src="https://cdn.datatables.net/1.13.6/js/dataTables.bootstrap5.min.js"></script>

    <!-- Toastr 消息提示框架 -->
    <link href="https://cdnjs.cloudflare.com/ajax/libs/toastr.js/latest/toastr.min.css" rel="stylesheet" />
    <script src="https://cdnjs.cloudflare.com/ajax/libs/toastr.js/latest/toastr.min.js"></script>

    <!-- SheetJS (Excel) -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>

    <!-- Bootstrap JS -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/bootstrap/5.3.0/js/bootstrap.bundle.min.js"></script>

    <!-- 自定義CSS -->
    <link href="Content/QualityData.css" rel="stylesheet" />
</head>
<body>
    <form id="form1" runat="server" autocomplete="off">
        <asp:ScriptManager ID="ScriptManager1" runat="server" AsyncPostBackTimeout="90"></asp:ScriptManager>
        <asp:UpdatePanel ID="UpdatePanelGlobal" runat="server">
            <ContentTemplate>
                <div class="container-fluid main-container mt-4">
                    <div class="card">
                        <div class="card-header main-header d-flex justify-content-between align-items-center">
                            <div>
                                <asp:Label ID="lblKemitekHost" runat="server" Text="Host"></asp:Label> 品質數據確認系統
                                <span class="header-tag">
                                    <asp:Literal ID="litSPCGroup" runat="server" Text="量產品"></asp:Literal>
                                </span>
                            </div>

                            <div class="user-info text-end">
                                <asp:Literal ID="litUserInfo" runat="server" Text=""></asp:Literal>
                            </div>
                        </div>


                        <div class="card-body p-4">
                            <!-- 主表單區域 -->
                            <div class="form-section">
                                <h5 class="section-title">基本資訊</h5>

                                <!-- 機台 + 狀態 + 批號 + 綁定按鈕，整合為同一行 -->
                                <div class="d-flex flex-wrap flex-md-nowrap align-items-end gap-3 mb-4">
                                    <!-- 機台 -->
                                    <div class="d-flex flex-nowrap align-items-center gap-2">
                                        <!-- 機台輸入區 -->
                                        <div class="input-group flex-nowrap">
                                            <span class="input-group-text">機台</span>
                                            <asp:TextBox ID="txtMachine" runat="server" CssClass="form-control" placeholder="請輸入機台代號..." Style="min-width: 100px; max-width: 200px;" AutoPostBack="true" OnTextChanged="txtMachine_TextChanged" />
                                        </div>

                                        <!-- 狀態標籤 -->
                                        <asp:Label ID="lblMachineStatus" runat="server" CssClass="status-badge status-waiting ms-2" Text="未綁定" Style="white-space: nowrap;" />
                                        <div class="input-group">
                                            <span class="input-group-text">類型</span>
                                            <asp:TextBox ID="ttbMachineType" runat="server" CssClass="form-control" ReadOnly="true" />
                                        </div>
                                    </div>

                                    <!-- 批號 -->
                                    <asp:UpdatePanel ID="UpdatePanelBatchSection" runat="server" UpdateMode="Conditional">
                                        <ContentTemplate>
                                            <div class="input-group">
                                                <span class="input-group-text">批號</span>
                                                <asp:TextBox ID="txtBatchNumber" runat="server" CssClass="form-control" placeholder="請輸入批號..." 
                                                    AutoPostBack="true" OnTextChanged="txtBatchNumber_TextChanged" />
                                                <asp:Label ID="lblSampleName" runat="server" CssClass="form-control-plaintext bg-light text-center input-group-text px-2 w-auto flex-shrink-0" Text="" />
                                                <asp:Button ID="btnCheckBatch" runat="server" CssClass="btn btn-outline-secondary"
                                                    OnClick="btnCheckBatch_Click" OnClientClick="return showLoading();" Text="查詢" />
                                                <asp:Button ID="btnReset" runat="server" CssClass="btn btn-secondary btn-sm" OnClick="btnReset_Click" Text="重設" />
                                                       
                                            </div>
                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="txtBatchNumber" EventName="TextChanged" />
                                            <asp:AsyncPostBackTrigger ControlID="txtMachine" EventName="TextChanged" />
                                        </Triggers>
                                    </asp:UpdatePanel>




                                    <!-- 綁定 -->

                                    <asp:UpdatePanel ID="UpdatePanelBindButton" runat="server">
                                        <ContentTemplate>
                                            <asp:Button ID="btnBindBatch" runat="server" CssClass="btn btn-success"
                                                OnClick="btnBindBatch_Click" OnClientClick="return showLoading();"
                                                Text="綁定" Enabled="true" Visible="False" />
                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="txtBatchNumber" EventName="TextChanged" />
                                        </Triggers>
                                    </asp:UpdatePanel>
                                </div>


                                <!-- 產品資訊區域 -->
                                <asp:Panel ID="pnlProductInfoSection" runat="server" CssClass="row g-3 mb-4" Visible="false">
                                    <div class="col-md-4">
                                        <div class="input-group">
                                            <span class="input-group-text">工單</span>
                                            <asp:TextBox ID="txtWorkOrder" runat="server" CssClass="form-control" ReadOnly="true" />
                                        </div>
                                    </div>
                                    <div class="col-md-4">
                                        <div class="input-group">
                                            <span class="input-group-text">料號</span>
                                            <asp:TextBox ID="txtProductCode" runat="server" CssClass="form-control" ReadOnly="true" />
                                        </div>
                                    </div>
                                    <div class="col-md-4">
                                        <div class="input-group">
                                            <span class="input-group-text">品名</span>
                                            <asp:TextBox ID="txtProductName" runat="server" CssClass="form-control" ReadOnly="true" />
                                        </div>
                                    </div>
                                </asp:Panel>
                            </div>
                            <asp:UpdatePanel ID="UpdatePnlSPCSection" runat="server">
                                <ContentTemplate>
                                    <!-- 功能按鈕區 -->
                                    <asp:Panel ID="pnlSPCSection" runat="server" CssClass="d-flex flex-wrap align-items-center gap-2 mb-3" Visible="true">
                                <!-- SPC資訊區域 -->
                                <div class="input-group" style="max-width: 280px;">
                                    <span class="input-group-text">群組</span>
                                    <asp:TextBox ID="txtSPCGroup" runat="server" CssClass="form-control" ReadOnly="true" />
                                </div>
                                <div class="input-group" style="max-width: 280px;">
                                    <span class="input-group-text"><%#  (MetalType ? "Metal " : "")+(HPLCType ? "HPLC " : "")+"檔名"  %></span>
                                    <asp:DropDownList ID="ddlSPCFileName" runat="server" CssClass="form-select" AutoPostBack="true" OnSelectedIndexChanged="ddlSPCFileName_SelectedIndexChanged" Enabled="false" />
                                </div>
                                <div class="input-group" style="max-width: 280px;">
                                    <span class="input-group-text">檢驗項目</span>
                                    <asp:DropDownList ID="ddlInspectionItem" runat="server" CssClass="form-select" AutoPostBack="true" OnSelectedIndexChanged="ddlInspectionItem_SelectedIndexChanged" Enabled="false" />
                                </div>

                                <!-- 按鈕區 -->
                                <div class="d-flex flex-nowrap gap-2 ms-auto">
                                    <asp:Button ID="btnSaveSPC" runat="server" CssClass="btn btn-primary btn-sm" OnClick="btnSaveSPC_Click" OnClientClick="return validateSelection();" Text="儲存 SPC " Enabled="false" />
                                    <asp:Button ID="btnUnbind" runat="server" CssClass="btn btn-danger btn-sm" OnClick="btnUnbind_Click" OnClientClick="return confirm('確定要解除綁定嗎？');" Text="解除綁定" Enabled="false" />
                                </div>
                            </asp:Panel>
                                </ContentTemplate>
                                <Triggers>
                                    <asp:AsyncPostBackTrigger ControlID="ddlInspectionItem" EventName="SelectedIndexChanged" />
                                    <asp:AsyncPostBackTrigger ControlID="btnCheckBatch" EventName="Click" />
                                    <asp:AsyncPostBackTrigger ControlID="txtBatchNumber" EventName="TextChanged" />
                                    <asp:AsyncPostBackTrigger ControlID="txtMachine" EventName="TextChanged" />
                                </Triggers>
                            </asp:UpdatePanel>
                            <!-- 手動輸入區域 -->
                            <asp:Panel ID="pnlManualInput" runat="server" CssClass="manual-input-section mb-3" Visible="false">
                                <div class="card">
                                    <div class="card-header bg-info text-white">
                                        <h6 class="mb-0"><i class="fas fa-keyboard me-2"></i>手動輸入數值</h6>
                                    </div>
                                    <div class="card-body">
                                        <div class="row g-3 align-items-end">
                                            <div class="col-md-3">
                                                <label class="form-label">測量值</label>
                                                <div class="input-group">
                                                    <asp:TextBox ID="txtManualValue" runat="server" CssClass="form-control"
                                                        placeholder="請輸入測量值..." TextMode="Number" step="0.001" />
                                                    <span class="input-group-text">
                                                        <asp:Literal ID="litManualUnit" runat="server" Text="--" />
                                                    </span>
                                                </div>
                                            </div>
                                            <div class="col-md-2">
                                                <label class="form-label">下限</label>
                                                <asp:TextBox ID="txtManualLSL" runat="server" CssClass="form-control" ReadOnly="true" />
                                            </div>
                                            <div class="col-md-2">
                                                <label class="form-label">上限</label>
                                                <asp:TextBox ID="txtManualUSL" runat="server" CssClass="form-control" ReadOnly="true" />
                                            </div>
                                            <div class="col-md-2">
                                                <label class="form-label">備註</label>
                                                <asp:TextBox ID="txtManualRemark" runat="server" CssClass="form-control"
                                                    placeholder="選填..." MaxLength="100" />
                                            </div>
                                            <div class="col-md-1">
                                                <asp:Button ID="btnAddManualData" runat="server" CssClass="btn btn-success w-100"
                                                    OnClick="btnAddManualData_Click" OnClientClick="return validateManualInput();"
                                                    Text="加入" />
                                            </div>
                                            <div class="col-md-1">
                                                <asp:Button ID="btnDeleteManualData" runat="server" CssClass="btn btn-danger w-100"
                                                    OnClick="btnDeleteManualData_Click" OnClientClick="return validateDeleteSelection();"
                                                    Text="刪除" Visible="false" />
                                            </div>
                                        </div>
                                        <div class="row mt-2">
                                            <div class="col-12">
                                                <small class="text-muted">
                                                    <i class="fas fa-info-circle me-1"></i>
                                                    手動輸入的數值將自動檢查是否符合管制標準，超出範圍的數值將標記為 NG。
                        可勾選多筆資料後點擊「刪除」按鈕移除。
                                                </small>
                                            </div>
                                        </div>
                                        <!-- 已加入數據統計區域 -->
                                        <asp:Panel ID="pnlManualStats" runat="server" CssClass="mt-3" Visible="false">
                                            <div class="row">
                                                <div class="col-md-12">
                                                    <div class="alert alert-info mb-0 py-2">
                                                        <div class="row text-center">
                                                            <div class="col-md-3">
                                                                <strong>已加入數據：</strong>
                                                                <span id="manualDataCount" class="badge bg-primary ms-1">0</span> 筆
                                                            </div>
                                                            <div class="col-md-3">
                                                                <strong>已選擇：</strong>
                                                                <span id="selectedManualCount" class="badge bg-success ms-1">0</span> 筆
                                                            </div>
                                                            <div class="col-md-3">
                                                                <strong>OK：</strong>
                                                                <span id="okCount" class="badge bg-success ms-1">0</span> 筆
                                                            </div>
                                                            <div class="col-md-3">
                                                                <strong>NG：</strong>
                                                                <span id="ngCount" class="badge bg-danger ms-1">0</span> 筆
                                                            </div>
                                                        </div>
                                                    </div>
                                                </div>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                </div>
                            </asp:Panel>

                            <!-- 選項卡內容 -->
                            <div id="tabs">
                                <ul>
                                    <li id="liDcData" runat="server"><a href="#tabdcdata">DC 資料選擇</a></li>
                                    <li><a href="#tab-spc-wait-transfer">待發送 SPC 資料</a></li>
                                    <li><a href="#tab-spc-transfer">可轉發 SPC 資料</a></li>
                                    <li><a href="#tab-layer-info">層別資訊</a></li>
                                </ul>

                                <!-- DC 資料選擇選項卡 -->
                                <div id="tabdcdata" runat="server">
                                    <div class="row g-2 align-items-start">
                                        <!-- 左側 50% -->
                                        <div class="col-12 col-md-6 d-flex text-dark">
                                            <i class="fas fa-info-circle me-2 mt-1 text-info"></i>
                                            <div>
                                                請選擇檢驗項目後，系統將顯示符合條件的 DC 資料，請勾選符合要求的資料後點擊「儲存 SPC」。
                                            </div>
                                        </div>

                                        <!-- 右側 50% -->
                                        <div class="col-12 col-md-6 d-flex text-success">
                                            <i class="fas fa-info-circle me-2 mt-1 text-success"></i>
                                            <asp:Label ID="lblParaDescr"
                                                runat="server"
                                                CssClass="d-block"
                                                Visible="false"
                                                Text=""
                                                Style="white-space: normal;" />
                                        </div>
                                    </div>





                                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                                        <ContentTemplate>
                                            <asp:HiddenField ID="hdnRequiredSampleCount" runat="server" Value="0" />
                                            <div class="d-flex justify-content-between mt-3">
                                                <div id="dcDataInfo">
                                                    <span class="text-badge badge-selected">已選擇：<span id="selectedCount">0</span>
                                                    </span>

                                                    <span class="text-badge badge-required">需要選擇：
                                                      <span id="requiredCount">
                                                          <asp:Literal ID="litRequiredCount" runat="server">0</asp:Literal>
                                                      </span>
                                                    </span>

                                                    <span class="text-badge badge-avg">Average：<span id="spanAverage">0</span>
                                                    </span>

                                                    <span class="text-badge badge-range">Range：<span id="spanRange">0</span>
                                                    </span>

                                                    <span class="text-badge badge-rds">RDS：<span id="spanRds">0</span>
                                                    </span>

                                                    <span class="text-badge badge-lcl">LCL：<span id="spanLcl" runat="server">0</span>
                                                    </span>

                                                    <span class="text-badge badge-ucl">UCL：<span id="spanUcl" runat="server">0</span>
                                                    </span>

                                                    <div id="selectionWarning" class="text-badge badge-required" style="display: none;">
                                                        <i class="fas fa-info-circle me-2 mt-1"></i>
                                                        <div>※ 必須選擇「等於」所需的樣本數量，才可儲存 SPC 資料。</div>
                                                    </div>

                                                </div>


                                            </div>
                                            <div id="dcDataTableContainer" class="table-responsive" style="width: 100%;">
                                                <asp:GridView ID="gvDcData" runat="server" CssClass="table table-striped table-bordered w-100" AutoGenerateColumns="False"
                                                    UseAccessibleHeader="true" HeaderStyle-CssClass="thead-light"
                                                    ClientIDMode="Static" ShowHeaderWhenEmpty="true" OnRowDataBound="gvDcData_RowDataBound">
                                                    <HeaderStyle CssClass="table-light" />
                                                    <Columns>
                                                        <asp:TemplateField HeaderText="" ItemStyle-Width="5%">
                                                            <HeaderTemplate>
                                                                <asp:CheckBox ID="chkSelectAll" runat="server" CssClass="select-all-checkbox" onclick="toggleAllCheckboxes(this)" Visible="false" />
                                                            </HeaderTemplate>
                                                            <ItemTemplate>
                                                                <asp:CheckBox ID="chkSelect" runat="server" CssClass="dc-checkbox" onclick="handleCheckboxClick(this);" data-result='<%# Eval("Result") %>' ClientIDMode="Static" />
                                                                <asp:HiddenField ID="hdnDcId" runat="server" Value='<%# Eval("Seq") %>' />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="Machine" HeaderText="機台" ItemStyle-Width="5%" />
                                                        <asp:TemplateField HeaderText="量測時間" ItemStyle-Width="15%">
                                                            <ItemTemplate>
                                                                <%# Convert.ToDateTime(Eval("DcTime")).ToString("yyyy/M/d H:mm:ss") %>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="Batch" HeaderText="取樣順序" ItemStyle-Width="5%" />
                                                        <asp:BoundField DataField="LowerLimit" HeaderText="下限" ItemStyle-Width="5%" Visible="false" />
                                                        <asp:BoundField DataField="UpperLimit" HeaderText="上限" ItemStyle-Width="5%" Visible="false"/>
                                                        <asp:BoundField DataField="MeasuredValue" HeaderText="量測值" ItemStyle-Width="10%" />
                                                        <asp:BoundField DataField="Unit" HeaderText="單位" ItemStyle-Width="5%" />
                                                        <asp:BoundField DataField="SpcValue" HeaderText="SPC 轉換" ItemStyle-Width="5%" />
                                                        <asp:TemplateField HeaderText="結果" ItemStyle-Width="5%">
                                                            <ItemTemplate>
                                                                <span class='<%# Eval("Result").ToString() == "OK" ? "result-ok" : "result-ng" %>'>
                                                                    <%# Eval("Result") %>
                                                                </span>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="ProcessName" HeaderText="轉換程式" ItemStyle-Width="5%" />
                                                        <asp:BoundField DataField="BatchData" HeaderText="批次資料" ItemStyle-Width="5%" />
                                                    </Columns>
                                                    <EmptyDataTemplate>
                                                        <tr>
                                                            <td colspan="10" class="text-center p-3">請選擇檢驗項目以顯示相關數據
                                                            </td>
                                                        </tr>
                                                    </EmptyDataTemplate>
                                                </asp:GridView>
                                            </div>
                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="ddlInspectionItem" EventName="SelectedIndexChanged" />
                                            <asp:AsyncPostBackTrigger ControlID="btnCheckBatch" EventName="Click" />
                                            <asp:AsyncPostBackTrigger ControlID="txtBatchNumber" EventName="TextChanged" />
                                            <asp:AsyncPostBackTrigger ControlID="txtMachine" EventName="TextChanged" />
                                        </Triggers>
                                    </asp:UpdatePanel>
                                </div>


                                <!-- 待發送 SPC 資料選項卡 -->
                                <div id="tab-spc-wait-transfer">
                                    <div class="alert alert-info mb-3" role="alert">
                                        <i class="fas fa-info-circle"></i>顯示本 SPC 檔案批號待匯整與已彙整 SPC 項目資料。
                                    </div>
                                    <asp:UpdatePanel ID="UpdatePanel3" runat="server">
                                        <ContentTemplate>
                                            <asp:GridView ID="gvSpcTransfer" runat="server" CssClass="table table-hover" AutoGenerateColumns="false" OnRowDataBound="gvSpcTransfer_RowDataBound">
                                                <HeaderStyle CssClass="table-light" />
                                                <Columns>
                                                    <asp:BoundField DataField="DcItemName" HeaderText="檢驗項目" ItemStyle-Width="15%" />
                                                    <asp:BoundField DataField="SpcItemValue" HeaderText="SPC報告值" ItemStyle-Width="10%" DataFormatString="{0:F2}" />
                                                    <asp:BoundField DataField="ReportTime" HeaderText="報告時間" ItemStyle-Width="15%" DataFormatString="{0:yyyy-MM-dd HH:mm:ss}" />
                                                    <asp:BoundField DataField="ReportUser" HeaderText="報告人" ItemStyle-Width="5%" />
                                                    <asp:BoundField DataField="EquipName" HeaderText="可用機台" ItemStyle-Width="10%" ItemStyle-CssClass="equipment-column" />
                                                    <asp:BoundField DataField="Notes" HeaderText="驗證註記" ItemStyle-Width="10%" />
                                                    <asp:BoundField DataField="SendSPCTime" HeaderText="SPC發送" ItemStyle-Width="10%" />
                                                    <asp:BoundField DataField="JsrSpcSummaryFlag" HeaderText="SPC結果" ItemStyle-Width="10%" />
                                                    <asp:BoundField DataField="DcItemValue" HeaderText="檢驗值" ItemStyle-Width="10%" DataFormatString="{0:F2}" />

                                                </Columns>
                                                <EmptyDataTemplate>
                                                    <div class="text-center p-3">
                                                        <p>無可顯示的 SPC 資料</p>
                                                    </div>
                                                </EmptyDataTemplate>
                                            </asp:GridView>

                                            <!-- 完成 SPC 按鈕 - 只有在有資料時才顯示 -->
                                            <asp:Panel ID="pnlCompleteSPC" runat="server" CssClass="mt-3 text-center">
                                                <asp:Button ID="btnCompleteSPC" runat="server"
                                                    Text="啟動 SPC 上傳排程。"
                                                    CssClass="btn btn-success"
                                                    OnClick="btnCompleteSPC_Click" />
                                                <asp:CheckBox ID="chkCompleteSpc" runat="server" CssClass="spc-checkbox" Text="關閉本輪 SPC 檔案參數收集" ClientIDMode="Static" Checked="true" />
                                            </asp:Panel>
                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="btnSaveSPC" EventName="Click" />
                                            <asp:AsyncPostBackTrigger ControlID="btnCheckBatch" EventName="Click" />
                                        </Triggers>
                                    </asp:UpdatePanel>
                                </div>
                                <!-- 可轉發 SPC 資料選項卡 -->
                                <div id="tab-spc-transfer">
                                    <div class="alert alert-info mb-3" role="alert">
                                        <i class="fas fa-info-circle"></i>此頁面用於將 SPC 資料轉發至其他系統。
                                    </div>
                                    <div class="row mb-3">
                                        <div class="col-md-6">
                                            <div class="input-group">
                                                <span class="input-group-text">選擇目標SPC檔案</span>
                                                <asp:DropDownList ID="ddlTargetSpcFile" runat="server" CssClass="form-select">
                                                </asp:DropDownList>
                                            </div>
                                        </div>
                                        <div class="col-md-6">
                                            <asp:Button ID="btnTransferSPC" runat="server" CssClass="btn btn-primary" Text="轉發數據" OnClick="btnTransferSPC_Click" OnClientClick="return validateTransfer();" Enabled="false" />
                                        </div>
                                    </div>
                                    <asp:UpdatePanel ID="UpdatePanel4" runat="server">
                                        <ContentTemplate>
                                            <asp:GridView ID="gvSpcUpload" runat="server" CssClass="table table-bordered table-hover" AutoGenerateColumns="false" OnRowDataBound="gvSpcUpload_RowDataBound" OnRowCommand="gvSpcUpload_RowCommand">
                                                <HeaderStyle CssClass="table-light" />
                                                <Columns>
                                                    <asp:TemplateField HeaderText="" ItemStyle-Width="5%">
                                                        <HeaderTemplate>
                                                            <asp:CheckBox ID="chkSelectSpcAll" runat="server" CssClass="select-all-checkbox" onclick="toggleAllSpcCheckboxes(this)" />
                                                        </HeaderTemplate>
                                                        <ItemTemplate>
                                                            <asp:CheckBox ID="chkSelectSpc" runat="server" CssClass="spc-checkbox" data-result='<%# Eval("JsrSpcSummaryFlag") %>' ClientIDMode="Static" />
                                                            <asp:HiddenField ID="hdnSpcId" runat="server" Value='<%# Eval("JsrSpcUploadInfoSid") %>' />
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:BoundField DataField="Lot" HeaderText="批號" ItemStyle-Width="15%" />
                                                    <asp:BoundField DataField="Wo" HeaderText="工單" ItemStyle-Width="15%" />
                                                    <asp:BoundField DataField="ReportTime" HeaderText="報告時間" ItemStyle-Width="20%" DataFormatString="{0:yyyy-MM-dd HH:mm:ss}" />
                                                    <asp:BoundField DataField="ReportUser" HeaderText="報告人" ItemStyle-Width="10%" />
                                                    <asp:BoundField DataField="JsrSpcSummaryFlag" HeaderText="傳送狀態" ItemStyle-Width="10%" />
                                                    <asp:TemplateField HeaderText="匯出" ItemStyle-Width="10%">
                                                        <ItemTemplate>
                                                            <asp:HyperLink ID="hlDownload" runat="server"
                                                                CssClass="btn btn-sm btn-outline-success"
                                                                NavigateUrl='<%# "DownloadExcel.ashx?sid=" + Eval("JsrSpcUploadInfoSid") %>'
                                                                ToolTip="匯出 Excel" Target="_blank">
                                                                <i class="fas fa-file-excel"></i>
                                                            </asp:HyperLink>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                </Columns>
                                                <EmptyDataTemplate>
                                                    <div class="text-center p-3">
                                                        <p>無可顯示的 SPC 資料</p>
                                                    </div>
                                                </EmptyDataTemplate>
                                            </asp:GridView>

                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="btnSaveSPC" EventName="Click" />
                                            <asp:AsyncPostBackTrigger ControlID="btnCheckBatch" EventName="Click" />
                                        </Triggers>
                                    </asp:UpdatePanel>
                                </div>
                                <!-- 層別資訊選項卡 -->
                                <div id="tab-layer-info">
                                    <div class="alert alert-info mb-3" role="alert">
                                        <i class="fas fa-info-circle"></i>此頁面顯示與所選批號相關的層別資訊。
                                    </div>
                                    <asp:UpdatePanel ID="UpdatePanel2" runat="server">
                                        <ContentTemplate>
                                            <asp:GridView ID="gvLayerInfo" runat="server" CssClass="table table-bordered table-hover" AutoGenerateColumns="false">
                                                <HeaderStyle CssClass="table-light" />
                                                <Columns>
                                                    <asp:BoundField DataField="LevelName" HeaderText="名稱" ItemStyle-Width="30%" />
                                                    <asp:BoundField DataField="LevelValue" HeaderText="內容" ItemStyle-Width="70%" />
                                                </Columns>
                                                <EmptyDataTemplate>
                                                    <div class="text-center p-3">
                                                        <p>無層別資訊</p>
                                                    </div>
                                                </EmptyDataTemplate>
                                            </asp:GridView>
                                        </ContentTemplate>
                                        <Triggers>
                                            <asp:AsyncPostBackTrigger ControlID="btnCheckBatch" EventName="Click" />
                                        </Triggers>
                                    </asp:UpdatePanel>
                                </div>

                            </div>
                        </div>
                    </div>
                </div>
                <div id="loadingOverlay" class="overlay" style="display: none;">
                    <div class="loader"></div>
                    <div class="overlay-message">處理中，請稍候...</div>
                </div>
                <!-- 手動輸入區域 -->
            </ContentTemplate>
        </asp:UpdatePanel>
        <!-- 載入中覆蓋層 -->

    </form>

    <!-- 自定義 JavaScript -->
    <script src='<%= ResolveUrl("~/Scripts/QualityData.js") + "?v=" + DateTime.Now.Ticks %>'></script>

</body>
</html>
