<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="AGCDataModify.aspx.cs" Inherits="KemitekWebSolution.ZZ_AGC.AGCDataModify" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
    <title></title>
    <link id="themelink" rel="stylesheet" type="text/css" href="../Themes/default/easyui.css" />
    <link rel="stylesheet" type="text/css" href="../Themes/icon.css" />
    <link rel="stylesheet" type="text/css" href="../Style/demo.css" />
    <link rel="stylesheet" type="text/css" href="../Style/weyu_webform.css" />
    <script type="text/javascript" src="../Scripts/jquery.min.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.form.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.easyui.min_1.4.2.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.parser.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.cookie.js"></script>
    <script type="text/javascript" src="../Scripts/dic.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.tr.min.js"></script>
    <script type="text/javascript" src="../Scripts/easyui-lang.js"></script>
    <script type="text/javascript" src="../Scripts/highcharts.js"></script>
    <script type="text/javascript" src="../Scripts/modules/exporting.js"></script>
    <script type="text/javascript" src="../Scripts/highcharts-more.js"></script>
    <script type="text/javascript" src="../Scripts/easyui-lang-zh_CN.js"></script>
    <script type="text/javascript" src="../Scripts/jquery.dragsort-0.5.1.min.js"></script>
    <script src="../Scripts/WeyuTankPlugin.js"></script>
    <script src="../Scripts/QRLayout.js"></script>
    <script src="../Scripts/GooFunc.js"></script>
    <script src="../Scripts/WeYuLayoutShow.js"></script>
    <script src="../Scripts/WeYuJSComm.js"></script>
    <style>
        calendarClass {
            background: white;
            position: absolute;
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server">
        </asp:ScriptManager>
        <div data-options="region:'center',split:false" style="height: 100%;">
            <div id="PanelTitleLang" class="easyui-panel" title="AGC資料編輯" data-options="fit:true" style="padding: 5px;">
                <table style="width: 100%">
                    <tr>
                        <td><span class="WebFormLabelTitle Lang">Date</span></td>
                        <td>
                            <asp:Label ID="lblReportDay" runat="server" Text=""></asp:Label>
                            <asp:Button ID="Button1" runat="server" OnClick="Button1_Click" Text="選擇" />
                            <asp:Calendar ID="Calendar1" runat="server"
                                CssClass="calendarClass"
                                BackColor="White" BorderColor="#3366CC"
                                BorderWidth="1px" CellPadding="1" DayNameFormat="Shortest"
                                Font-Names="Verdana" Font-Size="8pt" ForeColor="#003399" Height="200px"
                                OnSelectionChanged="Calendar1_SelectionChanged" Visible="False" Width="220px">
                                <DayHeaderStyle BackColor="#99CCCC" ForeColor="#336666" Height="1px" />
                                <NextPrevStyle Font-Size="8pt" ForeColor="#CCCCFF" />
                                <OtherMonthDayStyle ForeColor="#999999" />
                                <SelectedDayStyle BackColor="#009999" Font-Bold="True" ForeColor="#CCFF99" />
                                <SelectorStyle BackColor="#99CCCC" ForeColor="#336666" />
                                <TitleStyle BackColor="#003399" BorderColor="#3366CC" BorderWidth="1px" Font-Bold="True" Font-Size="10pt" ForeColor="#CCCCFF" Height="25px" />
                                <TodayDayStyle BackColor="#99CCCC" ForeColor="White" />
                                <WeekendDayStyle BackColor="#CCCCFF" />
                            </asp:Calendar>
                          
                        </td>
                        <td><span class="WebFormLabelTitle Lang">組別</span></td>
                        <td>
                            <asp:DropDownList ID="ddlAgcGroup" runat="server" Width="100%" Height="30px" class="easyui-combox" AutoPostBack="True" OnSelectedIndexChanged="ddlAgcGroup_SelectedIndexChanged">
<%--                                <asp:ListItem Value="調整組">調整組</asp:ListItem>
                                <asp:ListItem Value="填充組">填充組</asp:ListItem>
                                <asp:ListItem Value="其他">其他</asp:ListItem>--%>
                            </asp:DropDownList>
                        </td>
                        <td>
                            <asp:Button ID="btnQueryWO" runat="server" class="WebFormButton Lang" OnClick="btnQueryWO_Click" Width="200px" Height="30px" Text="Query Data" /></td>
                        <td>&nbsp;</td>
                    </tr>
                    <tr>
                        
                        <td></td>
                        <td></td>
                    </tr>

                </table>
                <fieldset>
                    <legend><span style="font-size: 15px" class="Lang">AGC Data</span></legend>
                    <asp:GridView ID="gvAgcData" runat="server" CssClass="table table-hover table-bordered" AutoGenerateColumns="False" CellPadding="4" ForeColor="#333333" GridLines="None"
                        OnRowCreated="gvAgcData_RowCreated" OnRowDataBound="gvAgcData_RowDataBound">
                        <AlternatingRowStyle BackColor="White" ForeColor="#284775" />
                        <Columns>
                        </Columns>
                        <EditRowStyle BackColor="#999999" />
                        <FooterStyle BackColor="#5D7B9D" Font-Bold="True" ForeColor="White" />
                        <HeaderStyle BackColor="#5D7B9D" Font-Bold="True" ForeColor="White" />
                        <PagerStyle BackColor="#284775" ForeColor="White" HorizontalAlign="Center" />
                        <RowStyle BackColor="#F7F6F3" ForeColor="#333333" />
                        <SelectedRowStyle BackColor="#E2DED6" Font-Bold="True" ForeColor="#333333" />
                        <SortedAscendingCellStyle BackColor="#E9E7E2" />
                        <SortedAscendingHeaderStyle BackColor="#506C8C" />
                        <SortedDescendingCellStyle BackColor="#FFFDF8" />
                        <SortedDescendingHeaderStyle BackColor="#6F8DAE" />
                    </asp:GridView>
                </fieldset>
                <table>

                    <tr>
                        <%--                                <asp:ListItem Value="調整組">調整組</asp:ListItem>
                                <asp:ListItem Value="填充組">填充組</asp:ListItem>
                                <asp:ListItem Value="其他">其他</asp:ListItem>--%>
                        <td>
                            <asp:TextBox runat="server" ID="txtResultComment" name="" class="WebFormInput" Width="800px" TextMode="MultiLine" Height="50px" Visible="False" />
                            <asp:Button ID="btn_copy" runat="server" class="WebFormButton Lang" Width="200px" Height="30px" Text="Copy" OnClick="btn_copy_Click"></asp:Button>
                        </td>
                    </tr>
                </table>
                <table style="width: 100%">
                    <tr>
                        <td style="text-align: center;">
                            <asp:Button ID="btnOK" runat="server" class="WebFormButton Lang" Width="200px" Height="30px" Text="Save" OnClick="btnOK_Click"></asp:Button>
                        </td>
                        <td style="text-align: center;">
                            <asp:Button ID="btnClear" runat="server" class="WebFormButton Lang" Width="200px" Height="30px" Text="Clear Data" OnClick="btnClear_Click"></asp:Button>
                        </td>
                    </tr>
                </table>

                <br />
                <asp:Label ID="lblMessage" runat="server" Width="500px"></asp:Label>
            </div>
        </div>

    </form>
    <script>
        ChangeLang($.cookie("SetupLang"));
    </script>
</body>
</html>
