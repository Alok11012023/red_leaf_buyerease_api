<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.LoginPage" CodeFile="LoginPage.aspx.vb" %>
<asp:Content ID="content" ContentPlaceHolderID="MainContent" runat="server">
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw2" %>
<script>
    function chooseDashboard() {
        jsC1Window_ShowWithOutUrl('<%=C1Window1.ClientID%>', '', 'Choose Dashboard ...', 1, false, true, 950, 420, true);
    }
    function ChangeDashboardView(jDashboardView) {
        if (AjaxObj == null) return;
        var jIsChanged = AjaxObj.ChangeDashboardView(jDashboardView, 1).value;
        window.location = 'MyDashboard.aspx';
    }
</script>
        <meta name="GENERATOR" content="Microsoft Visual Studio .NET 7.1">
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta name="CODE_LANGUAGE" content="Visual Basic .NET 7.1">
        <meta name=vs_defaultClientScript content="JavaScript">
        <meta name=vs_targetSchema content="http://schemas.microsoft.com/intellisense/ie5">
			<table width="100%" border="0" cellpadding="0" cellspacing="0">
				<%
				' ----- Header -------------------------------------------------
				    FrontObject.GetHeaderLayout(3, False, "LoginPage")
				' --------------------------------------------------------------

				' ----- Menu ---------------------------------------------------
                Response.Write("<tr class='silver' style='height:18px'>")
				    FrontObject.GetHeaderNews()
				Response.Write("</tr>")
				' --------------------------------------------------------------

				' ----- Body ---------------------------------------------------
				Response.Write("<tr><td colspan='3'>&nbsp;</td></tr>")
				
				Response.Write("<tr>")
					Response.Write("<td rowspan='3' width='10%' align='left' valign='top'>")
				    FrontObject.GetMiddleSectionLayout("04")
					Response.Write("</td>")
					
					Response.Write("<td width='80%' align='center' valign='top'>")
				    LogMeInLayout()
				    'LogMeInLayoutVender()
				    'LogMeInLayoutCustomer()
					Response.Write("</td>")
					
					Response.Write("<td rowspan='3' width='10%' align='right' valign='top'>")
				    FrontObject.GetMiddleSectionLayout("06")
					Response.Write("</td>")
				Response.Write("</tr>")
                ' --------------------------------------------------------------

				' ----- About Community ----------------------------------------
				Response.Write("<tr><td colspan='3'>&nbsp;</td></tr>")
                Response.Write("<tr>")
					Response.Write("<td align='center' valign='top'>")
						DisplayAboutTheProduct()
					Response.Write("</td>")
				Response.Write("<td>")
                ' --------------------------------------------------------------

				' ----- Footer -------------------------------------------------
				    FrontObject.GetFooterLayout(3)
				' --------------------------------------------------------------
	        %>
			
			</table>
 		<input name="btnLogon" id="btnLogon" runat="server" type="submit" value="" style="width:0px; height:0px" />		
		<input name="btnGetPwd" id="btnGetPwd" runat="server" type="button" value="" style="width:0px; height:0px" />
         <input name="btnLogonVendor" id="btnLogonVendor" runat="server" type="submit" value="" style="width: 0px; height: 0px" />
         <input name="btnGetPwdVendor" id="btnGetPwdVendor" runat="server" type="button" value="" style="width: 0px; height: 0px" />
        <input name="btnLogonCustomer" id="btnLogonCustomer" runat="server" type="submit" value="" style="width: 0px; height: 0px" />
        <input name="btnGetPwdCustomer" id="btnGetPwdCustomer" runat="server" type="button" value="" style="width: 0px; height: 0px" />
          <input type="hidden" name="HdnLogin" id="HdnLogin" value="0" />
           <div style="visibility: hidden">
        </div>
        
        <cw2:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
                <ContentTemplate>
                    <table width="100%" cellpadding="10" cellspacing="15" height="100%" border="0">                                               
                    <tr height='40px'>
                    <td></td>
                    <td style="font-size:18px; color:#666;" colspan='2'>Please choose a Default Dashboard</td>
                    <td></td>
                    </tr>
                        <tr>
                            <td valign="middle" align="center" style="background-color:#fff;" width="3%">                                
                            </td>
                            <td width="47%" align="center" style='background-color:#F2F9FF;-webkit-box-shadow: 0px 3px 3px #B5B5B5;-moz-box-shadow: 0px 3px 3px #B5B5B5;box-shadow: 0px 3px 3px #B5B5B5;' valign="middle" height="100%">
                                <a id='anchDigitals' href='javascript:ChangeDashboardView(1)'>
                                    <img id='imgDigitals1' name='imgDigitals1' height='207px' width='369px' alt='Moduler Dashboard' title='Moduler Dashboard' src="SysImages/ModulerView.jpg" />
                                </a>
                            </td>
                            <td width="47%" align="center" style='background-color:#F2F9FF;-webkit-box-shadow: 0px 3px 3px #B5B5B5;-moz-box-shadow: 0px 3px 3px #B5B5B5;box-shadow: 0px 3px 3px #B5B5B5;' valign="middle" height="100%">
                                <a id='anchDigitals' href='javascript:ChangeDashboardView(0)'>
                                    <img id='imgDigitals2' name='imgDigitals2' alt='Menu based Dashboard' title='Menu based Dashboard' height='207px' width='369px'  src="SysImages/MenuView.jpg" />
                                </a>
                            </td>
                            <td valign="middle" align="center" style="background-color: #fff;" width="3%">                                
                            </td>
                        </tr>
                        <tr height='30px'>
                        <td></td>
                        <td nowrap colspan='2' valign="middle">
                            <%--<span style="display:block;font-size:small; vertical-align:middle;"><input id='chkDoNotShow' type="checkbox" />
                            Do not show this window on next login<span style="font-size:11px;">&nbsp;&nbsp;&nbsp;(Note : You can change Default Dashboard View anytime later)</span></span>--%>
                            <%--Note : You can change Default Dashboard View anytime later--%>
                        </td>
                        <td></td>
                        </tr>
                    </table>
                </ContentTemplate>
            </cw2:C1Window>

</asp:Content>