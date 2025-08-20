<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CompanyHolidays" CodeFile="CompanyHolidays.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="Head1" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				<tr class="<%=IIf(intOpenMode <> 1,"GroupHead" ,"silver Bold") %>" height='24'>
                    <td colspan='4'>&nbsp;List of Holiday(s)&nbsp;</td>
					<td noWrap align="right" colspan='2'>
					    <%If intOpenMode <> 1 Then%>
                            <input class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" name="btnExit" id="btnExit" />
					    <%End If%>
					</td>
				</tr>

				<tr style="height:24">
					<td noWrap width='1%' align='left' valign='middle' class='questext2'>
					    &nbsp;<%=Iif(cboYear.Visible,"Year","")%>&nbsp;</td>
					<td colspan='3' align="left" valign="middle">
					    <asp:dropdownlist id="cboYear" runat="server" Height="22" Font-Size="X-Small" Width="80px" AutoPostBack="True"></asp:dropdownlist>&nbsp;
                    </td> 
					<td noWrap align="right" colspan='2'>&nbsp;
					<%
					    If intMode > 0 Then
					        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' onclick='OpenHolidayEntry(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd' style='WIDTH: 60px; HEIGHT: 20px'  tabindex='44' />")
					    End if 
					%>
					</td>
				</tr>
			</table>
			<%
                FillGrid()
		    %>
          
			<!---------------------------------------------------------->
			<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;height: 0px; visibility: hidden" type="button" value="Go" name="btnSearchGo" runat="server" />
            <input id="btnRemove" name="btnRemove" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="submit" value="" runat="server"  />
			<input type="hidden" name="hdYear" id="hdYear" />
			<input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
			<input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />

            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->

		</form>
	</body>
</html>
