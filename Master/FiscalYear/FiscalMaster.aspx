<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.FiscalMaster" CodeFile="FiscalMaster.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
    <head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">   
		<form id="Form1" method="post" runat="server" >
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				<tr class="GroupHead" height='24'>
                    <td colspan='4'>&nbsp;Fiscal Year Master&nbsp;</td>
					<td noWrap align="right" colspan='2'>
					    <%If intOpenMode <> 1 Then%>
                            <input class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" name="btnExit" id="btnExit" />
					    <%End If%>
					</td>
				</tr>
				<tr style="height:24">
					<td noWrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
						&nbsp;Search:&nbsp;
						<input id="txtSearch" style="width: 120px; height: 16px; margin: 2 2 2 2" type="text" size="11" class='questext2' name="txtSearch" runat="server" />
						<input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" runat="server" />
                        <input id="btnRefresh" name="blnRefresh" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="button" value="" runat="server"  />
                        &nbsp; 
					</td>
					<td noWrap colspan='2' width='66%' align='left'>
					    <%
					        Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
					        Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
					        If intTotalPages > 1 And intSelectedPage > 0 Then
					            Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					        End If
					        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
					            Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					        End If
					        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
			                Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
				        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
					    <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
				        &nbsp; 
					</td>
					<td noWrap width='12%' align='right'>
					    <%
					        If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
					            Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='OpenFiscalYearEntry(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd'>&nbsp;")
					        End If
                        %>
                       &nbsp;
					</td>
				</tr>
			</table>
            <%
                FillGrid()
		    %>
			<input type="hidden" name="hdpRowID" id="hdpRowID" />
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
