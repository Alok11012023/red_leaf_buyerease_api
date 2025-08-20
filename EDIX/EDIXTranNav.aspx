<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXTranNav.aspx.vb" Inherits="BuyerEaseBH.EDIXTranNav" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="javascript:pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
		<asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		
			<%
			    Dim blnImport, blnProcess, blnMap  As Boolean
			    blnImport = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
			    blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
			    blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

			%>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				  <tr class="GroupHead" style="height:24">
				    <td colspan='4' align='left'>&nbsp;<asp:Literal ID="ltlFormCaption" runat="server" />&nbsp;</td>
			     </tr>
				    <tr>
                        <td nowrap width='8%' align='left' valign='middle' class='questext2'>
                            &nbsp;&nbsp;&nbsp;For the Period from &nbsp;
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtDateFrom", "hdDateFrom2", Request("StartDate"), , , , , True, , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , "90px", "InputText"))
                            %>
                            <input id='hdDateFrom' name='hdDateFrom' runat='server' type='hidden' value='<%= Request("StartDate") %>' />
                            &nbsp;Till&nbsp;
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtDateTo", "hdDateTo2", Request("EndDate"), , , , , True, , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , "90px", "InputText"))
                            %>
                            <input id='hdDateTo' name='hdDateTo' runat='server' type='hidden'  value='<%= Request("EndDate") %>' />
                             &nbsp;&nbsp;
                            <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 40px;height: 20px" type="button" value="  Go  " name="btnSearchGo" runat="server" />&nbsp;&nbsp;&nbsp;                    
                        </td>
                        <td nowrap width='2%' align='left' valign='middle' class='questext2'>&nbsp;</td>	
                        <td nowrap width='80%' align='left' valign='middle' class='questext2'>&nbsp;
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
				            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px' />
                        </td>
                        <td nowrap width='2%' align='right' valign='middle' class='questext2'>&nbsp;
                            <input id='btnProcess' value='Process' name='btnProcess' runat='server' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' />
                            <input id='btnSkip' name='btnSkip' runat='server' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Skip' />
                            <input id='btnMap' name='btnMap' runat='server'  class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Map' />
                        </td>		     
				    </tr>
				  </table>
				  <%FillGrid%>               
			    <!---------------------------------------------------------->
                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
			    <!-- ------------------------------------------------------>
                <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
				        Height="170px" Width="200px" 
				        WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
				        VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
				        UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
				        ClientOnAfterClose="HideC1Calendar">
		        </cal1:C1Calendar>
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
