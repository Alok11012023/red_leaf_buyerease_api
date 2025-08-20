<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EDIXTran_Nav" CodeFile="EDIXTran_Nav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<title>EDI Data</title>
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>

	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		
		    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" style="height:24">
				    <td colspan='9' align='left'>&nbsp;<asp:Literal ID="ltlFormCaption" runat="server" />&nbsp;</td>
			    </tr>
			    <tr style="height:24">
                    <td nowrap width='8%' align='left' valign='middle' class='questext2'>
						&nbsp;Search&nbsp;
                        &nbsp;<asp:dropdownlist id="cboColumnDescr" AutoPostBack="False" runat="server" Font-Size="X-Small" Font-Bold="true" Width="140px" Height="22"></asp:dropdownlist>
                        &nbsp;<input id="txtSearch" name="txtSearch" runat="server" type="text" style="width: 140px;height: 20px" class="InputText questext2"  />
                        <input id="hdDateFrom" name="hdDateFrom" runat="server" type="hidden"  />
                        <input id='hdDateTo' name='hdDateTo' runat='server' type='hidden'  />
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; display:none' />
					</td>
                    <td nowrap width='72%' colspan='8' align='left' valign='middle' class='questext2 BorderRight'>
                            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                                <tr>
                                    <%
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>&nbsp;&nbsp;&nbsp;For the Period from &nbsp;</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>")
                                        Response.Write(FrontObject.GetC1DateTextHTML("txtDateFrom", "hdDateFrom2", hdDateFrom.Value))
                                        Response.Write("</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>&nbsp;Till&nbsp;</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>")
                                        Response.Write(FrontObject.GetC1DateTextHTML("txtDateTo", "hdDateTo2", hdDateTo.Value))
                                        Response.Write("</td>")
    
                                        Response.Write("<td nowrap width='96%'  align='right' valign='middle' class='questext2'>&nbsp;&nbsp;")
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
                                        Response.Write("</td>")
						            %>
                                </tr>
                            </table>
                    </td>
			    </tr>
                <tr style="height:24">
				     <td nowrap width='16%' colspan='5' align='left' valign='middle' class='questext2'>
                     &nbsp;Status&nbsp;
                    <%
                        Response.Write("<input type=radio id='rdFilter' name='rdFilter' value='1' " & IIf(intFilter = 1, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdFilter[0], document.Form1.hdShowFilter)' />")
                        Response.Write("&nbsp;<img alt='Pending to Map' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) & "' />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdFilter[0], document.Form1.hdShowFilter)' />Pending to Map</a>")
                        Response.Write("&nbsp;&nbsp;&nbsp;")
                        Response.Write("&nbsp;<input type=radio id='rdFilter' name='rdFilter' value='2' " & IIf(intFilter = 2, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdFilter[1], document.Form1.hdShowFilter)' />")
                        Response.Write("&nbsp;<img alt='Not Processed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdFilter[1], document.Form1.hdShowFilter)' />Mapped, but not Processed</a>")
                        Response.Write("&nbsp;&nbsp;&nbsp;")
                        Response.Write("<input type=radio id='rdFilter' name='rdFilter' value='7' " & IIf(intFilter = 7, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdFilter[2], document.Form1.hdShowFilter)' />")
                        Response.Write("&nbsp;<img alt='Processed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdFilter[2], document.Form1.hdShowFilter)' />Processed</a>")
                        Response.Write("&nbsp;&nbsp;&nbsp;")
                        Response.Write("<input type=radio id='rdFilter' name='rdFilter' value='9' " & IIf(intFilter = 9, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdFilter[3], document.Form1.hdShowFilter)' />")
                        Response.Write("&nbsp;<img alt='Skipped' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) & "' />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdFilter[3], document.Form1.hdShowFilter)' />Skipped</a>")
                        Response.Write("&nbsp;&nbsp;&nbsp;")
                        Response.Write("<input type=radio id='rdFilter' name='rdFilter' value='0' " & IIf(intFilter = 0, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdFilter[4], document.Form1.hdShowFilter)' />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdFilter[4], document.Form1.hdShowFilter)' />ALL</a>")
                               
                        Response.Write("<input type='hidden' id='hdShowFilter' name='hdShowFilter' value='" & intFilter & "' />")
                        Response.Write("&nbsp;&nbsp;")
                     %>
                    </td>                      
                    <td nowrap width='1%' align='left' valign='middle' class='questext2 BorderRight'>
                        <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />                    
                    </td>
                    <td nowrap width='80%' align='left' valign='middle' class='questext2'>&nbsp;</td>
                    <td nowrap width='3%' align='right' valign='middle' class='questext2'  colspan ='2'>&nbsp;
		                <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px" tabindex='3' />&nbsp;
		                <input type="submit" name="btnSkip" id="btnSkip" value="Skip" runat="server" class="InputButtonBorderRed XXSmall" style="WIDTH: 0px; HEIGHT: 0px" tabindex='3' />&nbsp;
		                <input type="submit" name="btnRework" id="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px" tabindex='3' />&nbsp;
                    </td>
			    </tr>
			  </table>
				  
			  <%
			      FillGrid()
			  %>
		    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr style="height:24">
                    <td nowrap width='1%' align='left' valign='middle' class='questext2'>
                        <input type="button" name="btnMapStatus" id="btnMapStatus" value="Map Status" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='2'  />&nbsp;
                        <input type="button" name="btnAutoMap" id="btnAutoMap" value="Auto Map" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='2'  />&nbsp;
		                <input type="button" name="btnAutoProcess" id="btnAutoProcess" value="Auto Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='3' />&nbsp;
		                <input type="button" name="btnAutoSkip" id="btnAutoSkip" value="Auto Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='3' />                   
                    </td>
                    <td nowrap width='1%' align='left' valign='middle' class='questext2'>&nbsp;</td>
                    <td nowrap width='99%' align='left' valign='middle' class='questext2'>
		                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                    </td>
			</tr>
			</table>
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
