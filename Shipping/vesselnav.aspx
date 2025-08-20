<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VesselNav" CodeFile="VesselNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server" >   
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />      
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server" >
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" style="height:22px">
			        <td nowrap align="left" colspan="2">&nbsp;Shipment Consolidation&nbsp;</td>
					<td nowrap align="right" colspan="2">&nbsp;
						<%
						    If intOpenMode <> 1 Then
						        Response.Write("<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />")
						    End If
						 %>
					</td>
				</tr>
				<tr>
					<td valign="middle" nowrap align="left" colspan="2" class="questext2">
						<asp:dropdownlist id="cboEntryMode" runat="server" Height="22" Width="80px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
					    &nbsp;Search&nbsp;
					    <input id="TxtSearch" class="InputText" style="width: 150px; height: 22px" type="text" size="11" name="TxtSearch" runat="server" />
					    <input id="Buttgo" class="InputButtonBorder XXSmall" style="width: 24px; height: 18px" type="submit" value="Go" name="Buttgo" runat="server" />
					    <%
					        sValue = "jsOpenReport(" & Chr(34) & "023" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & Buttgo.ClientID & Chr(34) & ")"
					        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
					</td>
                    <td valign="middle" nowrap align="left" class="questext2">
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
					<td nowrap align="right" valign="middle" height="28" class="questext2">&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        'Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:OpenDetails(" & Chr(34) & Chr(34) & ",1,0)' type='button' value='Add' name='btnAdd' />")
						        Response.Write("<input id='btnAdd'  type='button' value='Add' name='btnAdd' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='javascript:OpenFormParamEx(" & Chr(34) & "VesselEntry.aspx" & Chr(34) & "," & Chr(34) & "&OptionID=" & strOptionID & "&EntryMode=" & 0 & "&pRowID=""," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");' />")
						    End If
						    Dim strReportID, strRepOption as string
						    strReportID = "" : strRepOption = ""
						    If CommonFxn.User.UserPreferences.Item("VesselView") > 0 Then       ' PO / Item View
						        strReportID = "0280" : strRepOption = "401053000"
						    Else                                                                ' Vessel  View
						        strReportID = "023" : strRepOption = "401052000"
						    End If
						    If Trim(strReportID) <> "" And Trim(strRepOption) <> ""  And CommonFxn.GetOption(Mid(strRepOption,1,6)) Then
						        sValue = "jsOpenReport(" & Chr(34) & Trim(strReportID) & Chr(34) & ", " & Chr(34) & Trim(strRepOption) & Chr(34) & ", 0, 0, 0, 0, " _
                                      & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                      & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						        Response.Write("&nbsp;<input id='btnListing' onclick='javascript:" & sValue & "' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Listing' name='btnListing' TabIndex='48' />&nbsp;")
					        End If
						%>
                        <input type='button' id='btnView' name='btnView' value='PO View' class='InputButtonBorder XXSmall' style='width: 80px; height: 20px' runat="server" />
					</td>
				</tr>
            </table>
			
			  <%  FillGrid() 
                  Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                  Response.Write("<tr>")
			      Response.Write("<td  nowrap align='left' class='questext2' >")
                  Response.Write("&nbsp;<img alt='Initial Consolidation' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Initial Consolidation;&nbsp;")
                  Response.Write("&nbsp;<img alt='Final Consolidation' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.LoadedIcon) & "' />&nbsp;Final Consolidation;&nbsp;")
                  Response.Write("&nbsp;<img alt='Sailed-out' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.SailedIcon) & "' />&nbsp;Sailed-out&nbsp;")
                  Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />&nbsp;No Comments&nbsp;")
                  Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />&nbsp;Comments&nbsp;")
                  Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />&nbsp;Comments Unread&nbsp;")
                  Response.Write("</td>")
			      Response.Write("<td  align='right' valign='bottom' height='28' class='questext2'>")
               
                  If blnDelete Then
			          Response.Write("<input id='btnRemove' class='InputButtonBorder XXSmall' name='btnRemove' value='Remove' style='width: 60px; height: 20px' type='button' onclick='javascript:BulkAction();' />")
                  End If
				       
                  Response.Write("</td>")
                  Response.Write("</tr>")
                  Response.Write("</table>")
                  Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                  Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                  %>  
              
            <input type='hidden' name='hdpRowID' id='hdpRowID' />
            <input type='hidden' name='hdBulkActionParameter' id='hdBulkActionParameter' />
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
