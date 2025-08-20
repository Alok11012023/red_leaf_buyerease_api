<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionLevelNav" CodeFile="InspectionLevelNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrInspectionLevelNav" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
	<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

<body onload="pload()" style ="margin : 0 0 0 0">
    <form id="Form1" method="post" runat="server">
           <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<%
	  			Dim blnDelRight, blnEnableRight, blnDisableRight as Boolean
				blnDelRight	 = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
			    blnEnableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
				blnDisableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "027")
			%>
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
                <tr class="GroupHead" style="height:22px">
					<td colspan="3" width="90%" class="questext2">Inspection Level</td>
					<td nowrap colspan="2" width="10%" align="right" class="questext2">&nbsp;
						<%
						    If intOpenMode <> 1 Then
						        Response.Write("<input id='btnbck' type='button' value='Exit' name='btnbck'  class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' />")
						    End If
						%>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td noWrap align="left" width="1%" class="questext2">&nbsp;Search&nbsp;</td> 
					<td nowrap class="questext2">
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					</td>
                    <td noWrap align="left" class="questext2">&nbsp;
                     <%
                             Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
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
					<td align="right" width="5%" class="questext2">
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' onclick='jsCallMasterForm(" & Chr(34) & "ILE" & Chr(34) & ", " & Chr(34) & Chr(34) & ", 1, " & Chr(34) & strOptionID & Chr(34) & ")' type='button' value='Add' name='btnAdd' style='width: 60px; height: 20px' tabindex='44' />")
						    Else : Response.Write("&nbsp;")
						    End If
    					%>
					</td>
                    <td align="left" width="5%" class="questext2">
                    <%
                        Response.Write("<input id='btnList' class='InputButtonBorder XXSmall' onclick='jsOpenReport(" & Chr(34) & "108" & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", 1)' type='button' value='Listing' name='btnList' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
			        %>
					</td>
				</tr>
			</table>

			<%
			    
			    Dim intIncr, intEnable, intDisable, intLoop As Integer
			    Dim strAnchorString As String
			    Dim intStartRow As Integer
			    If Not IsNothing(DtQuality) Then
			        
			        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
			        
			        '-------------Heading -------------------------------------
			        Response.Write("<tr style='height:5px'>")
			        Response.Write("<td width='88%' class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall'>Inspection Level</td>")
			        Response.Write("<td width='10%' class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall'>Short Name</td>")
			        If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            Response.Write("<td width='2%' valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
			            If DtQuality.Rows.Count > 1 Then
			                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
			            End If
			            Response.Write("</td>")
			        End If
			        Response.Write("</tr>")

			        intIncr = 0 : intDisable = 0 : intEnable = 0
			        intStartRow = (intSelectedPage * intPageSize)
			        '----------------------------------------------------------------
			        
			        '-- Details -----------------------------------------------------         
			        For intLoop = intStartRow To DtQuality.Rows.Count - 1
			            strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "ILE" & Chr(34) & ", " & Chr(34) & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & ", 2, " & Chr(34) & strOptionID & Chr(34) & ")"
			            Response.Write("<tr>")
			            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top'>")
			            Response.Write("<a class='AncHomePage' " & IIf(DtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " " & _
			                  " href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("InspDescr")) & "</a>")
			            Response.Write("&nbsp;</td>")
			            Response.Write("<td class='BorderRight BorderBottom' align='left' valign='top'><a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("InspAbbrv")) & "</a>&nbsp;</td>")
			            If blnEnableRight Or blnDisableRight Or blnDelRight Then
			                Response.Write("<td valign='top' align='center' class='BorderRight BorderBottom'>")
			                Response.Write("<input type='checkbox' id='chkRemAdd_" & intLoop & "' name='chkRemAdd_" & intLoop & "' value='" & DtQuality.Rows(intLoop).Item("pRowID") & "|" & DtQuality.Rows(intLoop).Item("InspDescr") & "' />")
			                Response.Write("</td>")
			            End If
			            Response.Write("</tr>")
			            intIncr += 1
			            If DtQuality.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
			            If DtQuality.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
			            If intIncr = intPageSize Then Exit For
			        Next
			        If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            Response.Write("<tr>")
			            Response.Write("<td colspan='3' align='right' class='questext2' valign='top'>")
			            If blnEnableRight And intDisable > 0 Then
			                Response.Write("<input type='button' id='ButtEnable' name='ButtEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(2," & Chr(34) & "Enable" & Chr(34) & ");' />&nbsp;")
			            End If
			            If blnDisableRight And intEnable > 0 Then
			                Response.Write("<input type='button' id='ButtDisable' name='ButtDisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Disable" & Chr(34) & ");'/>&nbsp;")
			            End If
			            If blnDelRight And intIncr > 0 Then
			                Response.Write("<input type='button' id='ButtRemove' name='ButtRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Delete"");'/>&nbsp;")
			            End If
			            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & DtQuality.Rows.Count & "' />")
			            Response.Write("</td>")
			            Response.Write("</tr>")
			        End If
			        Response.Write("</ table>")
			    End If
			    '---------------------------------------------------------------------------------
               %>
             <input type='hidden' name='hdILRowID' id='hdILRowID' />
             <input type='hidden' name='hdBulkActionType' id='hdBulkActionType' />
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
