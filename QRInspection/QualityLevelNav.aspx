<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityLevelNav" CodeFile="QualityLevelNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQualityLevelNav" runat="server">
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
				blnEnableRight  = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "026")
				blnDisableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "027")
			%>
			<table cellspacing="0" cellpadding="2" width="100%" border="0">          
                     <tr class="GroupHead" style="height:22px">
					<td colspan="4" style="height: 22px"  width="90%" >Quality Level</td>                  
					<td nowrap align="right" >&nbsp;
						<%
						    If intOpenMode <> 1 Then
						        Response.Write("<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />")
						    End If
						%>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td width="1%" noWrap align="left" class="questext2">&nbsp;Search&nbsp;</td> 
					<td class="questext2">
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
					    
                    </td>
					<td align="right" width="5%" class="questext2">
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input id='btnAdd' type='button' value='Add' name='btnAdd' style='width: 60px; height: 20px' tabindex='44'  class='InputButtonBorder XXSmall' onclick='jsCallMasterForm(" & Chr(34) & "QLE" & Chr(34) & ", " & Chr(34) & Chr(34) & ", 1, " & Chr(34) & strOptionID & Chr(34) & ")' />")
						    Else : Response.Write("&nbsp;")
						    End If
						%>
					</td>
                    <td align="left" width="5%" class="questext2" >
                    <%
                        Response.Write("<input id='btnList' type='button' value='Listing' name='btnList' style='width: 60px; height: 20px'  tabindex='44' class='InputButtonBorder XXSmall' onclick='jsOpenReport(" & Chr(34) & "109" & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", 1)' />")
			         %>
                    </td>
				</tr>               
			</table>          
			<%
			    Dim intIncr, intEnable, intDisable, intLoop As Integer
			    Dim strAnchorString As String
			    Dim intStartRow As Integer

			    If Not IsNothing(dtQuality) Then
			        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
			            
			        '-- Heading -------------------------------------------------
			        Response.Write("<tr style='height:5px'>")
			        Response.Write("<td width='98%' class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall'>Quality Level</td>")
			        If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            Response.Write("<td width='2%' valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
			            If dtQuality.Rows.Count > 1 Then
			                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
			            End If
			            Response.Write("</td>")
			        End If
			        Response.Write("</tr>")

			        intIncr = 0 : intDisable = 0 : intEnable = 0
			        intStartRow = (intSelectedPage * intPageSize)
			        '----------------------------------------------------------------
			        
			        '-- Details -----------------------------------------------------
			        For intLoop = intStartRow To dtQuality.Rows.Count - 1
			            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			            strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "QLE" & Chr(34) & ", " & Chr(34) & dtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & ", 2, " & Chr(34) & strOptionID & Chr(34) & ")"
			            Response.Write("<tr>")
			            Response.Write("<td class='BorderLeft BorderBottom BorderRight' align='left' valign='top'>")
			            Response.Write("<a class='AncHomePage' " & IIf(dtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " " & _
			                  "href='" & strAnchorString & "'>" & Trim(dtQuality.Rows(intLoop).Item("QualityLevel")) & "</a>")
			            Response.Write("&nbsp;</td>")
			           
			            If blnEnableRight Or blnDisableRight Or blnDelRight Then
			                Response.Write("<td  align='center' valign='top' class='BorderRight BorderBottom'>")
			                Response.Write("<input type='checkbox' id='chkRemAdd_" & intLoop & "' name='chkRemAdd_" & intLoop & "' value='" & dtQuality.Rows(intLoop).Item("pRowID") & "|" & dtQuality.Rows(intLoop).Item("QualityLevel") & "' />")
			                Response.Write("</td>")
			            End If
			            Response.Write("</tr>")
			            intIncr += 1
			            If dtQuality.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
			            If dtQuality.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
			        Next
			        If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            Response.Write("<tr>")
			            Response.Write("<td colspan='2' align='right' class='questext2' valign='top'>")
			            If blnEnableRight And intDisable > 0 Then
			                Response.Write("<input type='button' id='ButtEnable' name='ButtEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(2, " & Chr(34) & "Enable" & Chr(34) & ");' />&nbsp;")
			            End If
			            If blnDisableRight And intEnable > 0 Then
			                Response.Write("<input type='button' id='ButtDisable' name='ButtDisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Disable" & Chr(34) & ");' />&nbsp;")
			            End If
			            If blnDelRight And intIncr > 0 Then
			                Response.Write("<input type='button' id='ButtRemove' name='ButtRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Delete" & Chr(34) & ");' />&nbsp;")
			            End If
			            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtQuality.Rows.Count & "' />")
			            Response.Write("</td>")
			            Response.Write("</tr>")
			        End If
			        Response.Write("</table>")
			    End If
			    '----------------------------------------------------------------
			 	%>
                
                <input type='hidden' name='hdQLRowID' id='hdQLRowID' />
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
