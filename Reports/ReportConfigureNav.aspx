<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ReportConfigureNav" CodeFile="ReportConfigureNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">

    <head runat="server">
        <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
    </head>
    <body  onload="pload()" style="margin: 0 0 0 0">
 
	<form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>

				<%
				    Dim blnEdit, blnDelete, blnEnable, blnDisable, blnView As Boolean
				    blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051")
				    blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
				    blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
				    blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")
				    blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
			    %>
		    <table cellspacing="0" cellpadding="1" width="100%" border="0">
                <tr class="GroupHead" style="height:22px">
					<td colspan="3" style="height: 22px">Report Configuration</td>
                    <td align="right">
                    <%
                        If intOpenMode <> 1 Then
                            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:CloseME()'/>")
                        End If
                     %>
                    &nbsp;</td>
				</tr>
				<tr style="height:24px">
					<td noWrap align="right" class="questext2">&nbsp;Search</td> 
					<td class="questext2">
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					        <%
					            strValue = "jsOpenReport(" & Chr(34) & "071" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					            Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					                & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
                            %>
					</td>
				    <td noWrap align="left" class="questext2">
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
                    </td>
					<td align="right" class="questext2">&nbsp;
						<%
						    If blnView AndAlso Not TblShortcuts Is Nothing AndAlso TblShortcuts.Rows.Count > 0 Then
						        strValue = "javascript:jsOpenReport(" & Chr(34) & "071" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
						            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						        Response.Write("<input type='button' id='btnListing' name='btnListing'  onclick='" & strValue & "' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' value='Listing' TabIndex='98' />")
						    End If
						    
						    If blnView OrElse blnEdit Then
						        'strValue = "javascript:jsCallMasterForm(" & Chr(34) & "REPCONFIGUSER" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", " _
						        '        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						        '        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						        strValue = "jsOpenReport(" & Chr(34) & "071A" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
						               & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						               & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " _
						               & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")"
						        Response.Write("&nbsp;<input type='button' id='btnReportUserList' name='btnReportUserList' onclick='" & strValue & "' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' value='User List' />")
						    End If
						%>
					</td>
				</tr>
			</table>
			<!------------------------------------------------------------------------------->
				<%
				    Dim intIncr, intEnable, intDisable, intStartRow As Integer
		            Dim strAnchorString As String
		            
				    intloop = 0 : intIncr = 0
				    
				    If Not TblShortcuts Is Nothing Then
				        If TblShortcuts.Rows.Count > 0 Then
				            intStartRow = (intSelectedPage * intPageSize)
				            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
				            '--------------------Put Column Headings--------------------------------------->
				            Response.Write("<tr>")
				            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Report Name</td>")
				            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>On-Demand</td>")
				            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>On-Email</td>")
				            Response.Write("<td align='center' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>" & _
				                 "<a class='questions' href=" & Chr(34) & "javascript:jsCallMasterForm('490', '', '')" & Chr(34) & " >Report Group</a></td>")
				            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Report Footer</td>")
				            If (blnEdit OrElse blnEnable OrElse blnDisable OrElse blnDelete) And TblShortcuts.Rows.Count > 0 Then
				                Response.Write("<td width='1%' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
				                If TblShortcuts.Rows.Count > 1 Then
				                    Response.Write("<br><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
				                End If
				                Response.Write("</td>")
				            End If
				            Response.Write("</tr>")
				         
				            For intloop = intStartRow To TblShortcuts.Rows.Count - 1
				                If intloop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
				                strAnchorString = "javascript:OpenConfiguration(" & Chr(34) & Trim(TblShortcuts.Rows(intloop).Item("RepID")) & Chr(34) & "," & Chr(34) & FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("RepName")), False) & Chr(34) & "," & Chr(34) & Trim(TblShortcuts.Rows(intloop).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.FixJSText(Trim(TblShortcuts.Rows(intloop).Item("ReportString"))) & Chr(34) & "," & Chr(34) & FrontObject.FixJSText(FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("ReportText")))) & Chr(34) & "," & Chr(34) & FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("MoreCriteria")), False) & Chr(34) & ")"
				                'strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "REPCONFIG" & Chr(34) & "," & Chr(34) & Trim(TblShortcuts.Rows(intloop).Item("RepID")) & "|" & FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("RepName")), False) & "|" & Trim(TblShortcuts.Rows(intloop).Item("pRowID")) & "|" & FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("ReportString")), False) & "|" & Trim(TblShortcuts.Rows(intloop).Item("ReportText")) & "|" & FrontObject.FixURL(Trim(TblShortcuts.Rows(intloop).Item("MoreCriteria")), False) & Chr(34) & ")"
				                
				                '------------------Report Name------------------------------
				                Response.Write("<tr>")
				                Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottomSilver'>")
				                Response.Write("<input type='hidden' id='hdReportID_" & intloop & "' name='hdReportID_" & intloop & "' value='" & Trim(TblShortcuts.Rows(intloop).Item("pRowID")) & "' />")
				                Response.Write("<a class='questions' " & IIf(TblShortcuts.Rows(intloop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "' >&nbsp;" & TblShortcuts.Rows(intloop).Item("RepName") & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                '-------------------On Demand-------------------------------
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                Response.Write("<a class='questions' " & IIf(TblShortcuts.Rows(intloop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "' >&nbsp;" & TblShortcuts.Rows(intloop).Item("onDemand") & " </a>")
				                Response.Write("&nbsp;</td>")
				                				  
				                '--------------------OnEmail--------------------------------
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                Response.Write("<a class='questions' " & IIf(TblShortcuts.Rows(intloop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "' >&nbsp;" & TblShortcuts.Rows(intloop).Item("OnEmail") & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                '------------------- Report Group Name ---------------------
				                Response.Write("<td class='BorderBottomSilver'>")
				                Response.Write("<input type='text' id='txtReportGroupName_" & intloop & "' name='txtReportGroupName_" & intloop & "' value='" & Trim(Replace(TblShortcuts.Rows(intloop).Item("ReportGroupName"), "'", "&#39;")) & "' readonly class='InputNoBorder' style='width:100%; " & IIf(TblShortcuts.Rows(intloop).Item("recEnable") = 1, "", "TEXT-DECORATION: line-through;") & "' />")
				                Response.Write("<input type='hidden' id='hdReportGroupID_" & intloop & "' name='hdReportGroupID_" & intloop & "' value='" & Trim(TblShortcuts.Rows(intloop).Item("ReportGroupID")) & "' />")
				                Response.Write("<input type='button' id='btnReportGroupID_" & intloop & "' name='btnReportGroupID_" & intloop & "' value='' style='width:0px;heigth:0px;display:none;' onclick='javascript:jsAddReportGroupToReport_SaveViaAjax("& intloop &");'; />")
				                Response.Write("</td>")
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                If blnEdit Then
				                    Response.Write("<img id='imgReportGroupHelp_" & intloop & "' name='imgReportGroupHelp_" & intloop & "' style='CURSOR: pointer' " & _
				                       " onclick=" & Chr(34) & "javascript:jsOpenHelp('38','txtReportGroupName_" & intloop & "','hdReportGroupID_" & intloop & "','btnReportGroupID_" & intloop & "','',-1,0,'');" & Chr(34) & "  " & _
				                       " alt='Select Report Group' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
				                Else : Response.Write("&nbsp;")
				                End If
				                Response.Write("</td>")
				                
				                '----------------Footer-------------------------------------
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                Response.Write("<a class='questions' " & IIf(TblShortcuts.Rows(intloop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "' >&nbsp;" & TblShortcuts.Rows(intloop).Item("ReportFooter") & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                ' Remove Checkbox
				                If blnEdit OrElse blnEnable OrElse blnDisable OrElse blnDelete Then
				                    Response.Write("<td valign='top' align='center' class='BorderRightSilver BorderBottomSilver'>&nbsp;")
				                    Response.Write("<input type='checkbox' id='chkRemAdd_" & intloop & "'name='chkRemAdd_" & intloop & "'value='" & TblShortcuts.Rows(intloop).Item("pRowID") & "|" & TblShortcuts.Rows(intloop).Item("RepName") & "'/>")
				                    Response.Write("&nbsp;</td>")
				                End If
				                Response.Write("</tr>")
				                
				                If TblShortcuts.Rows(intloop).Item("recEnable") = 1 Then intEnable += 1
				                If TblShortcuts.Rows(intloop).Item("recEnable") <> 1 Then intDisable += 1

				                intIncr += 1
				            Next
				            Response.Write("<tr><td class='FourPX' colspan='5'>&nbsp;</td></tr>")
				            Response.Write("</table>")
				            '---------------------Enable disable and remove button -------------------------				          
				            If blnEdit OrElse blnEnable OrElse blnDisable OrElse blnDelete Then
				                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
				                Response.Write("<tr>")
				                Response.Write("<td align='right' valign='top'>")
				                If blnEdit And intIncr > 0 Then
				                    Response.Write("<input type='button' id='btnAddUser' name='btnAddUser' value='Add User' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(5," & Chr(34) & "Add User" & Chr(34) & ");' />&nbsp;")
				                    Response.Write("<input type='button' id='btnAddRptGroup' name='btnAddRptGroup' value='Change Report Group' class='InputButtonBorder XXSmall' style='width:120px; height:20px' onclick='javascript:BulkAction(6," & Chr(34) & "Change Report Group" & Chr(34) & ");' />&nbsp;")
				                End If
				                If blnEnable And intDisable > 0 Then
				                    Response.Write("<input type='button' id='ButtEnable' name='ButtEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(2," & Chr(34) & "Enable" & Chr(34) & ");' />&nbsp;")
				                End If
				                If blnDisable And intEnable > 0 Then
				                    Response.Write("<input type='button' id='ButtDisable' name='ButtDisable' value='Disable' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Disable" & Chr(34) & ");' />&nbsp;")
				                End If
				                If blnDelete And intIncr > 0 Then
				                    Response.Write("<input type='button' id='ButtRemove' name='ButtRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Delete" & Chr(34) & ");' />&nbsp;")
				                End If
				                Response.Write("&nbsp;<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & TblShortcuts.Rows.Count & "' />")
				                Response.Write("</td>")
				                Response.Write("</tr>")
				                Response.Write("</table>")
				            End If
				        End If
				    End If
				    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
				    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
				    Response.Write("<input type='hidden' name='hdBulkActionType' id='hdBulkActionType' value='' />")
				    Response.Write("<input type='hidden' name='hdBulkActionParameter' id='hdBulkActionParameter' value='' />")
				    Response.Write("<input type='hidden' name='hdBulkUpdateAddParamDs' id='hdBulkUpdateAddParamDs' value='' />")
				    Response.Write("<input type='hidden' name='hdBulkUpdateAddParamID' id='hdBulkUpdateAddParamID' value='' />")
				  
				%>
            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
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
