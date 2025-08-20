<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TeamNav" CodeFile="TeamNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrTestReportList" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server" >
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
            <%
                Dim blnDelete, blnEnable, blnDisable As Boolean
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
                blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")
			%>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
			        <td nowrap align='left' colspan='5'>&nbsp;<%=cboTeamType.SelectedItem%>&nbsp;</td>
					<td nowrap align="right">&nbsp;
                       <% 
                           If intOpenMode <> 1 Then Response.Write("<input type='button' value='Exit' name='btnbck' id='btnbck' class='InputTopButton' style='width: 46px; HEIGHT: 22px' onclick='javascript:CloseME()'  />")
                        %>          
						&nbsp;
					</td>
				</tr>

				<tr>
				    <%If cboTeamType.Visible Then%>
				    <td valign="middle" nowrap align="left">&nbsp;Type&nbsp;
				    	<asp:dropdownlist id="cboTeamType" runat="server" AutoPostBack="true" Height="22" Width="165px"></asp:dropdownlist>&nbsp;
					</td>
					<%End If %>
					<td valign="middle" nowrap align="left" colspan="<%=Iif(cboTeamType.visible,"2","3")%>">
					    &nbsp;Search&nbsp;<input id="TxtSearch" class="InputText" style="WIDTH: 150px; HEIGHT: 22px" type="text" size="11" name="TxtSearch" runat="server" />
					    <input id="Buttgo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" name="Buttgo" runat="server" />
					</td>
					
					<td valign="middle" nowrap align="left" colspan="2">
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
					<td nowrap align="right" valign="bottom" height="28">
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input  type='button' value='Add' name='btnAdd'  id='btnAdd' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='javascript:jsShowDetail(" & Chr(34) & Trim(cboTeamType.SelectedValue) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "1" & Chr(34) & ")' />")
						    End If
						    Response.Write("<input id='btnListing' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Listing' name='btnListing' tabIndex='98' onclick='javascript:jsOpenReport(" & Chr(34) & "TEAM" & cboTeamType.SelectedValue & Chr(34) &"," & Chr(34) & strOptionID & Chr(34) & ",1,0,0,0," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ",0,0,0)'  />")
                       %>                       
					
						
					</td>
				</tr>
			</table>			
			<%
			    If Not IsNothing(dtHdr) Then
			        Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
				
			        '' ======== Put Column Header ================================================
				    Response.Write("<tr>")
			        Response.Write("<td class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall' align='center' valign='middle'>Team</td>")
				    if cboTeamType.SelectedItem.Value = "99" then
			            Response.Write("<td class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall' align='center' valign='middle'>Coodinator</td>")
			            Response.Write("<td colspan='3' class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall' align='center' valign='middle'>" & GetTeamName("01") & "</td>")
				    Else 
			            Response.Write("<td colspan='5' class='silver BorderRightWhite BorderTopSilver questext2 Bold XXSmall' align='center' valign='middle'>Staff</td>")
				    End If 

				    '  Remove
				    If (blnDelete Or blnEnable Or blnDisable) Then
				    
				        Response.Write("<td class='silver BorderRightSilver BorderTopSilver Bold XXSmall' align='center' valign='middle'>&nbsp;Select&nbsp;")
				        If dtHdr.Rows.Count > 1 Then
				            Response.Write("<br />&nbsp;<input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkname','chk',this.checked,'hdCheckBoxCount',true)>&nbsp;")
				        End If
				        Response.Write("</td>")
				    End If
				    Response.Write("</tr>")
			        '' ===========================================================================
			        
				    '' ======== Put Details ======================================================
				    Dim i, intStartRow, intLoop, intIncr, intEnable, intDisable As Integer
				
				    intStartRow = (intSelectedPage * intPageSize)
				    For i = intStartRow To dtHdr.Rows.Count - 1
				        If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
				        
			            Response.Write("<tr>")
				        ' Team Description
				        Response.Write("<td nowrap align=left valign=top class='BorderLeft BorderRight BorderBottom'>&nbsp;")
			            Response.Write("<a class='AncHomePage' " & IIf(dtHdr.Rows(i).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='javascript:jsShowDetail(" & Chr(34) & Trim(cboTeamType.SelectedValue) & Chr(34) & "," & Chr(34) & dtHdr.Rows(i).Item("pRowID") & Chr(34) & ",2)'>" & dtHdr.Rows(i).Item("TeamName") & "</a>&nbsp;</td>")

				        If cboTeamType.SelectedItem.Value = "99" Then
    							
				            ' Co-ordinator
				            Response.Write("<td nowrap align=left valign=top class='BorderRight BorderBottom'>&nbsp;")
			                Response.Write("<a class='AncHomePage' href='javascript:jsShowDetail(" & Chr(34) & Trim(cboTeamType.SelectedValue) & Chr(34) & "," & Chr(34) & dtHdr.Rows(i).Item("pRowID") & Chr(34) & ",2)'>" & dtHdr.Rows(i).Item("CoUserName") & "</a>&nbsp;</td>")
				            For intLoop = 0 To 0
				                Response.Write("<td colspan='3' align=left valign=top class='BorderRight BorderBottom'>")
				                Response.Write("" & dtHdr.Rows(i).Item("TeamList" & Format(intLoop + 1, "00")) & "&nbsp;</td>")
				            Next
				        Else
				            ' User List
				            Response.Write("<td colspan='5' align=left valign=top class='BorderRight BorderBottom'>")
				            Response.Write("" & dtHdr.Rows(i).Item("TeamList") & "&nbsp;</td>")
				        End If
				        
				        ' Remove Checkbox
				        If blnDelete Or blnEnable Or blnDisable Then
				            Response.Write("<td align=center class='BorderRight BorderBottom'>")
				            Response.Write("<input type='checkbox' id='chkname_" & i & "' name='chkname_" & i & "' value='" & dtHdr.Rows(i).Item("pRowID") & "|" & Replace(dtHdr.Rows(i).Item("TeamName"), "'", "&#39;") & "'>")
				            Response.Write("</td>")
				        End If
				        Response.Write("</tr>")
				        intIncr += 1
				        If dtHdr.Rows(i).Item("recEnable") = 1 Then intEnable += 1
				        If dtHdr.Rows(i).Item("recEnable") <> 1 Then intDisable += 1
				    Next
				  
				        If intIncr > 0 Then
				            Response.Write("<tr>")
				            Response.Write("<td colspan='7' align='right' valign='bottom' height='28'>")
				            If blnEnable And intDisable > 0 Then
				                Response.Write("<input type='button' id='btnEnable' name='btnEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable')" & Chr(34) & "; />&nbsp;")
				            End If
				            If blnDisable And intEnable > 0 Then
				                Response.Write("<input type='button' id='btnDisable' name='btnDisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable')" & Chr(34) & "; />&nbsp;")
				            End If
				            If blnDelete Then
				                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;")
				            End If
				            Response.Write("</td>")
				            Response.Write("</tr>")
			        End If
			        Response.Write("</table>")
			        Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtHdr.Rows.Count & "' />")
				End If
				%>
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
