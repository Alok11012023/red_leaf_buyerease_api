<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserMaster" CodeFile="UserMaster.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<html>
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />       
	</head>
    <body onload="pload()" style="margin: 0 0 0 0"> 
		<form id="Form1" method="post" runat="server">
           <asp:ScriptManager ID = "smUserMaster" runat="server" EnablePageMethods="true" ></asp:ScriptManager>

			<%
				Dim blnDelete, blnEnable, blnDisable as boolean
				blnDelete = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
				blnEnable = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "026")
				blnDisable = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "027")
			%>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="4">&nbsp;
						<%	
							Dim strTopString as string
							
						    strTopString = "&nbsp;User Profile"
						    strTopString &= "&nbsp;&nbsp;<small>[Total " & IIf(intTotalLicensesUsed > 0, Format(intTotalLicensesUsed, "##,##0"), "ZERO") & " licenses used"
						    If intTotalLicensesBought > 0 Then strTopString &= "&nbsp;of&nbsp;" & Format(intTotalLicensesBought, "##,##0") & " licenses allocated"
						    strTopString &= "]</small>&nbsp;"
						    Response.Write(strTopString)
						%> 
					</td>
					<td noWrap align="right">
						<input type="button" id="btnProcess" name="btnProcess" value="Process" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" runat="server" />&nbsp;
						<%
						    If intOpenMode <> 1 Then
						        Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px' onclick='javascript:CloseME()' />&nbsp;")
						    End If
						  %>
					</td>
				</tr>

				<tr>
                    <td valign='middle' width="2%">
						<asp:dropdownlist id="cboUserType" AutoPostBack="True" runat="server" Font-Size="X-Small" Width="90px" Height="22"></asp:dropdownlist>
                    </td>
                    <td nowrap valign='middle'>&nbsp;Search&nbsp;
						<input id="txtSearch" style="WIDTH: 90px; HEIGHT: 22px" type="text" size="11" name="txtSearch" runat="server" />
						<input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" name="BtnSearchGo" runat="server" />
					</td>
					<td nowrap width="2%" valign='middle' colspan="2">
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
					<td noWrap align="right" valign='middle' colspan="2">&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") And (intTotalLicensesUsed < intTotalLicensesBought Or intTotalLicensesBought = 0) Then
						        Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:OpenFormParamEx(" & Chr(34) & "UserEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&UserType=" & Val(cboUserType.SelectedValue) & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbars=no, scrollbars, status" & Chr(34) & ");'  />&nbsp;")
						    End If
						     Response.Write("<input id='btnListing' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Listing' name='btnListing' tabIndex='98' onclick='javascript:jsOpenReport(" & Chr(34) & "USER" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ",1,0,0,0," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ","& Chr(34) &  Chr(34) & "," & Chr(34) &  Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) &  Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ",0,0,0)'  />")
						%>
					</td>
				</tr>

				<tr>
                <td noWrap class="BorderLeftRight" colspan="5" align="left" valign="top">
					<table cellspacing="0" cellpadding="1" width="100%" border="0">
						<tr>
							<td class="silver BorderRightWhite questext2 Bold XXSmall" align='center' valign='middle'>Login As</td>
							<td class="silver BorderRightWhite questext2 Bold XXSmall" align='center' valign='middle'>User Name</td>
							<%
							    If Val(cboUserType.SelectedValue) > 0 Then
							        Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>" & cboUserType.SelectedItem.Text & " Name</td>")
							    End If
							%>
							<td class="silver BorderRightWhite questext2 Bold XXSmall" align='center' valign='middle'>Address</td>
							<td class="silver BorderRightWhite questext2 Bold XXSmall" align='center' valign='middle'>Email, Phone, &amp; Web</td>
							<td class="silver BorderRightWhite questext2 Bold XXSmall" align='center' valign='middle'>Lease Till  </td>

							<%
								If (blnDelete Or blnEnable Or blnDisable) Then
							        Response.Write("<td class='silver questext2 Bold XXSmall' align='center' valign='middle'>&nbsp;Select&nbsp;")
									If dtUsers.Rows.Count > 1 Then
							            Response.Write("<br />&nbsp;<input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkname','chk',this.checked,'hdUsersCount',true) />&nbsp;")
									End If
							        Response.Write("</td>")
								End If
							%>
                            
						</tr>

						<%
						    Dim i, intStartRow, intIncr, intEnable, intDisable As Integer
							Dim strAnchorString, strValue, strValue2 as String
							
						    intStartRow = (intSelectedPage * intPageSize)
						    For i = intStartRow To dtUsers.Rows.Count - 1
						        If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
						       
						        strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "UserEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&UserID=" & dtUsers.Rows(i).Item("pUserID") & "&UserType=" & dtUsers.Rows(i).Item("ContactType") & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbars=no, scrollbars, status" & Chr(34) & ");"
						        Response.Write("<tr>")

						        '--- Login Name ----------------------------------
						        Response.Write("<td class='BorderLeft BorderRight BorderBottom' align=left valign=top>")
						        Response.Write("<a class='questions' " & IIf(dtUsers.Rows(i).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
						        Response.Write(Trim(CommonFxn.DecrypStr("", dtUsers.Rows(i).Item("LoginName"), 50)))
						        If dtUsers.Rows(i).Item("IsAdmin") = 1 Then Response.Write("&nbsp;<sup class='ErrorMessage'>ADMIN</sup>")
						        Response.Write("</A>&nbsp;</td>")

						        '--- User Name, Designation ----------------------
						        strValue = Trim(dtUsers.Rows(i).Item("UserName")) & _
						         IIf(Trim(dtUsers.Rows(i).Item("Desg")) <> "", "<br><span class='XXSmall'>(" & Trim(dtUsers.Rows(i).Item("Desg")) & ")</span>", "")
						        Response.Write("<td class='BorderRight BorderBottom' align=left valign=top><a class='questions Bold XXSmall' href='" & strAnchorString & "'>" & Trim(strValue) & "</A>&nbsp;</td>")

						        '-- Associate Name ---------------------------------------
						        If Val(cboUserType.SelectedValue) > 0 Then
						            Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
						            Response.Write("<a class='questions Bold XXSmall' href='" & strAnchorString & "'>")
						            Response.Write("" & Trim(dtUsers.Rows(i).Item("ContactName")) & "")
						            If Trim(dtUsers.Rows(i).Item("AssoContactName")) <> "" Then Response.Write("&nbsp;-&nbsp;" & Trim(dtUsers.Rows(i).Item("AssoContactName")) & "")
						            Response.Write("</a>&nbsp;</td>")
						        End If
						        
						        '-- Address Column ---------------------------------------
						        strValue = Trim(Replace(dtUsers.Rows(i).Item("Address"), Chr(13), "<br>"))
						        strValue2 = Trim(dtUsers.Rows(i).Item("City"))
						        strValue2 &= IIf(strValue2 <> "" And Trim(dtUsers.Rows(i).Item("Zip")) <> "", "&nbsp;-&nbsp;", "")
						        strValue2 &= Trim(dtUsers.Rows(i).Item("Zip"))
						        strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						        strValue &= strValue2
						        strValue2 = Trim(dtUsers.Rows(i).Item("State"))
						        strValue2 &= IIf(strValue2 <> "" And Trim(dtUsers.Rows(i).Item("Country")) <> "", ",&nbsp;", "")
						        strValue2 &= Trim(dtUsers.Rows(i).Item("Country"))
						        strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						        strValue &= strValue2
								
						        Response.Write("<td class='BorderRight BorderBottom' align=left valign=top><a class='questions XXSmall' href='" & strAnchorString & "'>" & Trim(strValue) & "</A>&nbsp;</td>")

						        '--- Communication Column -----------------------------
						        ' Email
						        strValue = IIf(Trim(dtUsers.Rows(i).Item("Email")) <> "", "Email:&nbsp;", "") & Trim(dtUsers.Rows(i).Item("Email"))
						        ' Phone
						        strValue2 = Trim(dtUsers.Rows(i).Item("Phoneno1"))
						        strValue2 &= IIf(strValue2 <> "" And Trim(dtUsers.Rows(i).Item("Phoneno2")) <> "", "&nbsp;/&nbsp;", "")
						        strValue2 &= Trim(dtUsers.Rows(i).Item("Phoneno2"))
						        strValue2 &= IIf(strValue2 <> "" And Trim(dtUsers.Rows(i).Item("Phoneno3")) <> "", "&nbsp;/&nbsp;", "")
						        strValue2 &= Trim(dtUsers.Rows(i).Item("Phoneno3"))
								
						        strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						        strValue &= IIf(Trim(strValue2) <> "", "Phone:&nbsp;", "") & strValue2
						        ' Web								
						        strValue2 = Trim(dtUsers.Rows(i).Item("WebUrl"))
						        strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						        strValue &= IIf(Trim(strValue2) <> "", "Web:&nbsp;", "") & strValue2
						        ' Fax								
						        strValue2 = Trim(dtUsers.Rows(i).Item("Fax"))
						        strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						        strValue &= IIf(Trim(strValue2) <> "", "Fax:&nbsp;", "") & strValue2

						        Response.Write("<td class='BorderRight BorderBottom' align=left valign=top><a class='questions XXSmall' href='" & strAnchorString & "'>" & Trim(strValue) & "</A>&nbsp;</td>")

						        '--- Lease Till ------------------------------
						        If IsDBNull(dtUsers.Rows(i).Item("LeaseTill")) Then
						            strValue = "Unlimited"
						        Else
						            strValue = Format(dtUsers.Rows(i).Item("LeaseTill"), "MMM/d/yyyy")
						        End If

						        Response.Write("<td class='BorderRight BorderBottom' align='center' valign=top><a class='questions' href='" & strAnchorString & "'>" & Trim(strValue) & "</A>&nbsp;</td>")

						        '--- Remove Checkbox -----------------------------
						        If blnDelete Or blnEnable Or blnDisable Then
						            Response.Write("<td class='BorderRight BorderBottom' align='center' valign=top>&nbsp;")
						            Response.Write("<input type=checkbox id='chkname_" & i & "' name='chkname_" & i & "' value='" & dtUsers.Rows(i).Item("pUserID") & "|" & dtUsers.Rows(i).Item("UserName") & " (" & Trim(CommonFxn.DecrypStr("", dtUsers.Rows(i).Item("LoginName"), 50)) & ")" & "'>")
						            Response.Write("&nbsp;</td>")
						        End If
						        Response.Write("</tr>")
						        intIncr += 1
						        If dtUsers.Rows(i).Item("recEnable") = 1 Then intEnable += 1
						        If dtUsers.Rows(i).Item("recEnable") <> 1 Then intDisable += 1
						        '' If intincr = intpagesize Then Exit For
						        
						    Next
						%>
					</table>
				</td></tr>
				<tr>
					<td colspan="5" align="right">
						<%
						    If blnEnable And intDisable > 0 Then
						        Response.Write("<input type='button' id='btnEnable' name='btnEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(2," & Chr(34) & "Enable" & Chr(34) & ")'; />&nbsp;")
                            End If
						    If blnDisable and intEnable > 0 Then
						        Response.Write("<input type='button' id='btnDisable' name='btnDisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Disable" & Chr(34) & ")'; />&nbsp;")
                            End If
						    If blnDelete And intIncr > 0 Then
						        Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Delete" & Chr(34) & ")'; />&nbsp;")
                            End If
						    Response.Write("<input type='hidden' id='hdUsersCount' name='hdUsersCount' value='" & dtUsers.Rows.Count & "' />&nbsp;")
						 %> 
					</td>
				</tr>
			</table>
			<input type="hidden" name="hdLoadUserID" id="hdLoadUserID" />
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
