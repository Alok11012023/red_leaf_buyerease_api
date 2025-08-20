<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserTaskNav" CodeFile="UserTaskNav.aspx.vb" %>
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
	<body onload="pload()" style="margin: 0 0 0 0">
 		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="smUserTaskNav" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">&nbsp;Task Details of <%=Trim(strUserName)%></td>
					<td noWrap align="right">
					    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" />&nbsp;
					</td>
				</tr>
                <tr height="22">
                    <td nowrap width='1%' class='questext2'>
						<%
						    Response.Write("&nbsp;<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "048" & Chr(34) & ")'>Category</a>")
						%>
                    </td>
					<td nowrap width='1%' class='questext2'>
					    <asp:dropdownlist id="cboCategory" runat="server" Height="22" Font-Size="X-Small" Width="200px" AutoPostBack="True"></asp:dropdownlist>&nbsp;
                    </td>
                    <td nowrap width='1%' class='questext2'>&nbsp;Status&nbsp;</td>
                    <td nowrap width='1%' class='questext2'>
                        <asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="120px" Font-Size="X-Small" TabIndex="34" AutoPostBack="True"></asp:dropdownlist>
                    </td>
                    <td nowrap width='1%' class='questext2'>&nbsp;<%=IIf(Val(cboStatus.SelectedValue) = 1 Or Val(cboStatus.SelectedValue) = 2,"As On","")%>&nbsp;</td>
                    <td nowrap class='questext2'>
                        <%
                            If Val(cboStatus.SelectedValue) = 1 Or Val(cboStatus.SelectedValue) = 2 Then
                                Response.Write(FrontObject.GetC1DateTextHTML("dt1", "dtVal", Trim(strAsOnDate), 0, True, True))
                            End If
                        %>
                    </td>
				</tr>
				<tr>
					<td valign='middle' class='questext2'>&nbsp;Search&nbsp;</td>
					<td nowrap valign='middle' align='left' class='questext2'>
						<input id="txtSearch" style="WIDTH: 170px; HEIGHT: 18px" type="text" size="11" name="txtSearch" runat="server" />
						<input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" name="BtnSearchGo" runat="server" />
					</td>
					<td nowrap valign='middle' colspan='2' class='questext2'> 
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
					<td noWrap align="right" valign='middle' colspan='2' class='questext2'>&nbsp;
                    <%
                        If intMode > 0 Then
                            Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' " & _
                                " onclick='javascript:OpenFormParamEx(" & Chr(34) & "UserTask.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&CatgID=" & cboCategory.SelectedItem.Value & "&Mode=" & intMode & "&UserID=" & IIf(blnTaskToDo and CommonFxn.User.IsAdmin,strUserID,CommonFxn.User.ID) & "&pRowID=" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "toolbars=no, scrollbars, status" & Chr(34) & ");' " & _
                                " class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")
                        End If
                     %>
					</td>
				</tr>
				<tr><td nowrap class="BorderLeftRight" colspan="6" align="left" valign='top'></td></tr>
                <tr>
                    <td colspan="6">
                <%
                Dim i, intStartRow, intIncr, intEnable, intDisable As Integer
                Dim strStatusIcon, strAnchorString As String
                
                If Not IsNothing(dtUsers) Then
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>&nbsp;</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Task</td>")
                    Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Description</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Due<br />Date</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Completed<br />Date</td>")
                    Response.Write("<td class='silver Bold XXSmall BorderRightWhite' align='center' valign='middle'>&nbsp;Select&nbsp;&nbsp;")
                    If dtUsers.Rows.Count > 1 Then
                        Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true)>")
                    End If
                    Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtUsers.Rows.Count & "' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    intStartRow = (intSelectedPage * intPageSize)
                    For i = intStartRow To dtUsers.Rows.Count - 1
                        If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                        strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "UserTask.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&CatgID=" & cboCategory.SelectedItem.Value & "&Mode=" & intMode & "&UserID=" & CommonFxn.User.ID & "&pRowID=" & dtUsers.Rows(i).Item("pRowID") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "toolbars=no, scrollbars, status" & Chr(34) & ");"
                        Response.Write("<tr>")
                        '--- Status----------------------------------
                        If dtUsers.Rows(i).Item("recEnable") = 0 Then
                            strStatusIcon = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue)
                        ElseIf Not IsDBNull(dtUsers.Rows(i).Item("CompleteDt")) Then
                            strStatusIcon = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                        ElseIf Val(dtUsers.Rows(i).Item("DaysOverdue")) > 0 Then
                            strStatusIcon = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)
                        Else
                            strStatusIcon = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)
                        End If
                        Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("&nbsp;<img src='" & strStatusIcon & "' />")
                        Response.Write("</td>")

                        '--- Task----------------------
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtUsers.Rows(i).Item("TaskTitle")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        '-- Task Descr---------------------------------------
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Replace(Replace(Trim(dtUsers.Rows(i).Item("TaskDescr")), Chr(10), ""), Chr(13), "<br />") & "</a>")
                        Response.Write("&nbsp;</td>")

                        '--- Due Date-----------------------------
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtUsers.Rows(i).Item("DueDate")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        '--- Complete Date------------------------------
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                        Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtUsers.Rows(i).Item("CompleteDt")) & "</a>")
                        Response.Write("</td>")

                        '--- Remove Checkbox -----------------------------
                        'BorderLeft BorderRight BorderTop BorderBottom
                        
                        Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<input type=checkbox id='chkRemove_" & i & "' name='chkRemove_" & i & "' value = '" & dtUsers.Rows(i).Item("pRowID") & "|" & dtUsers.Rows(i).Item("pRowID") & "(" & Replace(dtUsers.Rows(i).Item("TaskTitle"), "'", "&#39;") & ")" & "'>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        intIncr += 1
                        If dtUsers.Rows(i).Item("recEnable") = 1 Then intEnable += 1
                        If dtUsers.Rows(i).Item("recEnable") <> 1 Then intDisable += 1
                    Next
                    If intIncr > 0 Then
                        Response.Write("<tr>")
                        Response.Write("<td colspan='5' nowrap align='left' valign='top' class='questext2'>")
                        Response.Write("&nbsp;<img alt='Pending' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Pending;&nbsp;")
                        Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) & "' />&nbsp;Overdue;&nbsp;")
                        Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
                        Response.Write("&nbsp;<img alt='Cancel' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
                        Response.Write("</td>")
                        Response.Write("<td align='right' valign='top'> ")
                        Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction()" & Chr(34) & "; />&nbsp;")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If
                    Response.Write("</table>")
                End If
                %>
                </td>
            </tr>
        </table>
        <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />

        <!-- ------------- C1 Calender ------------------------------------------------ -->
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        <!-- -------------------------------------------------------------------------- -->

        <!-- ------------- C1 Window--------------------------------------------------- -->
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
