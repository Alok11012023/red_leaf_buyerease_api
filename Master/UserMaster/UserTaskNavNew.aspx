<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserTaskNavNew" CodeFile="UserTaskNavNew.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
   
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
 		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="smUserTaskNav" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="4">&nbsp;Task To Do (Advance) </td>
					<td noWrap align="right">
					    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" />&nbsp;
					</td>
				</tr>
                <tr height="22">
                    <td nowrap width='1%' class='questext2'>&nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					    <%
					        sValue = "jsOpenReport(" & Chr(34) & "TaskToDoAdv" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
                    </td>								
					<td nowrap align="center" valign='middle' colspan='2' class='questext2'> 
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
                                " onclick='javascript:OpenFormParamEx(" & Chr(34) & "UserTaskNew.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&Mode=" & intMode & "&pRowID=" & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ");' " & _
                                " class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")
                        End If
                     %>
					</td>
				</tr>
				<tr><td nowrap class="BorderLeftRight" colspan="5" align="left" valign='top'></td></tr>
                <tr>
                    <td colspan="5">
                <%
                    Dim i, intStartRow, intIncr, intEnable, intDisable As Integer
                    Dim strAnchorString As String
                
                    If Not IsNothing(dtUsers) Then
                        Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                        Response.Write("<tr>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>&nbsp;Sr.No.&nbsp;</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Task</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Description</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Customer</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Department</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Start<br/>Date</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Start Time</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Target<br/>Date</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Target Time</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Completed<br/>Date</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Completion Time</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>User</td>")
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
                            strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "UserTaskNew.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&Mode=" & intMode & "&pRowID=" & dtUsers.Rows(i).Item("pRowID") & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ");"
                            Response.Write("<tr>")

                            '--- Sr.No -----------------------------------------
                            Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("&nbsp;" & i+1 & "&nbsp;")
                            Response.Write("</td>")

                            '--- Task ------------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtUsers.Rows(i).Item("TaskTitle")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            '--- Task Descr ------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Replace(Replace(Trim(dtUsers.Rows(i).Item("TaskDescr")), Chr(10), ""), Chr(13), "<br />") & "</a>")
                            Response.Write("&nbsp;</td>")
                            
                            '--- Customer --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Replace(Replace(Trim(dtUsers.Rows(i).Item("Customer")), Chr(10), ""), Chr(13), "<br />") & "</a>")
                            Response.Write("&nbsp;</td>")
                            
                            '--- Department ------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Replace(Replace(Trim(dtUsers.Rows(i).Item("Department")), Chr(10), ""), Chr(13), "<br />") & "</a>")
                            Response.Write("&nbsp;</td>")

                            '--- Task Date---------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtUsers.Rows(i).Item("StartDt")) & "</a>")
                            Response.Write("&nbsp;</td>")
                            
                            '--- Start Time ------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtUsers.Rows(i).Item("StartTime")) & "</a>")
                            Response.Write("</td>")
                            
                            '--- Target Date -----------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtUsers.Rows(i).Item("DueDate")) & "</a>")
                            Response.Write("</td>")
                            
                            '--- Target Time -------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtUsers.Rows(i).Item("TargetTime")) & "</a>")
                            Response.Write("</td>")
                            
                            '--- Completion Date -----------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" &  CommonFxn.DateCheck.DateToString(dtUsers.Rows(i).Item("CompleteDt")) & "</a>")
                            Response.Write("</td>")
                            
                            '--- Completion Time -------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtUsers.Rows(i).Item("CompletedTime")) & "</a>")
                            Response.Write("</td>")
                            
                            '--- User ------------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" &Trim(dtUsers.Rows(i).Item("UserName")) & "</a>")
                            Response.Write("</td>")

                            '--- Remove Checkbox -------------------------------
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
                            Response.Write("<td colspan='12' nowrap align='left' valign='top' class='questext2'>&nbsp;</td>")
                            Response.Write("<td align='right' valign='top'> ")
                            If blnDelete Then Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction()" & Chr(34) & "; />&nbsp;")
                            Response.Write("</td>")
                            Response.Write("</tr>")
                            Response.Write("</table>")
                        End If
                    End If
                %>
                </td>
            </tr>
        </table>
        <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
        <input type='button' id='btnCustChange' name='btnCustChange' value='' style='width: 0px;height: 0px; visibility:hidden' />
        <input type='button' id='btnDepChange' name='btnDepChange' value='' style='width: 0px;height: 0px; visibility:hidden' />
        <%
            Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
            Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
        %>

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
