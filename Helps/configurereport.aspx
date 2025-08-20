<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ConfigureReport" CodeFile="ConfigureReport.aspx.vb" validateRequest=false %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" style="margin : 0 0 0 0">
		 <form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
				<tr class='GroupHead' style =" height:22">
					<td align="left" colspan="5">Configuration&nbsp;-&nbsp;<%=strRepName%>&nbsp;</td>
					<td align="right" colspan="3">
                        <input class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" name="btnExit" id="btnExit" />
					</td>
				</tr>
				
				<tr>
					<td nowrap align="left" colspan="5" class='BorderLeft' >
						<%
						    Response.Write("&nbsp;<a href='#OnDemand' id='OnDemand1' class='AncHomePage XXSmall'>On-Demand</a>")
						    Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
					        Response.Write("<a href='#OnEmail' id='OnEmail1' class='AncHomePage XXSmall'>On-Email</a>")
					        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
					        Response.Write("<a href='#EmailSchedule' id='EmailSchedule1' class='AncHomePage XXSmall'>Schedule</a>")
					        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
						    If DtColumn.Rows.Count > 0 Then
		                        Response.Write("<a href='#ColumnConfig' id='ColumnConfig1' class='AncHomePage XXSmall'>Columns</a>")
		                        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
						    end if
					        Response.Write("<a href='#ReportFooter' id='ReportFooter1' class='AncHomePage XXSmall'>Report Footer</a>")

                            Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                                & " style='visibility: " & Iif(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length>0, "", "hidden") & "' " _
                                & " class='questext2'>&nbsp;|&nbsp;")
						    Response.Write("<a href='javascript:RestoreFormContent()' class='AncHomePage XXSmall'>Restore Hidden Components</a></span>")
						    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
						    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                        
					    %>
					</td>
					 <td align="right" valign="middle" class="BorderRight" colspan="3">&nbsp;
					    <input type="submit" id="btnUpdate" name="btnUpdate" value="Update" class='InputButtonBorder XXSmall' style="width: 60px; height: 20px" runat="server" />
                        <input id="btnSaveAs" runat="server" name="btnSaveAs" class='InputButtonBorder XXSmall' style="width: 60px; height: 20px" type="submit" value="Save As" />
					    <input id="btnDelete" runat="server" name="btnDelete" class='InputButtonBorder XXSmall' style="width: 60px; height: 20px" type="submit" value="Delete" />
                    </td>
				</tr>
			    <%If lblErrorMsg.Visible Then%>
			        <tr>
					    <td align="left" colspan="8" valign="top" class="BorderLeft BorderRight">&nbsp;
						    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					    </td>
				    </tr>
			    <%End if %>

				<tr>
					<td align="left" nowrap width='2%' class="BorderLeft BorderRight BorderBottom BorderTop questext2">Report Name&nbsp;</td>
					<td align="left" colspan="4" class=" BorderBottom BorderRight BorderTop questext2">
						<input type="text" id ="txtName" name="txtName" class='InputNoBorder questext2 Bold' style=" Width: 100%" value='<%=Replace(dtHdr.rows(0).Item("RepName"), "'", "&#39;")%>' maxlength="100" <%=IIf(intMode > 0, "", " readonly ") %>/>
					</td>
					<td align="left" nowrap width='1%' class="BorderRight BorderBottom BorderTop questext2">Attachment&nbsp;</td>
					<td align="left" width='1%' class="BorderBottom BorderRight BorderTop questext2">
						<asp:dropdownlist id="cboAttachmentType" runat="server" Height="22" Width="60px" CssClass="questext2" TabIndex="8"></asp:dropdownlist>
					</td>
					<td nowrap align="left" width='1%' class="BorderBottom BorderRight BorderTop questext2">
					    <%
					        Response.Write("<input type='checkbox' id='ChkEnable' name='ChkEnable' value='1' " & IIf(DtHdr.Rows(0).Item("recEnable") = 1, " checked ", "") & " " & IIf(intMode = 0, "disabled", "") & ">")
					        If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "ChkEnable" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)'>")
					        Response.Write("Enable</a>&nbsp;")
					    %>
					</td>
				</tr>

				<%
				    Response.Write("<tr>")
				    ' ---- Scale Dates -------------------------------------------------------
				    Dim arrDateCaption() As String
				    arrDateCaption = strDateCaptionText.Split("|")
				    If arrDateCaption.Length < 4 Then ReDim Preserve arrDateCaption(3)
				    If Trim(arrDateCaption(0)) & Trim(arrDateCaption(1)) & Trim(arrDateCaption(2)) & Trim(arrDateCaption(3)) <> "" Then
				        Response.Write("<td align='left' nowrap width='1%' class='BorderLeft BorderBottom BorderRight questext2'>" & _
				             "<a class='questions' href=" & Chr(34) & "javascript:jsCallMasterForm('490', '', '')" & Chr(34) & " >Report Group</a></td>")
				        
				        Response.Write("<td align='left' nowrap class='BorderBottom questext2'>&nbsp;")
				        Response.Write("<input type='text' id='txtReportGroupName' name='txtReportGroupName' value='" & Trim(Replace(dtHdr.Rows(0).Item("ReportGroupName"), "'", "&#39;")) & "' readonly class='InputNoBorder' style='width:100%' />")
				        Response.Write("<input type='hidden' id='hdReportGroupID' name='hdReportGroupID' value='" & Trim(dtHdr.Rows(0).Item("ReportGroupID")) & "' />")
				        Response.Write("</td>")
				        
				        Response.Write("<td align='left' width='1%' nowrap class='BorderBottom BorderRight questext2'>&nbsp;")
				        If intMode > 0 Then Response.Write("<img id='imgReportGroupHelp' name='imgReportGroupHelp' style='CURSOR: pointer' " & _
				            " onclick=" & Chr(34) & "javascript:jsOpenHelp('38','txtReportGroupName','hdReportGroupID','','',-1,0,'');" & Chr(34) & "  " & _
				            " alt='Select Report Group' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
				        Response.Write("&nbsp;</td>")
				        
				        Response.Write("<td align='left' nowrap width='1%' class='BorderBottom BorderRight questext2'>Scale Dates&nbsp;</td>")
				        Response.Write("<td align='left' class='BorderBottom BorderRight questext2'>")
				        If Trim(arrDateCaption(1)) <> "" Then
				            Response.Write("<input type='checkbox' id='chkScaleDt2' name='chkScaleDt2' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("DateCaptionValue"), 2, 1)) > 0, " checked ", "") & " " & IIf(intMode = 0, "disabled", "") & ">")
				            If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkScaleDt2" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)'>")
				            Response.Write("" & arrDateCaption(1) & "</a>&nbsp;")

				            If Trim(arrDateCaption(2)) <> "" Then
				                Response.Write("<input type='checkbox' id='chkScaleDt3' name='chkScaleDt3' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("DateCaptionValue"), 3, 1)) > 0, " checked ", "") & " " & IIf(intMode = 0, "disabled", "") & ">")
				                If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkScaleDt3" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)'>")
				                Response.Write("" & arrDateCaption(2) & "</a>&nbsp;")
				            End If
				        End If

				        If Trim(arrDateCaption(0)) <> "" Then
				            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<input type='checkbox' id='chkScaleDt1' name='chkScaleDt1' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("DateCaptionValue"), 1, 1)) > 0, " checked ", "") & " " & IIf(intMode = 0, "disabled", "") & ">")
				            If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkScaleDt1" & Chr(34) & ")'>")
				            Response.Write("" & arrDateCaption(0) & "</a>&nbsp;")

				            If Trim(arrDateCaption(3)) <> "" Then
				                If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkScaleDt4" & Chr(34) & ")'>")
				                Response.Write("" & arrDateCaption(3) & "</a>&nbsp;")
				            End If
				        End If
				        Response.Write("&nbsp;")
				        Response.Write("</td>")
				    End If
				    ' ------------------------------------------------------------------------
				    
				    ' ---- Scale Dates -------------------------------------------------------
				    Response.Write("<td align='left' colspan='3' class='BorderBottom BorderRight questext2'>")
				    Response.Write("<input type='checkbox' id='ChkSendBlankMail' name='ChkSendBlankMail' value='1' " & IIf(Val(dtHdr.Rows(0).Item("SendBlankMail")) > 0, " checked ", "") & " " & IIf(intMode = 0, "disabled", "") & ">")
				    If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "ChkSendBlankMail" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)'>")
				    Response.Write("Send Blank Mail</a>&nbsp;")
				    Response.Write("&nbsp;")
				    Response.Write("</td>")
				    ' ------------------------------------------------------------------------

				    Response.Write("</tr>")
				    %>
				<tr><td colspan="8" class='FourPX'>&nbsp;</td></tr>
			</table> 

			<%
			    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
			    Response.Write("<tr>")
			    Response.Write("<td nowrap width='50%' align='left' valign='top' class='BorderLeft questext2'>")
			    DisplayOnDemand()
			    Response.Write("</td>")
			    Response.Write("<td  nowrap width='50%' align='left' valign='top' class='BorderLeftSilver BorderRight questext2'>")
			    DisplayOnEmail()
			    DisplayEmailSchedule()
			    Response.Write("</td>")
			    Response.Write("</tr>")
			    Response.Write("<tr>")
			    Response.Write("<td nowrap colspan='2' align='left' valign='top' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")

			    DisplayReportFooter()
			    DisplayColumnConfig()
			    Response.Write("</table>")
			    
			    Response.Write("<input type='hidden' name='hdCRRowID' id='hdCRRowID' value='" & strpRowID & "' />")
				Response.Write("<input type='hidden' name='hdHdr' id='hdHdr' />")
				Response.Write("<input type='hidden' name='hdDye' id='hdDye' />")
				Response.Write("<input type='hidden' name='hdgrid' id='hdgrid' />")

				Response.Write("<input type='hidden' name='hdparam' id='hdparam' />")
				Response.Write("<input type='hidden' name='hdVal' id='hdVal' />")
				Response.Write("<input type='hidden' name='hdData' id='hdData' />")
				Response.Write("<input type='hidden' name='hdcusttbl' id='hdcusttbl' />")
			%>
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
