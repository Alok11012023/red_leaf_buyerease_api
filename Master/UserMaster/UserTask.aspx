<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserTask" CodeFile="UserTask.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrUserTask" runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />		
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
		<script type="text/javascript" language="javascript">
		
		//-----Validations------------------------------------------
	function submitMe()					
		{	
			if(IsBlank(document.Form1.txtDueDate.value) )
				{
					alert('Due Date Can not be Blank!');
					document.Form1.txtDueDate.focus();			
					return false;
				}
			if(IsBlank(document.Form1.txtTaskTitle.value))
				{
					alert("Please specify the Task Title!"); //'
					document.Form1.txtTaskTitle.focus();			
					return false;
				}
			return true;
		}
        function CheckCompeleteDate()
	    {
	        document.Form1.txtCompleteDate.value = ( (document.Form1.chkComplete.checked) ? GetSystemDateV5(0) : "" );
	        document.Form1.chkComplete.focus();
	    }
		function UserHelp()
			{
				window.open("../../helps/HelpForm.aspx?HelpNo=19&TextAlso=T&FieldIndex=-1","helpUser","toolbars=no, scrollbars, status=no, width=360, height=400");
			}
		function EditGenDef(jGenID)
			{
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}
		function OpenUser(jType)
		    {
		      
		        switch (jType)
		         {
		            case 'US':              // User Master
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserMaster.aspx?OptionID=301083000","_blank","toolbar=no, status=yes, scrollbars");
		                break;
                 }
		    }
	    function pLoad()
		    {
                if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.BtnSearchGo.click();
                if(<%=intCloseMe%>==1)	window.close();
               
               
                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(620, " & Iif(intMode = 2,"screen.availHeight-460","290") & ", true);" & vbNewLine)
	                End If
                %>
			}

		</script>
    </div>
		<form id="Form1" method="post" runat="server" onsubmit="return submitMe()">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="3">&nbsp;Task Details
					</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan='2' valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom" colspan='2'>
						<%if intmode > 0 then%>
							<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Update" name="btnUpdate" runat="server" TabIndex='69' />
							<input id="btnDelete" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Delete" name="btnDelete" runat="server" TabIndex='69' />
							<input id="btnCancel" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Cancel" name="btnCancel" runat="server" TabIndex='69' />
						<%end if%>
						<input id="btnRework" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Rework" name="btnRework" runat="server" TabIndex='69' />
						&nbsp;
					</td>
				</tr>
    			<!-- Category & Due Date------------------------>
				<tr>
					<td width='1%' nowrap class="BorderRight BorderBottom">
						<%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "048" & Chr(34) & ")'>Category</a>"%>
                    </td>
					<td width='49%' nowrap class="BorderBottom">
						<asp:dropdownlist id="cboCategory" runat="server" Width="100px" Font-Size="X-Small" TabIndex="34"></asp:dropdownlist>
					</td>
	                <td width='1%' nowrap class="BorderLeft BorderBottom">&nbsp;Due Date&nbsp;</td>
    					<td width='49%'nowrap class="BorderLeft BorderRight BorderBottom">
						<%
						    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
						    Response.Write("<tr>")
						    Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
						    Response.Write(FrontObject.GetC1DateTextHTML("txtDueDate", "hdDueDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DueDate")), 0, intMode > 0, True))
						    Response.Write("</td>")
						    Response.Write("<td width='99%' class='ErrorMessage'>&nbsp;" & FrontObject.IsHoliday(dtDtl.Rows(0).Item("DueDate")) & "&nbsp;</td>")
						    Response.Write("</tr></table>")
						    Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
						%>
					</td>
				</tr>
				<!-- Task & Description-->
				<tr>
					<td width='1%' nowrap class="BorderRight BorderBottom" valign='top'>&nbsp;Task&nbsp;</td>
					<td width='49%' nowrap class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtTaskTitle' name='txtTaskTitle' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("TaskTitle"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questions Bold' style='width:100%' TabIndex='32' />")%>
					</td>
					<td width='1%' nowrap class="BorderRight BorderBottom">&nbsp;User
						<%'="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:OpenUser(" & Chr(34) & "US" & Chr(34) & ")'>User</a>", "User")%>
					&nbsp;</td>
					<td width='49%' nowrap class="BorderRight BorderBottom">
						<%
						    Response.Write("<input id='hdText' name='hdText' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("UserName"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:120px' TabIndex='81' />")
						    Response.Write("<input type='hidden' value='" & dtDtl.Rows(0).Item("UserID") & "' name='hdID' id='hdID'> ")
						    if intMode>0 And intMode=3 and strOptionID <> "" then
						        Response.Write("<IMG style='CURSOR: pointer' onclick='UserHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='82'/>")
						    End If
						%>
					</td>
				</tr>
				<tr>
					<td width='1%' nowrap class="BorderLeft BorderRight BorderBottom" valign='top'>&nbsp;Description&nbsp;</td>
					<td width='49%' nowrap class="BorderRight BorderBottom" colspan='3'>
						<%Response.Write("<TEXTAREA id='txtTaskDescr' name='txtTaskDescr' rows='3' cols='6'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' TabIndex='33'>" & dtDtl.Rows(0).Item("TaskDescr") & "</TEXTAREA>")%>
					</td>
				</tr>
				<tr>
					<td width='1%' nowrap class="BorderLeft BorderRight BorderBottomSilver" valign='top'>&nbsp;Completed&nbsp;</td>
					<td width='49%' nowrap class="BorderRight BorderBottomSilver" colspan='3'>
                        <%
                            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                            Response.Write("<tr>")
                            Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
                            Response.Write("<input type='checkbox' id='chkComplete' name='chkComplete' " & IIf(intMode > 0, "", " disabled ") & "  tabindex='34' '" & IIf(Not IsDBNull(dtDtl.Rows(0).Item("CompleteDt")), " checked ", "") & " ' onclick='javascript:CheckCompeleteDate()' />")
                            Response.Write("</td>")
                            Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtCompleteDate", "hdCompleteDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("CompleteDt")), 0, intMode > 0 And intMode < 3, False))
                            Response.Write("</td>")
                            Response.Write("<td width='98%' class='ErrorMessage'>&nbsp;</td>")
                            Response.Write("</tr></table>")
                            Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
                        %>
					</td>
				</tr>
				<tr><td class='NinePX' colspan='4'>&nbsp;</td></tr>
				<tr><td colspan="2" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td class="BorderPageBottom silver XXSmall Italic" align='right' colspan="2" >
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td>
			    </tr>
			</table>
			<input type="hidden" name="hidsub" id="hidsub" value="<%=(strpRowID)%>" />
            <asp:ScriptManager ID="ScriptManager1" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
		</form>
	</body>
</html>
