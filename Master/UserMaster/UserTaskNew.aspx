<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserTaskNew" CodeFile="UserTaskNew.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrUserTask" runat="server" >
    
  <script src="//code.jquery.com/jquery-1.10.2.js"></script>
  <script src="//code.jquery.com/ui/1.11.4/jquery-ui.js"></script>
  <link rel="stylesheet" href="//code.jquery.com/ui/1.11.4/themes/smoothness/jquery-ui.css">
   <%-- <script src="../../Scripts/jquery-1.10.2.js" type="text/javascript"></script>
        <script src="../../Scripts/jquery-ui.js" type="text/javascript"></script>--%>
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />	        
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()"  style="margin: 0 0 0 0">
    <div runat="server">      
        
        <%--<link href="../../Scripts/jquery-ui.css" rel="stylesheet" type="text/css" />--%>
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
        <asp:ScriptManager ID="ScriptManager1" runat="server"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="3">&nbsp;Task Details
					</td>
					<td colspan="2" nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom" colspan="3">
						<%if intmode > 0 then%>
                       		<input id="btnUpdate" class="InputButtonBorder XXSmall" onclick="return UserTask_Save();" style="width: 60px;height: 22px" type="submit" value="Update" name="btnUpdate" runat="server" TabIndex='69' />
							
						<%end if%>						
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
	                <td width='1%' nowrap class="BorderLeft BorderBottom">&nbsp;&nbsp;</td>
    					<td width='49%'nowrap class="BorderLeft BorderRight BorderBottom">
						<%--<%
						    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
						    Response.Write("<tr>")
						    Response.Write("<td width='1%' nowrap class='BorderLeft BorderBottom'>")
						    'If dtDtl.Rows.Count > 0 Then
						    '    Response.Write(FrontObject.GetC1DateTextHTML("txtDueDate", "hdDueDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DueDate")), 0, intMode > 0, True))
						    'Else
						    '    Response.Write(FrontObject.GetC1DateTextHTML("txtDueDate", "hdDueDate", CommonFxn.DateCheck.DateToString(Now), 0, intMode > 0, True))
						    'End If
						    Response.Write("</td>")
						    Response.Write("</tr></table>")
						%>--%>
					</td>
                    <td width="1%" align="right" class="BorderRight BorderBottom" valign="top"> 
                        
                    </td>
				</tr>
                </table>
				<!-- Task & Description-->
                </br>
                <input type="button" value="Add New Task" class="InputButtonBorder " style="float:right; height:22px; margin-right:20px; margin-bottom:1px;" id="btnAddRate" name="btnAddRate" onclick="UserTask_AddNewRow()">
<%--<%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' ' " & IIf(3 = 2, "readonly", "") & " ' class='InputNoBorder' style='width:100%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
                            %>--%>
                <table cellspacing="0" cellpadding="1" width="100%" border="0" id="TaskList_Table" >
			    </table>
			<input type="hidden" name="hidsub" id="hidsub" value="<%=(strTaskList)%>" />
            <input type="hidden" name="hdUserTask_Save" id="hdUserTask_Save" />
            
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
