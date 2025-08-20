<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ContactDetail" CodeFile="contactdetail.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <div runat="server">
		<script language="javascript" type="text/javascript">

        function CheckChild(jIdx)
            {
                var i, IsSelected, IsChild, jRoleID='', jDeptID='';
                if(document.Form1.chkAssoRole == null || document.Form1.chkAssoRole.length == null) return;
                
                IsSelected = document.Form1.chkAssoRole[jIdx].checked;
                
                jRoleID = allTrim(document.Form1.hdRoleID[jIdx].value);
                jDeptID = allTrim(document.Form1.hdAssoDeptID[jIdx].value);
                
                if(!IsBlank(jRoleID) && !IsBlank(jDeptID)) return;
                
                for(i=jIdx;i<document.Form1.chkAssoRole.length;i++) {
                        IsChild = (IsBlank(jRoleID) || allTrim(document.Form1.hdRoleID[i].value) == jRoleID) 
                            && (IsBlank(jDeptID) || allTrim(document.Form1.hdAssoDeptID[i].value) == jDeptID);
                        if(IsChild) {
                                document.Form1.chkAssoRole[i].checked = IsSelected;
                            }
                    }
            }
        function CreateLoginID(jCreate)
            {
                if(jCreate && IsBlank(document.Form1.txtNewLoginName.value))
                    document.Form1.txtNewLoginName.value = document.Form1.txtDispName.value;
                SetDisplayStyle(document.all.trCreateID, !jCreate);
                SetDisplayStyle(document.all.trCreateNow, jCreate);
                if(jCreate) document.Form1.txtNewLoginName.focus();
            }

        function CreateLoginIDNow()
            {
                if(IsBlank(document.Form1.txtNewLoginName.value))
				    {
					    alert("Please specify the Login ID.");
					    document.Form1.txtNewLoginName.focus();			
					    return false;
				    }
                if(!submitMe()) return;
                document.Form1.btnUpdate.click();
            }

		function CallForms(jGenID, jRowID, jType, jType2)
	        {
	            switch (jGenID) {
	                case 'SETPWD':                  // Change Password
	                                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SetPassword.aspx?OptionID=301083000&Mode=2&UserID="+jRowID+"&UserType="+jType+"","_blank","toolbars=no, scrollbars, status");
	                                break;
	                case 'SETQUICKLINK':            // Change Shortcut Menu
	                                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/ShortcutMenu.aspx?OptionID=301086000&UserID="+jRowID+"","_blank","toolbars=no, scrollbars, status");
	                                break;
	                case 'USERRIGHT':               // Set Access Rights
	                                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserRight.aspx?OptionID=301083000&UID="+jRowID+"","_blank","toolbars=no, scrollbars, status");
	                                break;
	                case 'USERENTRY':               // User Profile
			                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserEntry.aspx?OptionID=301083000&Mode=2&UserID="+jRowID+"&UserType="+jType+"&ContactID="+jType2+"","_blank","toolbar=no, status=yes, scrollbars");
	                                break;
	                }
	        }
			
		//-----Validations------------------------------------------
	function submitMe()					
		{	
			if(IsBlank(document.Form1.txtName.value) )
				{
					alert("Please specify <%=Replace(strContDescr, "'", "&#39;")%>!"); //'
					document.Form1.txtName.focus();			
					return false;
				}

			if(!SaveAssoRoles()) return;

			return true;
		}
		function SaveAssoRoles()
		    {
		        var i, str='';
                if(document.Form1.chkAssoRole == null || document.Form1.chkAssoRole.length == null) return true;
                               
                for(i=0;i<document.Form1.chkAssoRole.length;i++) {
                        str += (IsBlank(str) ? '' : '|')
                            + document.Form1.hdRoleID[i].value
                            +'~'+ document.Form1.hdAssoDeptID[i].value
                            +'~'+ (document.Form1.chkAssoRole[i].checked ? 1 : 0);
                    }
		        document.Form1.hdSaveAssoRoles.value = str;
		        return true;
		    }
		//----------------------------------------------------------
		//-------Help form------------------------------------------
		function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}

        function CountryHelp()
			{
				window.open("../../helps/HelpForm.aspx?HelpNo=2&TextAlso=T&FieldIndex=-1","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
				document.Form1.txtCCode.value = ''
			}
			
    	function CCode()				
			{
				var arr;
				arr=document.Form1.hdID.value.split('|');
				
				if(arr.length<2) return;
				document.Form1.txtCCode.value=arr[1];
			}	

        function AddOffice()
			{
				var strOff;
				var arrOff;
				var f=document.Form1 ;
				alert("");
				strOff=document.Form1.hdOID.value;
				arrOff=strOff.split('|');
				if (arrOff.length>0) 	
				{
					
					document.Form1.txtAddress.value =arrOff[2];
					document.Form1.txtCity.value =arrOff[3];
				}
				
			}	    	      
        function Name()
			{
				if(IsBlank(document.Form1.txtDispName.value))
					document.Form1.txtDispName.value=document.Form1.txtName.value;
			}

		function pload()
			{
			    if(<%=intAction%>==30) 
					{
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.btnUpdate !=null)
						        window.opener.document.Form1.HdActive.value =false;
						        window.opener.document.Form1.HdSaveActive.value = (document.Form1.chkContrecEnable.checked ?'<%= strpRowID %>|1' :'<%= strpRowID %>|0');
								window.opener.document.Form1.btnUpdate.click();
						window.close();
					}	
				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(790, 535, true); " & vbNewLine)
                    End If
				%>

                checkEmail(document.Form1.txtMail,1);
                checkWebURL(document.Form1.txtUrl,1);
                checkPhone(document.Form1.txtDirectNo,1);
                checkPhone(document.Form1.txtMobile,1);
                checkPhone(document.Form1.txtPhone1,1);
                checkPhone(document.Form1.txtPhone2,1);
                checkPhone(document.Form1.txtPhone3,1);
                checkPhone(document.Form1.txtFax,1);

				if(document.Form1.txtName != null) document.Form1.txtName.focus();
			}

        </script>
        </div>
		<form id="Form1" method="post" runat="server" onsubmit="return submitMe()">
			    <%
				    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
				    Response.Write("<tr class='GroupHead' height='22'>")
				    Response.Write("<td noWrap align='left' colspan='5'>")
				    Response.Write("<a name='Top'>" & Replace(strProfile, "'", "&#39;") & " - " & Replace(strContDescr, "'", "&#39;") & " Details</a>")
				    Response.Write("</td>")
				    Response.Write("<td noWrap align='right'>")
			        Response.Write("<input id='btnBack' class='InputTopButton' style='WIDTH: 46px; HEIGHT: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnBack' TabIndex='26' />")
				    Response.Write("&nbsp;</td>")
				    Response.Write("</tr>")
				    Response.Write("</table>")
                    DisplayContactDetails()
			    %>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr>
					<td align='left' colspan='5' valign='top' class='BorderTopSilver'>&nbsp;
						<asp:label id="lblErrorMsg" runat="server" CssClass="questext2 Bold" ForeColor="Red"></asp:label>
					</td>
					<td noWrap align='right' valign='top' class='BorderTopSilver'>&nbsp;
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; margin-bottom: 6px; margin-top: 2px" type="submit" value="Update" name="btnUpdate" runat="server" TabIndex='25' />
                        <%  If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "ASSOCONTACT" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                            Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")%>
					&nbsp;</td>
				</tr>
            </table>
            
            <!--===== TabList Div =====================================================================================-->
            <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                    <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                        <ul id="tabUL1">  
                            <li><a id = "exHdrLoginDetails_a" onclick="MakeMeSelected(this.id,'exHdrLoginDetails')"; ><strong><%Response.Write(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.ProjectName) & " Login Details") %></strong></a></li>
                            <li><a id = "exHdrRolesNResponsibilities_a" onclick="MakeMeSelected(this.id,'exHdrRolesNResponsibilities')"; ><strong>Roles & Responsibilities</strong></a></li>
                            <li><a id = "exHdrPersonalDetails_a" onclick="MakeMeSelected(this.id,'exHdrPersonalDetails')"; ><strong>Personal Details</strong></a></li>
                            <li><a id = "exHdrImportantDates_a" onclick="MakeMeSelected(this.id,'exHdrImportantDates')"; ><strong>Important Dates</strong></a></li>
                            <li><a id = "exHdrRemarks_a" onclick="MakeMeSelected(this.id,'exHdrRemarks')"; ><strong>Remarks</strong></a></li>                            
                        </ul>
                    </div>
                </td>
                <td class="scrollBtnContainer" align="left" style="display:none;" valign="bottom"> 
                    <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
                    <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
                </td>                    
                </tr>
            </table>
            </div>
            <!--===== TabList Container Div Start =====================================================================-->
            <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
            <%
                DisplayLoginDetails()
                DisplayRolesNResponsibilities()
                DisplayPersonalDetails()
                DisplayImportantDates()
                DisplayRemarks()
                %>
            </div>
                <%
                ' ====== Audit Log ============================================================================
                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>")
                Response.Write("&nbsp;" & strAuditLog & "&nbsp;</td>")
                Response.Write("<td colspan='1' align='right' class='BorderPageBottom silver XXSmall Italic' height='20'>")
                Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                        & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                        & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                ' ====== End - Audit Log ======================================================================
                Response.Write("<input type='hidden' name='hidsub' id='hidsub' value='" & (strGenTypeID & "," & strAssoID & "," & strAssoType & "," & strAddrType & "," & intMode & "," & strpRowID) & "' />")
                Response.Write("<input type='hidden' name='hdSaveAssoRoles' id='hdSaveAssoRoles' value='' />")
            %>
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
     
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        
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
