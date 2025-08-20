<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TeamEntry" CodeFile="TeamEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd"><html xmlns="http://www.w3.org/1999/xhtml">
    <head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">
						<a name="Top">Division (Team or Business Unit) Details</a>
					</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='49' /> &nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom ">&nbsp;
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom">&nbsp;
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" type="submit" value="Update" name="btnUpdate" TabIndex='48' runat="server" />
						<%	If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then
						        Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "TEAMENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
						        Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
						    End If
						    If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
						        strValue = "jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ", 0, " & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & Chr(34) & Trim(strpRowID) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "TEAM" & Chr(34) & ")"
						        Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='javascript:" & strValue & "' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>")
						    End If
						    %>
					</td>
				</tr>
				
				<tr>
				    <td nowrap width="1%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td nowrap width="49%" align="left" valign="middle" colspan='3' class="BorderRight BorderBottom questext2">
						<%Response.Write("<input id='txtTeamDescr' name='txtTeamDescr' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("TeamDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:80%' TabIndex='1'>")%>
					</td>
				    <td nowrap width="1%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                        &nbsp;<a class='AncHomePage' href='javascript:jsCallMasterForm("USERNAV")'>Head</a><sup>*</sup>&nbsp;</td>
				    <td nowrap colspan='2' class="BorderRight BorderBottom questext2">
						<%
						    
						    Response.Write("<input id='txtTeamCord' name='txtTeamCord' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("CoUserName")), "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:80%' TabIndex='2' />")
						    Response.Write("<input type='hidden' id='hdCordID' name='hdCordID' value='" & Trim(dtHdr.Rows(0).Item("CoUserID")) & "' /> ")
						    If intMode <> 0 Then
						        strValue = "jsOpenHelp(" & Chr(34) & "19" & Chr(34) & "," & Chr(34) & "txtTeamCord" & Chr(34) & "," & Chr(34) & "hdCordID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "fContactID is null" & Chr(34) & ",-1,1," & Chr(34) & "" & Chr(34) & ")"
						        Response.Write("<img style='cursor: pointer' onclick='javascript:" & strValue & "' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='3'>")
						    End If
						%>
					</td>
				</tr>
				<tr><td class="FourPX">&nbsp;</td></tr>
			</table>
            	
			<!--===== TabList Div =====================================================================================-->
            <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                    <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                        <ul id="tabUL1"> 	
			                <% 
			                    Dim i As Integer
			                    For i = 0 To dtTeamType.Rows.Count - 1
			                        Response.Write("<li><a id ='exHdrTeam" & dtTeamType.Rows(i).Item("MainID") & "_a' onclick='" & "MakeMeSelected(this.id," & Chr(34) & "exHdrTeam" & dtTeamType.Rows(i).Item("MainID") & Chr(34) & ");'><strong>" & Trim(dtTeamType.Rows(i).Item("MainDescr")) & "</strong></a></li>")
			                    Next
			                    %>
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
			    <% DisplayTeams() %>            
            </div>            
     
                <% DisplayAlliances()
                
                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
                Response.Write("<td colspan='2' align='right' class='BorderPageBottom silver' height='20'>&nbsp;")
			    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
			            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
			            & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
			    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
			    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
			    Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
	        %>
			
			
			<input type="hidden" id="hdSaveDtl" name="hdSaveDtl" />
			<input type="hidden" id="hdpRowID" name="hdpRowID" value="<%=Trim(strpRowID)%>" /> 
			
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
