<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnANav" CodeFile="TnANav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server" >    
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />     
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-top:0">
    <div runat="server">
    <script language="javascript">  
	    function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}			
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
       <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>

			<table cellspacing="0"  cellpadding="1" width="100%" border="0">
                <tr class="GroupHead"  style="height:22px">
					<td colspan="3" style="height: 22px"><%="Activity Calandar Template - " & Trim(cboActivityCalendarType.SelectedItem.Text)%></td>
					<td nowrap align="right">&nbsp;
						<%	
						    If intOpenMode <> 1 Then
						        Response.Write("<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />")
						    End If
                         %>
						&nbsp;
					</td>
				</tr>
				<tr style="height:24px">
                    <td valign="middle" width="2%" class="questext2">
						<asp:dropdownlist id="cboActivityCalendarType" AutoPostBack="True" runat="server" Font-Size="X-Small" Width="200px" Height="22"></asp:dropdownlist>
                    </td>
                    <td nowrap valign="middle" class="questext2">&nbsp;Search&nbsp;
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					</td>
                    <td noWrap align="left" class="questext2">&nbsp;
                     <%
                         If DtMaterial.Rows.Count > 0 Then
                             Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & ")'>")
                             Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                             If intTotalPages > 1 And intSelectedPage > 0 Then
                                 Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                             End If
                             If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                 Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                             End If
                         End If
                         Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                         Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
					   %>  
                        <input type='submit' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					&nbsp; 
                    </td>
					<td align="right" class="questext2">&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input id='btnAddTemplate' type='button' value='Add' name='btnAddTemplate' style='width: 60px; height: 20px'  class='InputButtonBorder XXSmall'onclick='javascript:jsCallMasterForm(" & Chr(34) & "TNA_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Val(cboActivityCalendarType.SelectedValue) & Chr(34) & "," & 1 & "," & strOptionID & ");'  tabindex='44' />")
						    End If
						%>
					&nbsp;</td>
				</tr>
			</table>

			<%
			    FillGrid()
			%> 	
			<!---------------------------------------------------------->
			<input id="hdDtlID" type="hidden" name="hdDtlID" />
			<input type="text" name="hdDtl" id="hdDtl" style="WIDTH: 0px; HEIGHT: 0px" onfocus="ShowItem()" />
			<input id="hdMatID" type="hidden" name="hdMatID" />
			<input id="hdCatgID" type="hidden" name="hdMatID" />
			<input type="hidden" id="hdParam" name="hdParam" value='<%=strParamString%>' /> 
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
