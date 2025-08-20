<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXTranRuleListMaster.aspx.vb" Inherits="BuyerEaseBH.EDIXTranRuleListMaster" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html>
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>
		    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" style="height:24">
				    <td colspan='3' align='left'>&nbsp;<asp:Literal ID="ltlFormCaption" runat="server" />&nbsp;</td>
			    </tr>
			    <tr style="height:24">
				    <td nowrap width='10%' align='left' valign='middle' class='questions'>&nbsp;</td>
                     <td nowrap width='80%' align='center' valign='middle' class='questions'>&nbsp; 
					    <%
					        Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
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
				        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; display:none' />					    
                     </td>	
                    <td nowrap width='10%' align='right' valign='middle' class='questions'>&nbsp;
                      <input type='button' value='Add New' id='btnAdd' name='btnAdd' runat='server' style='WIDTH: 60px; HEIGHT: 20px'  class='InputButtonBorder XXSmall' />&nbsp;
                      <input type='submit' value='Remove' id='btnRemove' name='btnRemove' runat='server' style='WIDTH: 60px; HEIGHT: 20px' class='InputButtonBorder XXSmall'/>
                    </td>
			    </tr>
               </table>
			  <%
			      FillGrid()
			  %>
                <asp:Panel ID="plnAddNew" style="display: none" runat="server" Width = "300px">
                <div class="ModelPopupDiv"> 
                <div id="popHeaderAddRule" class="GroupHead" style="height:20px;">
                    &nbsp;Add New Rule&nbsp;
                 </div> 
                 <div class="ModelPopupBody">       
                    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			         <tr>
				        <td nowrap width='40%' class="BorderTop BorderLeft BorderRight BorderBottom questions" align='left' valign='middle' >&nbsp;Field Name</td>
                        <td nowrap width='60%' class="BorderTop BorderRight BorderBottom questions" align='left' colspan ='2' valign='middle' >&nbsp;
                            <asp:DropDownList ID ="cboFieldName" runat="server" Height="22" Width="90%" Font-Size="X-Small"  AutoPostBack="false" ></asp:DropDownList>
                        </td>
                    </tr>
                      <tr>
				        <td nowrap width='40%' class="BorderLeft BorderRight BorderBottom questions" align='left' valign='middle' >&nbsp;Field Value</td>
                        <td nowrap width='40%' class="BorderBottom questions" align='left' valign='middle' >&nbsp;
                            <input type="text" id="txtFieldValue" name ="txtFieldValue" runat ="server" value='' readonly="readonly"  class='InputNoBorder questions'  />
                        </td>       
                        <td nowrap width="10%" class="BorderRight BorderBottom questions" align='left' valign="middle">
                            <input type='hidden' runat='server' value='' name='hdFieldValue'  id='hdFieldValue'  /> 
                            <IMG style='CURSOR: pointer' onclick="OpenSourceHelp('990','hdFieldValue','txtFieldValue','')" alt='Map' src='<%= CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) %>/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;
                         </td>
                    </tr>
                     <tr>
				       <td nowrap width='100%' colspan='3' align='center' valign='middle'>
                         <br />
                         <input type='submit' value='Save' id='btnSave' name='btnSave' runat='server' style='WIDTH: 60px; HEIGHT: 20px'  class='InputButtonBorder XXSmall' />&nbsp;
                         <input type='submit' value='Cancel' id='btnCancel' name='btnCancel' runat='server' style='WIDTH: 60px; HEIGHT: 20px' class='InputButtonBorder XXSmall'/>                    
                       </td>
                    </tr>
                    </table>
                </div>
                </div>
                </asp:Panel>
                <ajaxToolkit:ModalPopupExtender ID="mpeAddRule" runat="server" PopupControlID ="plnAddNew" PopupDragHandleControlID = "popHeaderAddRule" Drag="true" TargetControlID="btnAdd" 
                DropShadow="true" OkControlID="btnSave" CancelControlID="btnCancel" BackgroundCssClass = "ModalPopupBG" OnOkScript="SaveButton_Click();">
              </ajaxToolkit:ModalPopupExtender>		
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
