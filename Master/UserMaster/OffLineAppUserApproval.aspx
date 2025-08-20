<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.OffLineAppUserApproval" CodeFile="OffLineAppUserApproval.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
		<body onload="pload()" style="margin: 0 0 0 0">
        <div runat="server" >
        <script type="text/javascript" language="javascript">

        </script>
        </div>
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
                        <td colspan='4'>&nbsp;<%= strTitle%></td>
				    </tr>
				    <tr style="height:27px">
                     <td valign='middle' width="2%">
						&nbsp;Request Type&nbsp<asp:dropdownlist id="cboApprovalType" AutoPostBack="True" runat="server" Font-Size="X-Small" Width="90px" Height="22">
                        <asp:ListItem Selected="True" Value="0">Pending</asp:ListItem>
                        <asp:ListItem Value="1">Approved</asp:ListItem>
                        <asp:ListItem Value="2">Rejected</asp:ListItem>
                        </asp:dropdownlist>
                    </td>
                     <td nowrap valign='middle'>&nbsp;Search&nbsp;
						<input id="txtSearch" style="WIDTH: 90px;HEIGHT:20px;" type="text" size="11" name="txtSearch" runat="server" />
						<input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" name="BtnSearchGo" runat="server" />
					</td>
					 <td noWrap align='center'  width='50%' >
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
				            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
				   
					        &nbsp; 
					    </td>
                     <td nowrap align='right' valign='middle'  width='30%'>
                       <%
						    
                           If bnlApprove Then Response.Write("<input type='button' id='btnApprove' name='btnApprove' value='Approve' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Approve" & Chr(34) & ")'; />&nbsp;")

                           If bnlReject Then Response.Write("<input id='btnRecject' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Reject' name='btnRecject' tabIndex='98' onclick='javascript:BulkAction(2," & Chr(34) & "Recject" & Chr(34) & ")';  />")
						%>
					    </td>
				    </tr>
                    	<tr>
                <td noWrap class="BorderLeftRight" colspan="4" align="left" valign="top">
                <% BindData()%>
                </td>
                </tr>
               
				  </table>




            <table cellspacing='0' cellpadding='1' width='100%' border='0'>
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					        </td>
				        </tr>
				        <%end if%>    
                        
                 </table>
                 
             
				 
			    <!---------------------------------------------------------->
			    <input type='hidden' id = 'hdDtlID'  name='hdDtlID'/>
			    <input type='text' name = 'hdDtl' id = 'hdDtl' style='WIDTH: 0px; HEIGHT: 0px'/>
			    <input type='hidden' id = 'hdStyleID' name='hdStyleID' />
                <%
                    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                %>

                <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' style='width: 0px; height: 0px; visibility:hidden' value='' />
			    <input type="hidden" id="hdBulkUpdateAddParam" name="hdBulkUpdateAddParam" value="" />
			    <input type="hidden" id="hdBulkActionParameter" name="hdBulkActionParameter" value="" />
                <input type="hidden" id="hdBulkActionType" name="hdBulkActionType" value="" />

                <input type='button' id='btnMoveTnA_OnHelpSelction' name='btnMoveTnA_OnHelpSelction' onclick='MoveToTnA()' value='Move' style='WIDTH: 0px; HEIGHT: 0px; visibility:hidden' />
                <input type='hidden' id='hdMoveTnA_SelectedValue' name='hdMoveTnA_SelectedValue' value='' />
			    <!-- ----------------------------------------------------------------------- -->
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
