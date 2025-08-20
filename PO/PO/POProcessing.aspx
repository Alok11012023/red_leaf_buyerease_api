<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POProcessing" CodeFile="POProcessing.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat ="server" rel="stylesheet" type="text/css" />
   
</head>
		<body onload="pload()" style="margin: 0 0 0 0">       
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
                        <td colspan='4'>&nbsp;<%=strPOTypesDescr%></td>
					    <td noWrap align="right" colspan='2'>
						    <input type="button" id="btnProcess" name="btnProcess" value="Process" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" runat="server" />&nbsp;
					    </td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left' colspan='2' width='22%' >&nbsp;Search						    
						    <input id="txtSearch" class="InputText" type="text" style="width: 80px;height: 20px" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
                            <%
                                sValue = "jsOpenReport(" & Chr(34) & "009ITM" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                     & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					                Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					                    & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                            %>
                             <input id="btnRefresh" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="button" value="" name="blnRefresh" runat="server"  />
					    </td>
					    <td noWrap align='left' colspan='2' width='22%' >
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
					    <td noWrap align='right' width='22%' >&nbsp;</td>
                        <td nowrap align='right' valign='top'>
                         <cc1:C1Menu ID="mnuPOReports" runat="server" Orientation="Horizontal"
                            WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" 
                            ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="false"  />
					    </td>
				    </tr>
				  </table>
				  <%FillGrid()%>

                  <table cellspacing='0' cellpadding='1' width='100%' border='0'>
				        <tr>
					        <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					        </td>
				        </tr>
				        <tr>
                            <td nowrap align="left" colspan="3" class='questext2'>
                            <%
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                If IsPOApprovalEnabled Then
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                End If
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")

                                Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
                                Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
                                Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")
                            %>
				        </td>
                        <td align='right' valign='top' colspan="3">&nbsp;</td>
                    </tr>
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
                <!-- -------------------------------------------------------------------------- -->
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
