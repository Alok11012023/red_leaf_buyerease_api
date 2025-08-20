<%@ Page Language="VB" AutoEventWireup="false" CodeFile="ClaimNav.aspx.vb" Inherits="BuyerEaseBH.ClaimNav" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrClaim" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script language="javascript">

//		function Home()
//			{
//				parent.location="<%=CommonFxn.GMainPage%>";
//			}

		</script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

			<%
				Dim blnAdd as boolean
			    blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "011")
			%>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='2'>&nbsp;Claim(s)</td>
					    <td nowrap align="right">&nbsp;</td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left'>
						    &nbsp;Search
						    <input id="txtSearch" name="txtSearch" class="InputText" type="text" runat="server" />
						    <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "025" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					         Response.Write("<input name='btnAdvSearch' id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' onclick='javascript:" & strValue & "' />")
                         %>
					    </td>
					   <td noWrap align='left'>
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
                        <input type='submit' name='btnPageReload' id='btnPageReload' runat='server' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' name='btnBulkUpdate' id='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
                       </td>
					    <td noWrap align='right'>
						    <%
						        If blnAdd Then
						            'strVal = "onclick='OpenFormParamEx(" & Chr(34) & "ClaimEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID= " & strOptionID & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ");'"
						            'jsCallMasterForm("CLAIM", jRowID)
						            strVal = "onclick='jsCallMasterForm(" & Chr(34) & "CLAIM" & Chr(34) & ");'"
						            Response.Write("<input name='btnClaim' id='btnClaim' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' " & strVal & " type='button' value='Add' />&nbsp;")
						            'Response.Write("<input id='btnClaim' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='AddClaim(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnClaim'>&nbsp;")
						        End If
				                If CommonFxn.GetOption("401057") Then
						            strValue = "jsOpenReport(" & Chr(34) & "025" & Chr(34) & ", " & Chr(34) & "401057000" & Chr(34) & ", 0, 0, 0, 0, " _
						                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						            Response.Write("<input name='btnList' id='btnList' class='InputButtonBorder XXSmall' style='WIDTH: 70px; HEIGHT: 20px; margin-right: 2px' type='button' value='Listing' onclick='javascript:" & strValue & "' />")
						        End If
						        If CommonFxn.GetOption("301041") Then
						            strVal = "onclick='OpenFormParamEx(" & Chr(34) & "../Shipping/PaymentNav.aspx" & Chr(34) & "," & Chr(34) & "OptionId=301041000&pRowID=&Mode=2" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ", 1)'"
						            Response.Write("<input name='btnPayment' id='btnPayment' class='InputButtonBorder XXSmall' style='WIDTH: 70px; HEIGHT: 20px; margin-right: 2px' type='button' value='Payments' " & strVal & " />")
						        End If
						    %>	
					    </td>
				    </tr>
				  </table>
				  <%FillGrid%>
                  <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	              <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
				  <table cellspacing='0' cellpadding='1' width='100%' border='0'>
                    <tr>
                         <td nowrap align="left" class='questext2'>
                            <%
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Setteled;&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Pending;&nbsp;")

                                Response.Write("&nbsp;&nbsp;&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments;&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments;&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread;&nbsp;")
                            %>
                            <!-- -------------------------------------------------------------------------- -->
                        </td>
                        <td align='right' valign='top'>
                            <%--<input id='btnRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='submit' value='Remove' name='btnRemove' runat='server' />--%>
                            <%Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;") %>  
                            &nbsp;
                        </td>
                    </tr>
                </table>
			    <input type='hidden' id = 'hdStyleID' name='hdStyleID' />
                <%
                    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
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
