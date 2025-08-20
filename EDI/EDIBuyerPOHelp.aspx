<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EDIBuyerPOHelp" CodeFile="EDIBuyerPOHelp.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//Dtd XHTML 1.0 transitional//EN" "http://www.w3.org/tr/xhtml1/Dtd/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaterialHelpList" runat ="server" >
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <div id="Div1" runat="server">
		<script type ="text/javascript" language="javascript">

		    function selectme(pRowID, jErrNo) {
		        if (window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.hdBuyerPOID != null) {
		            window.opener.document.Form1.hdBuyerPOID.value = pRowID;
		            window.opener.document.Form1.txtBuyerPOID2.value = pRowID;
		            window.opener.document.Form1.txtBuyerPOID2.focus();
		        }
		        window.close();
		    }

		    function CallForm(jGenID, jRowID, jType) {
		        switch (jGenID) {
		            case 'CUS':     // Customer
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=" + jRowID + "&Mode=1&Param=1|", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'VEN':     // Vendor
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=" + jRowID + "&Mode=1&Param=1|", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'MR':     // MR
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID=" + jRowID + "&Mode=1&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'TEM':     // Team
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID=" + jRowID + "&Mode=1&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'LR':     // LR
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=" + jType + "&Mode=1&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'ITEM':     // LR
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'PO':     // LR
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=1&pRowID=" + jRowID + "&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'SET':
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            case 'TNA':
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "", "_blank", "toolbar=no, status=yes, scrollbars");
		                break;
		            default:
		                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID=' + jGenID + "&MainID=" + jRowID + "&pRowID=&GenTypeID=05&OptionID=301085000", "listCountry", "toolbars=no, scrollbars, status=no, width=560, height=400");
		        }
		        return;
		    }

		    function pload() {
		        InitJS('EDIBuyerPOHelp', null, '<%=CommonFxn.Projectdetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		    }

        </script>
        </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID = "smEDIPOItemHelp" runat="server"></asp:ScriptManager>
		<table cellspacing='0' cellpadding='0' width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">Buyer PO Help</td>
					<td noWrap align="right">
						<input id="btnClose" class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="btnClose" />&nbsp;
					</td>
				</tr>

                <%
                    ' -- Customer, Buyer PO No. & Date --------------------------------------------
                    Response.Write("<tr>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom'>&nbsp;Customer&nbsp;</td>")
                    Response.Write("<td colspan='2' width='48%' nowrap align='left' valign='middle' class='BorderTop BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & strCustomerID & Chr(34) & ")' class='AncHomePage'>" & strCustomerName & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;Vendor&nbsp;</td>")
                    Response.Write("<td colspan='2' width='48%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & strVendorID & Chr(34) & ")' class='AncHomePage'>" & strVendorName & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")

                %>
				
				<tr height="26">
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom'>&nbsp;PO</td>
					<td valign="middle" colspan='2' noWrap align="left" class='BorderBottom'>
						<asp:dropdownlist id="cboPoType" runat="server" Height="22" Width="139px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
                   </td>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom'>&nbsp;Status</td>
					<td valign="middle" colspan='2' noWrap align="left" class='BorderRight BorderBottom'>   
						<asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="139px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
                   </td>
				</tr>
				<tr>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom'>&nbsp;Serach&nbsp;</td> 
					<td valign="middle" noWrap align="left" class='BorderBottom'>
                        <input id="TxtSearch" type="text" style="width:180px" name="TxtSearch" runat="server" />
                        <input id="Btngo" type="button" class='InputButtonBorder XXSmall' value="Go" name="Btngo" runat="server" />&nbsp;
                    </td> 
					<td valign="middle" noWrap align="left" colspan="3" class='BorderLeft BorderBottom '>&nbsp;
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
				</tr>
			</table>
			<%
			    Dim strAnchorString, strErrorColor As String
			    Dim intLoop, intStartRow, intErrorCode As Integer
			    Dim strValue, strValue2 As String
			    
				If Not IsNothing(ItemTable) then
			        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			        Response.Write("<tr>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite BorderBottomWhite' valign='middle' align='center' colspan='3'>PO Details</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite BorderBottomWhite' valign='middle' align='center' colspan='2'>Buyer Details</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite BorderBottomWhite' valign='middle' align='center' colspan='5'>Team Details</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderBottomWhite' valign='middle' align='center' colspan='6'>Term Details</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>&nbsp;</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>PO No.</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Receipt Date</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>PO No.</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>PO Date</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Team</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>MR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>QR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>LR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>QPA</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Currency</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Price</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Ship To</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Delivery</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Confirm</td>")
			        Response.Write("<td class='silver XXSmall Bold' valign='middle' align='center'>Ex-Factory</td>")
			        Response.Write("<tr'>")

			        '   For intLoop = 0 To ItemTable.Rows.Count - 1
			        intStartRow = (intSelectedPage * intPageSize)
			        For intLoop = intStartRow To ItemTable.Rows.Count - 1
			            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			            If Trim(ItemTable.Rows(intLoop).Item("TeamID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("MRTeam")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("QRID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("LRID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("QPAID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) = "" Then
			                intErrorCode = 9
			            ElseIf Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) <> Trim(dtSourcePO.Rows(0).Item("CurrencyID")) Then
			                intErrorCode = 8
			            ElseIf Trim(ItemTable.Rows(intLoop).Item("TeamID")) <> Trim(dtSourcePO.Rows(0).Item("TeamID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("MRTeam")) <> Trim(dtSourcePO.Rows(0).Item("MRTeam")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("QRID")) <> Trim(dtSourcePO.Rows(0).Item("QRID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("LRID")) <> Trim(dtSourcePO.Rows(0).Item("LRID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("QPAID")) <> Trim(dtSourcePO.Rows(0).Item("QPAID")) Then
			                intErrorCode = 1
			            Else
			                intErrorCode = 0
			            End If

			            strAnchorString = "javascript:selectme(" & Chr(34) & ItemTable.Rows(intLoop).Item("pRowID") & Chr(34) & "," & intErrorCode & ")"
			            Response.Write("<tr>")

			            ' Icon
			            Response.Write("<td align='center' valign='top' class='BorderLeft BorderRight BorderBottom'>")
			            strValue = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
			            strValue2 = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
			            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
			            Response.Write("&nbsp;</td>")


			            ' PO No
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("IIPoNo")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Recipt Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ReciptDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ReciptDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Buyer PONo
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("BuyerPoNo")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Buyer PO Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("BuyerPoDt")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("BuyerPoDt"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")
						
			            ' Team
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("TeamID")) <> Trim(dtSourcePO.Rows(0).Item("TeamID")), "ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("TeamDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team MR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("MRTeam")) <> Trim(dtSourcePO.Rows(0).Item("MRTeam")), "ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("MR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team QR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("QRID")) <> Trim(dtSourcePO.Rows(0).Item("QRID")), " ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("QR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team LR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("LRID")) <> Trim(dtSourcePO.Rows(0).Item("LRID")), "ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("LR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team QPA
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("QPAID")) <> Trim(dtSourcePO.Rows(0).Item("QPAID")), "ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("QPA")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Currency
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) <> Trim(dtSourcePO.Rows(0).Item("CurrencyID")), "ErrorMessage", "AncHomePage")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("CurrencyDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Price Term
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("PriceTermDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Ship Mode
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("ShipToDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")
			            
			            ' Delivery Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("DeliveryDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("DeliveryDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Confirm Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ConfirmDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ConfirmDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Ex-Factory Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ExFactory")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ExFactory"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            Response.Write("</tr>")
			        Next
			        Response.Write("<tr>")
			        Response.Write("<td nowrap colspan='13' align='left' class='questext2'>")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("</td>")
			        Response.Write("</tr>")
			        Response.Write("</Table>")
			%>
			<%Else%>
			    <table width="100%" height="50%">
				    <tr>
					    <td align="center">
					        <Font style="FONT-WEIGHT: bold; FONT-SIZE: larger; COLOR: red; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: normal">No Data found....</font>
					    </td>
				    </tr>
			    </table>
			<%End if%>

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
