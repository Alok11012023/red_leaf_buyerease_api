<%@ Page Language="VB" AutoEventWireup="false" CodeFile="StockTranxItemPOEntry.aspx.vb" Inherits="BuyerEaseBH.StockTranxItemPOEntry" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrStockTranxItemPoEntry" runat="server">   
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />     
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server" >
	    <%
	        DisplayChallanHeader()
	        DisplayItemDetails()
	        DisplayPODetails()
        %>					
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr>
				<td nowrap colspan='6' align="left" valign="middle" class="BorderLeft BorderBottom">
                <input type="hidden" id="hdRcvQtyApproval" name="hdRcvQtyApproval" value="0" runat="server" />
					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>
			</tr>
        <%
            '' -------------- Audit Log --------------------------------------------------->
            Response.Write("<tr>")
            Response.Write("<td colspan='6'><br><br>")

        
            Response.Write("<input type='text' id='hdVendorPODs2' name='hdVendorPODs2' value='' style='width:0px; height: 0px' onfocus='VendorPOSelected()' TabIndex='73' />")
           '-----------Changed BY Vinay Rai
            If Val(strTrxTypeID) = 11 And Val(strMaterialType) = 1 Then
                Response.Write("<input type='button' id='btnVendorPOHelp' name='btnVendorPOHelp' style='display:none' value='' onclick='StockTransactionPO_VendorPOSelected()' TabIndex='73' />")
            ElseIf InStr("__24__26__14__54__34__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<input type='button' id='btnVendorPOHelp' name='btnVendorPOHelp' style='display:none' value='' onclick='StockTransactionJO_JobworkerSelected()' TabIndex='73' />")
            ElseIf Val(strTrxTypeID) = 23 Then
                Response.Write("<input type='button' id='btnVendorPOHelp' name='btnVendorPOHelp' style='display:none' value='' onclick='StockTransactionJO_VendorJOIssueSelected()' TabIndex='73' />")
            ElseIf Val(strMaterialType) = 0 And  Val(strMaterialType) = 0 And InStr("__11__13__53__33__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                
                Response.Write("<input type='button' id='btnVendorPOHelp' name='btnVendorPOHelp' style='display:none' value='' onclick='StockTransactionJO_VendorJOSelected()' TabIndex='73' />")
            End If
            Response.Write("<input type='hidden' id='hdVendorPOID2' name='hdVendorPOID2' value='' />")

            Response.Write("<input type='hidden' id='hdQtyString' name='hdQtyString' value='' />")
            Response.Write("<input type='hidden' id='TrnxType' name='TrnxType' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            FrontObject.GetPageFooter("StockTranxEntry", False, True, 4, 2, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
        %>					
		</table>
        <input type="submit" id="btnUpdate" name="btnUpdate" value="Save" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px" />
    </form>
  </body>
</html>
