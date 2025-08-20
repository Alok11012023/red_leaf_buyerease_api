<%@ Page Language="VB" AutoEventWireup="false" CodeFile="StockTranxItemEntry.aspx.vb" Inherits="BuyerEaseBH.StockTranxItemEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrStockTranxItemEntry" runat="server">       
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
     <script type="text/javascript" language="javascript">
//     Added by Vinay Rai for RawMaterila help=========== 
         function OpenRawMatHelp(optionID, txtText, txtID, sItemTypeID, sItemCatgID, strPRowID) {
             var sURL, sParam, sSearchOn;
             sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
             sParam = "OptionID=" + optionID + "&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID="+ GetValueByID('hdProductID') +"&ItemCatgID=" + sItemCatgID + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
             OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
         }
         function RawMaterial_OnHelpSelected() {
             var sID, aVal;
             sID = GetValueByID('hdItemID');
             aVal = sID.split('|');
             SetValueByID('hdItemID', '', allTrim(aVal[0]));
         }
     </script>
    <form id="Form1" method="post" runat="server" >
     <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>
	    <%
	        DisplayChallanHeader()
	        DisplayItemDetails()
        %>					
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr>
				<td nowrap colspan='6' align="left" valign="middle" class="BorderLeft BorderBottom">
					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>
			</tr>
        <%
            '' -------------- Audit Log --------------------------------------------------->
            Response.Write("<tr>")
            Response.Write("<td colspan='6' class='XXSmall Italic'><br><br>")
          
            Response.Write("<input type='hidden' id='hdChallanDtlID' name='hdChallanDtlID' value='" & Trim(strChallanDtlID) & "' />")
            
            ''''''''''''''''''''
            'Response.Write("<input type='hidden' id='hdItemColorID2' name='hdItemColorID2' value='' />")
            ''''''''''''''''''''
            Response.Write("<input type='text' id='hdRefVendorChallanNo2' name='hdRefVendorChallanNo2' value='' style='width:0px; height: 0px' onfocus='ChallanRefSelected()' TabIndex='73' />")
            Response.Write("<input type='hidden' id='hdRefVendorChallanID' name='hdRefVendorChallanID' value='' />")

            Response.Write("<input type='hidden' id='hdQtyString' name='hdQtyString' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            FrontObject.GetPageFooter("StockTranxEntry", False, True, 4, 2, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd-MMM-yyyy Format&nbsp;</font></div>")
        %>					
		</table>
        <input type="submit" id="btnUpdate" name="btnUpdate" value="Save" runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px" />
        <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px" />

    <!-- --------------C1 Calender ------------------------------------------------ -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- -------------------------------------------------------------------------- -->

    </form>
  </body>
</html>
