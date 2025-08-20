<%@ Page Language="VB" AutoEventWireup="false" CodeFile="MaterialInspection.aspx.vb"
    Inherits="BuyerEaseBH.MaterialInspection" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="2" width="100%" border="0">
        <!--------------- Challan Header ---------------------------------------------->
        <tr class="GroupHead" style="height: 22">
            <td nowrap align="left" colspan="7">
                <a id="Top" class='GroupHead'>&nbsp;<%= Me.Title%></a>&nbsp;
            </td>
            <td nowrap align="right">
                &nbsp;
                <input id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()"
                    type="button" value="Exit" name="btnbck" />
            </td>
        </tr>
        <%If lblErrorMsg.Visible Then%>
        <tr>
            <td nowrap colspan='8' align="left" valign="middle" class="BorderLeft BorderRight">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <tr height='26'>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                &nbsp;
            </td>
            <td nowrap colspan='6' align='right' class="BorderBottom BorderRight">
                <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 100px; height: 20px" />
            </td>
        </tr>
        <!----- Material, Vendor, Stock Date --------------------------->
        <tr>
            <%
                'Material
                Response.Write("<td width='2%' class='BorderRight BorderBottom questext2'>&nbsp;Material&nbsp;</td>")
                Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write(" &nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm('MATERIALENT','" & dtHdr.Rows(0).Item("ItemTypeID") & "','" & dtHdr.Rows(0).Item("CategoryID") & "','" & dtHdr.Rows(0).Item("MaterialID") & "') class='questions'>" & dtHdr.Rows(0).Item("ItemDescr") & "</a>&nbsp; </td>")
            
                'Vendor
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;From&nbsp;")
                If Format(Val(strTrxTypeID), "00") = "11" Then Response.Write("Supplier")
                If Format(Val(strTrxTypeID), "00") = "13" Then Response.Write("Processor")
                If Format(Val(strTrxTypeID), "00") = "31" Then Response.Write("Store/PU")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap width='28%' colspan='3' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf(Format(Val(strTrxTypeID), "00") = "31", Trim(dtHdr.Rows(0).Item("ToStoreName")), Trim(dtHdr.Rows(0).Item("VendorName"))) & "&nbsp;</td>")
            
                'Stock Date
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>&nbsp;Stock Date&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("<input id='txtStockDt' name='txtStockDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat) & "' readOnly class='InputNoBorder questext2' style='width:90px' TabIndex='7' />")
                Response.Write(" </td>")
            %>
        </tr>
        <!----- To Store, Challan No, Inspection Date --------------------------->
        <tr>
            <%  
                'To Store
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;To Store</td>")
                Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(dtHdr.Rows(0).Item("StoreName")) & "</td>")
            
                'Challan No
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Challan No.</td>")
                Response.Write("<td nowrap width='28%' colspan='3' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(dtHdr.Rows(0).Item("ChallanNo"), "'", "&#39;") & "</td>")
                
                'Inspection Date
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>&nbsp;Inspection Date&nbsp;</td>")
                Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtMatInspDate", "hdMatInspDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DefectCheckList_InspectionDt")), , Trim(strMatInspID) = "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
            %>
        </tr>
        <!----- Received Qty, Physical Qty, Accepted Qty --------------------------->
        <tr>
            <%  
                'Received Qty
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>&nbsp;Received Qty.&nbsp;</td>")
                Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write(" &nbsp;" & dtHdr.Rows(0).Item("Qty") & "&nbsp;" & Trim(dtHdr.Rows(0).Item("UnitDs")) & "</td>")
            
                'Physical Qty
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Physical Qty&nbsp;</td>")
                Response.Write("<td nowrap width='28%' colspan='3' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & dtHdr.Rows(0).Item("PhysicalQty") & "&nbsp;" & Trim(dtHdr.Rows(0).Item("UnitDs")) & "</td>")
            
                'Accepted Qty
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Accepted Qty&nbsp;</td>")
                Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & dtHdr.Rows(0).Item("AcceptedQty") & "&nbsp;" & Trim(dtHdr.Rows(0).Item("UnitDs")) & "</td>")
            %>
        </tr>
        <tr>
        <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38")%>&nbsp;</td> 
					<td width="38%" class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboStatus.Visible And cboStatus.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboStatus.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboStatus.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
            <%  

            
                'Physical Qty
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>")
                Response.Write("<td nowrap width='28%' colspan='3' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(dtHdr.Rows(0).Item("UnitDs")) & "</td>")
            
                'Accepted Qty
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>")
                Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>")
            %>
        </tr>

        <%
            '' ----- GAP ----------------------------------------------------------->
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
            '' ========== END - HEADER =======================================================================
        %>
    </table>
    <%       
        DisplayMatrialInspection_CheckList()

        '' ========== FOOTER =============================================================================
        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

        '' -------------- Audit Log --------------------------------------------------->
        Response.Write("<tr>")
        Response.Write("<td colspan='6' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
        Response.Write("<td colspan='2' class='BorderPageBottom silver XXSmall Italic' align=right>")
        'Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")
        Response.Write("All dates are in dd-MMM-yyyy Format&nbsp;</font> ")
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("</table>")
    %>
    <!--===============================================================================================-->
    <%
        Response.Write("<input type='hidden' id='hdChallanDtlID' name='hdChallanDtlID' value='" & Trim(strChallanDtlID) & "' />")
        Response.Write("<input type='hidden' name='hdQRStatus' id='hdQRStatus' value='" & Trim(strStatus ) & "' />")
        'Response.Write("<input type='hidden' id='hdItemIDNot2Save' name='hdItemIDNot2Save' value='' />")       
    %>
    <!-- --------------C1 Calender ------------------------------------------------ -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- -------------------------------------------------------------------------- -->
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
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
