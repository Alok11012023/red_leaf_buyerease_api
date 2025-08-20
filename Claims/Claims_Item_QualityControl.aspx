<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Claims_Item_QualityControl"
    CodeFile="Claims_Item_QualityControl.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrClaims_Item_QualityControl" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>

            <table cellpadding="1" cellspacing="0" width="100%" border="0">
			<tr class='GroupHead' height='26'>
				<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;Warehouse Inspection</a></td>
				<td noWrap colspan="3" align="right">
					<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:jsC1Window_Hide('<%=sC1Win%>')"/>&nbsp;
				</td>
			</tr>
			<tr height='26'>
            <td align="left" colspan="5" valign="top" class="BorderLeft BorderBottom">&nbsp;
				  <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>	
				<td align="right" colspan="3" class="BorderRight BorderBottom" nowrap>&nbsp;
					<input type="button" name="btnUpdate" id="btnUpdate" value="Update" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" onclick="callSubmit()" />
				</td>			
			</tr>
        </table>

    <% 
        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

        Response.Write("<tr>")
        Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
        Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
        Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write(dtHdr.Rows(0).Item("ItemBriefDescr") & "</td>")

        Response.Write("<td nowrap valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "</td>")
        Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write(dtHdr.Rows(0).Item("CustomerItemRef") & "</td>")

        Response.Write("<td nowrap valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "</td>")
        Response.Write("<td colspan='3' class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write("<input type='text' name='txtPONo' id='txtPONo' value='" & Trim(dtHdr.Rows(0).Item("BuyerPONo")) & "' " & IIf(intMode > 0, "onblur='PO_ONChange()'", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:85%' />")
        Response.Write("<input type='hidden' name='hdPONo' id='hdPONo' value='" & Trim(dtHdr.Rows(0).Item("BuyerPONo")) & "' >")
        Response.Write("<input type='hidden' name='hdPOHdrId' id='hdPOHdrId' value='" & Trim(dtHdr.Rows(0).Item("POHdrID")) & "' >")
        Response.Write("<input type='hidden' name='hdPOHdrId2' id='hdPOHdrId2' value='" & Trim(dtHdr.Rows(0).Item("POHdrID")) & "' >")
        If intMode > 0 Then
            Response.Write("<img style='CURSOR: pointer' onclick='PO_OpenHelp()' alt='Select PO' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'/>")
        End If
        Response.Write("</td>")

        Response.Write("<tr>")
        Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
        Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
        Response.Write("<td colspan='3' class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write(dtHdr.Rows(0).Item("ThemeDescr") & "</td>")

        Response.Write("<td nowrap valign='middle' class='BorderRight BorderBottom questext2'>Vendor</td>")
        Response.Write("<td colspan='3' class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write("<input type='text' name='txtSupplierName' id='txtSupplierName' value='" & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "' readonly class='InputNoBorder questext2 Bold' style='width:85%' />")
        Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' />")
        If intMode > 0 Then
            Response.Write("<img style='CURSOR: pointer;display:" & IIf(Trim(dtHdr.Rows(0).Item("POHdrID")) <> "", "none", "") & "' onclick='jsOpenHelp(" & Chr(34) & "209" & Chr(34) & ", " & Chr(34) & "txtSupplierName" & Chr(34) & ", " _
                           & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' " _
                           & " id='imgVendorHelp' name='imgVendorHelp'/>")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
 
        Response.Write("<tr>")
        Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>Responsibility</td>")
        Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
        Response.Write("<table width='90%' cellpadding='0' cellspacing='0' >")
        Response.Write("<tr>")
        Response.Write("<td style='width:1%' class='questext2 Bold'>")
        Response.Write(FrontObject.BuildHTMLRadioList("Self~2|Vendor~1|Supplier~0", "Responsibility", Val(dtHdr.Rows(0).Item("Responsibility")), intMode > 0))
        Response.Write("</td>")
        Response.Write("<td>&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("</table>")
        Response.Write("</td>")
        
        Response.Write("<td nowrap valign='middle' class='BorderRight BorderBottom questext2'>" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), "'", "&#39;") & "</td>")%>
        <td class="BorderRight BorderBottom questext2 Bold" style="width: 28%">            
            <asp:DropDownList id="cboInspector" runat="server" Height="22" Width="100%" CssClass="questext2" >
            </asp:DropDownList>
        </td>
     <%
         Response.Write("<td align='left' nowrap valign='middle'  class='BorderRight BorderBottom questext2 Bold' width='1%'>Attachment Title&nbsp;</td>")
         Response.Write("<td align='left' colspan='2' nowrap valign='middle'  class='BorderTop BorderBottom questext2'>")

         If Trim(dtHdr.Rows(0).Item("FileName")) <> "" Then strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Community/Claim/" & Trim(dtHdr.Rows(0).Item("FileName"))
         'Response.Write("<a href=javascript:window.open('" & strValue1 & "') class='AncHomePage' style='width:100%;display:" & IIf(Trim(dtHdr.Rows(0).Item("FileName")) <> "", "", "none") & "'>" & Replace(Trim(dtHdr.Rows(0).Item("Title")), "'", "&#39;") & "&nbsp;</a>")
         Response.Write("<a href=" & Chr(34) & "javascript:jsOpenImage('" & Replace(Trim(dtHdr.Rows(0).Item("FileName")), "'", "&#39;") & "','',1);" & Chr(34) & " class='AncHomePage' style='width:100%;display:" & IIf(Trim(dtHdr.Rows(0).Item("FileName")) <> "", "", "none") & "'>" & Replace(Trim(dtHdr.Rows(0).Item("Title")), "'", "&#39;") & "&nbsp;</a>")
         Response.Write("<input id='txtTitle' name='txtTitle' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("Title")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%;display:" & IIf(Trim(dtHdr.Rows(0).Item("FileName")) <> "", "none", "") & "' />")
         Response.Write("<input type='hidden' name='hdFilePath' id='hdFilePath' value=''>")
		 Response.Write("</td>")			
       
         Response.Write("<td align='left' nowrap valign='middle'  class='BorderTop BorderRight BorderBottom' width='1%'>")
          If inpfileup.Visible Then%>
				<input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='putfilepath()' style="width: 70px; height: 20px" />
     <% End If
		Response.Write("</td>")	

         Response.Write("</tr>")
        
         Response.Write("<tr>")
         Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>Inspected Qty</td>")
         Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
         Response.Write("<input type='text' name='txtInspectedQty' id='txtInspectedQty' value='" & Val(dtHdr.Rows(0).Item("InspectedQty")) & "' " & IIf(intMode > 0, "onblur='getRoundFloat(this,3)'", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:85px' />")
         Response.Write("</td>")
        
         Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>Defective Qty</td>")
         Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
         Response.Write("<input type='text' name='txtDefectiveQty' id='txtDefectiveQty' value='" & Val(dtHdr.Rows(0).Item("DefectiveQty")) & "' " & IIf(intMode > 0, "onblur='getRoundFloat(this,3)'", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:85px' />")
         Response.Write("</td>")
        
         Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>Penalty Amount</td>")
         Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
         Response.Write("<input type='text' name='txtPenaltyAmt' id='txtPenaltyAmt' value='" & Val(dtHdr.Rows(0).Item("PenaltyAmt")) & "' " & IIf(intMode > 0, "onblur='getRoundFloat(this,2)'", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:85px' />")
         Response.Write("</td>")
        
         Response.Write("<td nowrap valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>Negotiated Amount</td>")
         Response.Write("<td class='BorderRight BorderBottom questext2 Bold'>")
         Response.Write("<input type='text' name='txtNegotiatedAmt' id='txtNegotiatedAmt' value='" & Val(dtHdr.Rows(0).Item("NegotiatedAmt")) & "' " & IIf(intMode > 0, "onblur='getRoundFloat(this,2)'", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:85px' />")
         Response.Write("</td>")
        
         Response.Write("</tr>")
        
         '================= Remarks =============================================================
         Response.Write("<tr>")
         Response.Write("<td colspan='8' width='99%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver questext2 Bold'>Remarks</td>")
         Response.Write("</tr>")
            
         Response.Write("<tr>")
         Response.Write("<td colspan='8' width='99%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
         Response.Write("<textarea id='txtRemark' " & IIf(intMode > 0, "", " readonly ") & " " _
             & " name='txtRemark' rows='4' cols='80' style='width:99%'>")
         Response.Write(Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "&#39;") & "</textarea>")
         Response.Write("</td>")
         Response.Write("</tr>")
         Response.Write("<tr><td colspan='8' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
         Response.Write("</table>")
        
         DisplayCliamItemDetails_DefectDetails()
        
         DisplayQRItemDetails_DigitalImage()
        
    %>
    <input id='btnUpload' style='WIDTH: 0px; HEIGHT: 0px; visibility: hidden' type='submit' value='Upload' name='btnUpload' runat='server' />
     <%------------- PO -------------------------%>
    <input type='hidden' id='hdPO_AddRowID' name='hdPO_AddRowID' />
    <input type='text' id="hdPO_AddRowDs" name="hdPO_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
    <input type='button' id='btnPO_AddRow' name='btnPO_AddRow' onclick='PO_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />

    <input type="button" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px; display: none"/>
    </form>
</body>
</html>
