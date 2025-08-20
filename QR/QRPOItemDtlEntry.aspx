<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.QRPOItemDtlEntry" CodeFile="QRPOItemDtlEntry.aspx.vb" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />

        <table cellpadding="1" cellspacing="0" width="100%" border="0">
		    <tr class='GroupHead' height='22'>
				<td  nowrap id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" colspan="5" class = "GroupHead"></td>
				<td noWrap align="right">
					<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
				</td>
			</tr>

            <tr height='26'>
					<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
					<td align="right" colspan="4" class="BorderRight BorderBottom" nowrap>
					    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
                        <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
					 </td>
				</tr>
	</table>

    <% 
        DisplayQRHdr()
        DisplayQRItemDetails_QuantityDetails()
        DisplayQRItemDetails_PackagingAppearance()
        DisplayQRItemDetails_PackagingMeasurement()
        DisplayQRItemDetails_Barcodes()
        DisplayQRItemDetails_OnSiteTest()
        DisplayQRItemDetails_Workmanship()
        DisplayQRItemDetails_SamplePurpose()
        DisplayQRItemDetails_ItemMeasurement()
        DisplayQRItemDetails_Enclosure()
        DisplayQRItemDetails_TestReport()
        
        ' ================= Digital Images ======================================================
        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
        Response.Write("<table name='exHdrQRItemDetails_Digitals' id='exHdrQRItemDetails_Digitals' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
        DisplayQRItemDetails_DigitalImage()
        
        If intMode > 0 AndAlso blnDigital Then
            Response.Write("<tr name='exQRItemDetails_Digitals' id='exQRItemDetails_Digitals' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
    %>
        <input id="inpDigitalImages_UploadImage" type="file" runat="server" name="inpDigitalImages_UploadImage" class="InputButtonBorder XXSmall" onchange='DigitalImages_SetFilePath()' style="width:70px; height: 20px" />&nbsp;
    <%
        Response.Write("</td></tr>")
    End If
    Response.Write("<tr><td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
    Response.Write("</table>")
    ' =======================================================================================
    
    Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
    Response.Write("<tr>")
    Response.Write("<td class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;</td>")
    Response.Write("<td class='BorderPageBottom silver XXSmall Italic' align=right>")
    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
        & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
        & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
    Response.Write("</td>")
    Response.Write("</tr>")
    Response.Write("</table>")

    %>
    <input type='hidden' id="hdSelectDefectID" name="hdSelectDefectID" />
    <input type='text' id="hdSelectDefectDs" name="hdSelectDefectDs" style="width:0px; height:0px;"  onfocus="jsWorkmanship_DefectPointSelected()" />
    <input type='hidden' id="hdSelectOnSiteMe_TestID" name="hdSelectOnSiteMe_TestID" />
    <input type='text' id="hdSelectOnSiteMe_TestDs" name="hdSelectOnSiteMe_TestDs" style="width:0px; height:0px;" onfocus="jsOnSiteMe_TestSelected()" />
    <input type='hidden' id="hdSelectSamplePurposeID" name="hdSelectSamplePurposeID" />
    <input type='text' id="hdSelectSamplePurposeDs" name="hdSelectSamplePurposeDs" style="width:0px; height:0px;" onfocus="jsSamplePurposeSelected()" />
    <input type='hidden' id='hdSaveQRItemDetails_QuantityDetails' name='hdSaveQRItemDetails_QuantityDetails' />
    <input type='hidden' id='hdSavePackagingApperanceLabelDescription' name='hdSavePackagingApperanceLabelDescription' />
    <input type='hidden' id='hdSaveOnsiteTest' name='hdSaveOnsiteTest' />
    <input type='hidden' id='hdSaveWorkmanshipDefectPoints' name='hdSaveWorkmanshipDefectPoints' />
    <input type='hidden' id='hdSaveSamplePurpose' name='hdSaveSamplePurpose' />
    <input type='hidden' id='hdSaveDigitalImage' name='hdSaveDigitalImage' />
    <input type='hidden' id='hdSaveItemMeasurement' name='hdSaveItemMeasurement' />

</asp:Content>


