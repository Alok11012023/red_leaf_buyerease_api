<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.InspectionReportItemDetailSBMS" CodeFile="InspectionReportItemDetailSBMS.aspx.vb" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
<script type="text/javascript" language="javascript">
    function OpenHelp(jHelpID, TxtText, txtID) {
        window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField=" + txtID + "&TextField=" + TxtText + "&TextAlso=T", "_blank", "toolbars=no, scrollbars, status=no, width=450, height=360");
    }
</script>
<table cellpadding="1" cellspacing="0" width="100%" border="0">
	<tr class='GroupHead' style="height:22">
		<td  nowrap id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" colspan="5" class = "GroupHead"></td>
		<td noWrap align="right">
			<input type='button' id='btnbck' name='btnbck' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")%>' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:CloseME()'/>&nbsp;
		</td>
	</tr>

    <tr style="height:26">
		<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
			<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
		</td>
		<td nowrap align="right" colspan="4" class="BorderRight BorderBottom">
			<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px" />
            <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
            <%  If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "INSPITEMDETAILS" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
				%>
		</td>
	</tr>
</table>
<%DisplayQRHdr() %>

<!--===== TabList Div =====================================================================================-->
<div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">                                
                    <li><a id = "exHdrQRItemDetails_QtyDetails_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_QtyDetails')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~200")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_PackagingAppearanceAndLabeling_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_PackagingAppearanceAndLabeling')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_PackagingMeasurementWeightQuantity_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_PackagingMeasurementWeightQuantity')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Barcodes_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Barcodes')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_On_Site_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_On_Site')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_WorkManShip_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_WorkManShip')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~241"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_SamplePurpose_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_SamplePurpose')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~243"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_ItemMeasurement_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_ItemMeasurement')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~244"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Enclosure_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Enclosure')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~17")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_TestReport_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_TestReport')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~154"))%></strong></a></li>
                    <li><a id = "exHdrQRInspectionHistory_a" onclick="MakeMeSelected(this.id,'exHdrQRInspectionHistory')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~254"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_QRParam_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_QRParam')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_ProdSpecs_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_ProdSpecs')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~257"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_MoreParameters_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_MoreParameters')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_FabricInspection_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_FabricInspection')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~259"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Digitals_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Digitals')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~261")) %></strong></a></li>
                </ul>
            </div>
         </td>
         <td class="scrollBtnContainer" align="left" style="display:none;" valign="bottom"> 
            <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
            <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
        </td>                    
       </tr>
    </table>
</div>
<!--===== TabList Container Div Start =====================================================================-->
<div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
<%     
    'DisplayQRItemDetails_QuantityDetails()
    'DisplayQRItemDetails_PackagingAppearance()
    'DisplayQRItemDetails_PackagingMeasurement()
    'DisplayQRItemDetails_Barcodes()
    'DisplayQRItemDetails_OnSiteTest()
    'DisplayQRItemDetails_Workmanship()
    'DisplayQRItemDetails_SamplePurpose()
    'DisplayQRItemDetails_ItemMeasurement()
    'DisplayQRItemDetails_Enclosure()
    'DisplayQRItemDetails_TestReport()
    'DisplayQRInspectionHistory()
    'DisplayQRParamDetails()
    DisplayQRItemDetails_ShadeInspection()
    'DisplayQRItemDetails_ProductSpecification()
    'DisplayQRItemDetails_MoreParameters()
    DisplayQRItemDetails_FabricInspection()
    DisplayQRDefectsDetails_FabricInspection()
    'DisplayQRItemDetails_DigitalImage()
    %>
<!--===== TabList Container Div Close =============================================================-->
</div>
<!--===============================================================================================-->
  
   <% 
    Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
    Response.Write("<tr>")
    Response.Write("<td class='BorderPageTop XXSmall Italic' height='20'>&nbsp;</td>")
    Response.Write("<td class='BorderPageTop XXSmall Italic' align=right>")
    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
    Response.Write("<input type='submit' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' />")
    Response.Write("</td>")
    Response.Write("</tr>")
    Response.Write("</table>")
   %>
</asp:Content>


