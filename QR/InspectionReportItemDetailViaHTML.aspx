<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.InspectionReportItemDetailViaHTML" CodeFile="InspectionReportItemDetailViaHTML.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
<table cellpadding="1" cellspacing="0" width="100%" border="0">
	<tr class='GroupHead' style="height:22">
		<td  nowrap id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" colspan="5" class = "GroupHead"></td>
		<td noWrap align="right">
			<input type='button' id='btnbck' name='btnbck' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")%>' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:CloseME()'/>&nbsp;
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
    DisplayQRItemDetails_TestReport()
    DisplayQRParamDetails()
    DisplayQRFitnessDetails()
    DisplayQRItemDetails_ProductSpecification()
    DisplayQRItemDetails_MoreParameters()
    DisplayQRItemDetails_FabricInspection()
    DisplayQRItemDetails_DigitalImage()
    
    Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
    Response.Write("<tr>")
    Response.Write("<td class='BorderPageTop XXSmall Italic' width='100%' height='20'>&nbsp;</td>")
    Response.Write("</tr>")
    Response.Write("</table>")
%>

    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl1" runat="server" StartPosition="Manual" AllowMove="True"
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
         <ContentTemplate>
           <table  width="100%" cellspacing='0' cellpadding='1'  border='0'>
           <tr><td name='tblFindings' align='center' id='tblFindings' valign='top'></td></tr>        
          </table>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
</asp:Content>


