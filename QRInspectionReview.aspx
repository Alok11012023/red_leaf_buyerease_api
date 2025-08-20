<%@ Page Language="VB" AutoEventWireup="false" CodeFile="QRInspectionReview.aspx.vb" Inherits="BuyerEaseBH.QRInspectionReview" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQRInspectionReview" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <form id="form1" runat="server" > 
      <table cellpadding='1' cellspacing='0' width='100%' border='0'>
	    <tr class='GroupHead' style ="height:22">
            <td nowrap colspan= '5' align='left'>&nbsp; <a id='A1' class='GroupHead'><%DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage , "51~641")%></a>&nbsp;</td>
		    <td nowrap align='right'>
                <input type = "hidden" id="hdQRHdrID" name="hdQRHdrID" value="<%=strQRHdrID%>" />
                <input type = "hidden" id="hdVendorEmailID" name="hdVendorEmailID" value="<%=strVendorEmailID%>" />
                <input type="submit" id="btnSaveVendorAcceptance" name="btnSaveVendorAcceptance" runat="server" value="" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                <input type="button" id="btnbck" name="btnbck" value='<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99") %>' class="InputTopButton BorderLeftWight" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
            </td>
	    </tr>
         <%If lblErrorMsg.Visible Then%>
            <tr> 
                <td colspan= '6'>
                    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                </td>
            </tr>
            <%End If %>
        </table>
        <%
            DisplayQRDetails()
        %>
        <div style="margin:0px; position:absolute; width:99%; height:350px; overflow:auto;">
            <iframe id='IFR_Attachment' name='IFR_Attachment' scrolling = "auto" style = " margin:0px; width:100%; height:100%;">
			</iframe>
        </div>
    </form>
</body>
</html>
