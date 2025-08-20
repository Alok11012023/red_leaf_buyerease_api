<%@ Page Language="VB" AutoEventWireup="false" Inherits="BuyerEaseBH.SelectFCR" CodeFile="SelectFCR.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="pageHeader" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
    <body style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">   
		<table cellspacing ='0' cellpadding='0' width='100%' border='0'>
		    <%
		        Response.Write("<tr class='GroupHead' style='height:22'><td colspan='3'>&nbsp;Set FCR Date</td></tr>")
		        Response.Write("<tr class='silver' style='height:20'>")
		        Response.Write("<td colspan='2' class='questext Bold XXSmall'>&nbsp;Select FCR Date from</td>")
		        Response.Write("<td colspan='1' class='questext Bold XXSmall'>&nbsp;Populate FCR Date to</td>")
		        Response.Write("</tr>")
		        Response.Write("<tr>")
		        Response.Write("<td align='left' colspan='2' class='BorderBottom BorderRight questext XSmall' valign='top'>")
		        
		        strRadioList = "AWB / BL Date~1|Goods Receiving~2|Sail-out Date~3|Document Receiving~4|In-store Date~5|Invoice Date~6"
		        Response.Write(FrontObject.BuildHTMLRadioList(strRadioList, "FCRDt", "1", , , , False))
		        
		        Response.Write("&nbsp;</td>")
		        Response.Write("<td colspan='1' class='BorderBottom BorderRight questext XSmall' valign='top'>")
		        
		        strRadioList = "Invoice having blank FCR Dates~1|All Invoices~2"
		        Response.Write(FrontObject.BuildHTMLRadioList(strRadioList, "Type", "1", , , , False))
		        
		        Response.Write("</td>")
		        Response.Write("</tr>")
		        Response.Write("<tr style='height:20'>")
		        Response.Write("<td colspan='3' class='questext Bold XXSmall' align='center'>")
		        Response.Write("<input id='btnSubmit' name='btnSubmit' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Select' onclick='javascript:SetFCRDate()' />")
		        Response.Write("<input id='btnClose' name='btnClose' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Close' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') />")
		        Response.Write("</td>")
		        Response.Write("</tr>")

		    %>

		</table>
    </form>
</body>
</html>
