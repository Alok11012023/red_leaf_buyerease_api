<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionEntryDefectPoints" CodeFile="InspectionEntryDefectPoints.aspx.vb" %>

<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
			<%
			    DisplayQRItemHeader()
            %>
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
                <tr><td colspan="6" class='FourPX'>&nbsp;</td></tr>
                <tr>
                    <td align="left" colspan="4" valign="top">
                        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                    </td>
                    <td colspan="2" align="right" nowrap valign="top" class="BorderRight BorderBottom Questions Bold">&nbsp;
	                    <input type="submit" id="btnUpdate" name="btnUpdate" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
                    </td>
                </tr>
			</table>

            <%
                DisplayDefectList()
            %>

   	        <table cellpadding="0" cellspacing="0" width="100%" border="0">
		        <tr>
			        <td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
                     <td class="BorderPageBottom silver XXSmall Italic" align="right">
				        <%Response.Write("All dates are in dd-MMM-yyyy Format&nbsp;</font> ")%>
			        </td>
		        </tr>
	        </table>	
			    
        </form>
	</body>
</html>
