<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Disclaimer" CodeFile="Disclaimer.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
<body>
	<form id="Form1" name="contact" method="post" runat="server">
		<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0' class="Border silver">

			<!------ Disclaimer Header --------------------------------------->
            <tr><td colspan="4" class="NinePX">&nbsp;</td></tr>
            <tr>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
                <td nowrap align="center" colspan="2" class="GroupHead" height="22">Disclaimer&nbsp;</td>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
            </tr>
            <tr><td colspan="4" class="FourPX">&nbsp;</td></tr>
            <!--------------------------------------------------------------->

            <!------ Disclaimer Text ---------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">                
                    <asp:Literal ID="DisclaimerText" runat="server"></asp:Literal>
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <!------ GAP ---------------------------------------------------->
            <tr><td colspan="4" class="NinePX">&nbsp;</td></tr>
            <!--------------------------------------------------------------->

        </table>
    </form>
  </body>
</html>
