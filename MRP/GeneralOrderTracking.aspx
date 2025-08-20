<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GeneralOrderTracking" CodeFile="GeneralOrderTracking.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">
    
    </script>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;General Order Tracking&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>               
            </td>
        </tr>
        <tr style="height:24px;">
            <td nowrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
            </td>
            <td nowrap colspan='2' width='66%' align='left'>              
                &nbsp;
            </td>
            <td nowrap width='12%' align='right'>
                
                &nbsp;
            </td>
        </tr>
    </table>
    <%
        FillGrid()
    %>
    </form>
</body>
</html>
