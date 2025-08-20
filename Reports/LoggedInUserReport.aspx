<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.LoggedInUserReport" CodeFile="LoggedInUserReport.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrLoggedInUser" runat="server" >   
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />     
    	<link runat="server" id="cssLink" rel="stylesheet" type="text/css" /> 
</head>
		<body style="margin: 0 0 0 0">
        <form id="Form1" method="post" runat="server">        
	    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
		    <tr class="GroupHead" height="24">
            <td colspan='2'>&nbsp;Logged-In User Report</td>
            <td nowrap align="right" colspan='2'>
			    <input type="button" id="btnExit" name="btnExit" value="Exit" class="InputTopButton" style="width: 60px; height: 22px" runat="server" onclick="CloseME()" />&nbsp;
		    </td>	
		    </tr>
		    </table>           		
            <%
                   Response.Write(strValue)
                %>
		</form>
	</body>
</html>
