<%@ Page Language="VB" AutoEventWireup="false" Inherits="BuyerEaseBH.POAddSelectPOType" CodeFile="POAddSelectPOType.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
    <form id="Form1" method="post" runat="server">   
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
		<table cellspacing ='0' cellpadding='0' width='100%' border='0'>
		    <%
		        DisplayPOTypes()
		    %>
            <% Response.Write("<tr><td colspan='6'><br><br><br><br></td></tr>") : FrontObject.GetPageFooter("POAddSelectPOType", False, True, 5, 1, "", "")%>
		</table>
    </form>
</body>
</html>
