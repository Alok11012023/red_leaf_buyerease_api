<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigMore" CodeFile="SystemConfigMore.aspx.vb" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat ="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css"/>
	</head>
	<body onload="pLoad()"  style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
		    <%
                DisplayContents()
            %>
            <input type="submit" name="btnSave" id="btnSave" runat="server" class="" style="WIDTH: 0px; HEIGHT: 0px; visibility: hidden;" />
            <input type="hidden" name="hdSubmitType" id="hdSubmitType" runat="server" value = '0' />
		</form>

	</body>
</html>
