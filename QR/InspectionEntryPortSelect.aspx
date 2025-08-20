<%@ Page Language="VB" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionEntryPortSelect" CodeFile="InspectionEntryPortSelect.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrInspectionEntryPortSelect" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
</head>
    <body onload='pload()' style="margin: 0 0 0 0">   
		<form id="Form1" method="post" runat="server">   
            <%
                DisplayContents()
            %>
    </form>
</body>
</html>
