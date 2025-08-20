<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AdditionalDashboard" CodeFile="AdditionalDashboard.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPONav" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smAddDashboard" runat="server"></asp:ScriptManager>
    <% DisplayDashboard()%>
   
    <!---------------------------------------------------------->
    </form>
</body>
</html>
