<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigGenericText" CodeFile="SystemConfigGenericText.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server" >
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmFeedBack" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
      <% DisplayTable() %>

        <input id="btnUpdate" name="btnUpdate" type="submit" value="Save" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px;visibility:hidden  " runat="server" />
        <input type="hidden" name="hdSystemConfigGenericText_Save" id="hdSystemConfigGenericText_Save"/> 

		</form>
	</body>
</html>
