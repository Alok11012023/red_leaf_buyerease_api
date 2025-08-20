<%@ Page Language="VB" AutoEventWireup="false" CodeFile="TimeZones.aspx.vb" Inherits="Helps_TimeZones" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrTimeZones" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body>
    <form id="form1" runat="server">
    <div>
        <table>
            <tr>
                <td><asp:DropDownList ID="ddlTimeZone1" runat=server></asp:DropDownList></td>
            </tr>
            <tr>
                <td><asp:DropDownList ID="DropDownList2" runat=server></asp:DropDownList></td>
            </tr>
            <tr>
                <td><asp:DropDownList ID="DropDownList3" runat=server></asp:DropDownList></td>
            </tr>
        
        <tr>
                <td><button id="btnSave" runat=server></button></td>
            </tr>
        </table>
            
                       
    </div>
    </form>
</body>
</html>
