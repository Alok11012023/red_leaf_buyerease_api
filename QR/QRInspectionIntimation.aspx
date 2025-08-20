<%@ Page Language="VB" AutoEventWireup="false" CodeFile="QRInspectionIntimation.aspx.vb" Inherits="BuyerEaseBH.QRInspectionIntimation" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <base target ="_self" />
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload = "pLoad()" style="margin: 0 0 0 0">
    <form id="form1" runat="server">
    <div>
    <asp:ScriptManager ID = "smInspectionIntimation" runat ="server" ></asp:ScriptManager>
        <table cellpadding='1' cellspacing='0' width='100%' border='0'>
            <tr class='GroupHead' style= 'height:22'>
                <td nowrap colspan= '5' align='left'>&nbsp; <a id='Top' class='GroupHead'><%DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~23")%></a>&nbsp;</td><!--Send Intimation-->
                <td nowrap align='right'>
                    <input type='submit' id='btnSendIntimation' name='btnSendIntimation' runat = 'server' style = 'width:0px; height:0px; visibility:hidden' class = 'InputNoBorder' />
                   <%
                      Response.Write("<input type='button' id='btnbck' name='btnbck' value='"&DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")&"' class='InputTopButton BorderLeftWight' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")'/>")
                   %>
                </td>
            </tr>
        </table>
        <%            
            DisplayQRDetails()
        %>
        <table cellpadding='1' cellspacing='0' width='100%' border='0'>
            <tr id="trErrorMsg" runat="server"> 
                <td colspan= '6' class='BorderTopSilver'>
                    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                </td>
            </tr>
            <tr><td colspan= '6' class='GroupBorderTop FourPX'>&nbsp;</td></tr>
        </table>
    </div>
    </form>
</body>
</html>
