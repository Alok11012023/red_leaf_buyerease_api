<%@ Page Language="VB" MasterPageFile ="~/Project.master" AutoEventWireup="false" Inherits="BuyerEaseBH.FormConfigAttentions" CodeFile="FormConfigAttentions.aspx.vb" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <%
            DisplayContents()
        %> 
        <input id="btnRefresh" name="blnRefresh" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="button" value="" runat="server"  />
</asp:Content>
