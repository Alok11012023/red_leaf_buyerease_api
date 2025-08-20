<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="RestoreContent.aspx.vb" Inherits="BuyerEaseBH.RestoreContent" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
            <%
                DisplayContents()
            %>
 </asp:Content>

