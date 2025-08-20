<%@ Page Language="VB" MasterPageFile ="~/Project.master" AutoEventWireup="false" Inherits="BuyerEaseBH.ReportLegendsAndFormula" CodeFile="ReportLegendsAndFormula.aspx.vb" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <%
            Formula()
        %>
</asp:Content>

