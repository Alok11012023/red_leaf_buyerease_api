<%@ Page Title="" Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="CommentNav.aspx.vb" Inherits="BuyerEaseBH.CommentNav" %>
<asp:Content ID="Content1" ContentPlaceHolderID="MainContent" Runat="Server">
     <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
            <%
			    DisplayCommentHeader()
                DisplayCommentTable()
			%>
            <input type="hidden" name="hdPageNo" id="hdPageNo" />
			<div style="display: none ">
			    <input id="txtSearch" class="InputText" style="WIDTH: 0px; HEIGHT: 0px" type="text" name="txtSearch" runat="server" />
			    <input id="txtFilter" class="InputText" style="WIDTH: 0px; HEIGHT: 0px" type="text" name="txtFilter" runat="server" />
                <input type='button' runat='server' id='btnSearchGo' name='btnSearchGo' value='Search' style='width: 0px;height: 0px' />
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px' />
            </div>
</asp:Content>

