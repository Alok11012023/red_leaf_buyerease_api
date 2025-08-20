<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="Flow.aspx.vb" Inherits="BuyerEaseBH.Flow" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
    <script type="text/javascript" language="javascript">
        function PickDate(Url) {
            if (IsBlank(GetValueByID('hdFromDate')) || IsBlank(GetValueByID('hdToDate'))) {
                alert('Please Select Period.');
                return;
            }
            var fromDate = new Date(GetValueByID('hdFromDate'));
            fromDate = fromDate.getDate() + '-' + (fromDate.getMonth() + 1) + '-' + fromDate.getFullYear();
            Url = Url.replace('__SDate__', fromDate);

            var endDate = new Date(GetValueByID('hdToDate'));
            endDate = endDate.getDate() + '-' + (endDate.getMonth() + 1) + '-' + endDate.getFullYear();
            Url = Url.replace('__EDate__',endDate);

            window.open(Url);
            jsC1Window_Hide('<%= sC1Win %>');
        }
    </script>
	<%
	    DisplayOption()
	%>
</asp:Content>
