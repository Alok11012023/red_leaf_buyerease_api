<%@ Control Language="VB" AutoEventWireup="false" ClassName = "HTMLReportNew" CodeFile="HTMLReportNew.ascx.vb" Inherits="BuyerEaseBH.UserControl_HTMLReportNew" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Expander" TagPrefix="c1" %>


<table width=100%>
    <tr>
        <td align=center>
            <asp:Table runat=server ID="tblReport">
            
            </asp:Table>

        </td>
    </tr>

</table>
 <asp:ImageButton runat="server" ID="btnRefresh" Visible="false" ToolTip="Refresh"  OnClick="Refresh_Click" />



        