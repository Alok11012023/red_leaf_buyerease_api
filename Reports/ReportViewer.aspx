<%@ Page Language="vb" MasterPageFile="~/Project.master"  AutoEventWireup="false" UICulture="en-US" Inherits="BuyerEaseBH.ReportViewerPage" CodeFile="ReportViewer.aspx.vb" %>

<%@ Register Assembly="Microsoft.ReportViewer.WebForms, Version=10.0.0.0, Culture=neutral, PublicKeyToken=B03F5F7F11D50A3A"
    Namespace="Microsoft.Reporting.WebForms" TagPrefix="rsweb" %>

<%@ Register TagPrefix="cr" Namespace="CrystalDecisions.Web" Assembly="CrystalDecisions.Web, Version=10.2.3600.0, Culture=neutral, PublicKeyToken=692fbea5521e1304" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">

		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
	
		<table border="0" cellpadding="0" cellspacing="0" width="100%" >
		    <tr>
            <td ></td> 
		        <td style="width:1%;" nowrap>
			        <CR:CRYSTALREPORTVIEWER id="CrystalReportViewer1" runat="server" Width="350px" Height="50px" DisplayGroupTree="False"></CR:CRYSTALREPORTVIEWER>
                    <rsweb:ReportViewer ID="ReportViewer1" Height="640" Width="900" runat="server" >
                    </rsweb:ReportViewer>
		        </td>
                <td ></td>
		    </tr>
		</table>
</asp:Content>