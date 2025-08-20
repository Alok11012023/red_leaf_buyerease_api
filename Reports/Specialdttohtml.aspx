<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="Specialdttohtml.aspx.vb" Inherits="BuyerEaseBH.Specialdttohtml" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <meta content="JavaScript" name="vs_defaultClientScript" />
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <% If intViewType < 1 Then%>
            <%If blnHeaderFreeze Then%>
                <table id='tblReportHdr' name='tblReportHdr' cellspacing='0' cellpadding='1' border='0' width='100%' style="position:fixed; top: 0px; left: 0px; z-index: 1000; background-color:White;">
                <%Else  %>
                <table id='tblReportHdr' name='tblReportHdr' cellspacing='0' cellpadding='1' border='0' width='100%'>
            <%End If  %>

            <%  FrontObject.GetPageHeader("NOMENU", False, False, 2, 1, "", "")%>
                <tr class='GroupHead SmallCaps' style="height: 22px;width:100%; ">
                    <td valign='center' align='left' nowrap style="width:34%;">&nbsp;
                    <%=strTitle%>&nbsp;</td>
                     <td valign='bottom' align='left' nowrap style="width:24%;">&nbsp;
                   &nbsp;</td>
                    <td valign='bottom' align='right' nowrap >
                    <%
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~75")) = 0 AndAlso _
                            InStr("_MIS084_MIS084A_MIS084B_MIS084C_MIS084D_MISQVSPO_MIS024C_MIS025C_MIS026C_MIS089_MIS088_", "_" & Trim(strRepoID) & "_") > 0 Then
                            Response.Write("<input type='checkBox' value='1' id='chkIncludeGraph' checked name='chkIncludeGraph' />")
                            Response.Write("<span>&nbsp;Export with Graph</span>&nbsp;&nbsp;")
                        End If
                        %>
                        <div style=" text-align:right; width:auto; display: inline-block;">
                    <cc1:C1Menu ID="MainMenu" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                         ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                         VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  /></div>
                    </td>
                </tr>
                <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
            </table>
            <% End If  %>
		    <%
		        If intReportMode = 0 Then
		            If blnHeaderFreeze Then
		                MISReportFxn.PutValue(intReportMode, "<div id='dvTableWrapper' style='margin-top: 119px; background-color: white; z-index: 999;'>")
		            End If
		            MISReportFxn.GenerateReport(blnFilterApplicable)
		            If blnHeaderFreeze Then
		                MISReportFxn.PutValue(intReportMode, "</div>")
		            End If
		        End If
		        Response.Write("<input type='button' id='btnDrillDown_OnSelected' name='btnDrillDown_OnSelected' onclick='DrillDown_OnSelected()' style='display:none' />")
		        Response.Write("<input type='hidden' id='hdDrillDown_SelectedID' name='hdDrillDown_SelectedID' />")
		    %>		
              <%  FrontObject.GetPageFooter("VPOENTRY", False, True, 5, 1, "", "")%>	  
</asp:Content>