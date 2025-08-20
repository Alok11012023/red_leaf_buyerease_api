<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="dttohtml.aspx.vb" Inherits="BuyerEaseBH.dttohtml" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <meta content="JavaScript" name="vs_defaultClientScript" />        
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <script src="../Scripts/TnAValidations.js" type="text/javascript"></script>
       
        <%If intReportMode <= 5 And InStr("__212__218__", strRepoID) < 1 Then%>
            <%If blnHeaderFreeze Then%>
                <table cellspacing='0' cellpadding='1' border='0' style="position: fixed; top: 0px; left: 0px; z-index: 1000;" width='100%'>
            <%else%>
                <table cellspacing='0' cellpadding='1' border='0' width='100%'>
            <%End If  %>
             <%If intViewType < 1 Then%>   
                <tr class='GroupHead SmallCaps' style="height: 22px" >
                    <td valign='middle' align='left' nowrap style="width:60%;">&nbsp;<%=strReportName%>&nbsp;</td> 
                    <td valign='bottom' align='right' nowrap >
                    <cc1:C1Menu ID="MainMenu" runat="server" WindowCollisionDetection="true" 
                            ExpandDelay="500" CollapseDelay="400" 
                                 ClickToOpen="false"  CollapseAnimation="Fold" 
                            ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                  VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
                       
                    </td>
                     
                </tr>
	            <%End If%>
	            <%If strRepoID = "MIS082" Then 'Or strRepoID = "MIS083" Then%>
                    <tr>
                        <td colspan="2" align="right" class="Question XXSmall BOLD">Further Selection&nbsp;
                            <% 
                                Response.Write("&nbsp;" & FillFurtherSelection(strValue, "silver", "onchange='SeleCboChange()'") & " ")
	                        %>    
                            <input class='InputButtonBorder XXSmall' type='button' value='Go' name='btnGo' id='btnGo' runat='server' />
   	                    </td>
                   </tr> 
                   <tr><td colspan="2" align="right" class="question XXSmall BOLD">Upto 3 Levels&nbsp;</td></tr>                      
	            <%End If%>
            </table>
            
                <%	   
                    If strRepoID = "MIS082" Or strRepoID = "MIS083" Then
                        FormatOrderDrillDownReport(intReportMode)
                        'FormatSummaryReport(intReportMode)
                    Else
                        FormatReport(0)
                    End If
                %>
            
            
        <%End If%>
		    <%
		        If Trim(strEmailError) <> "" Then
		            Response.Write("<div align='center' class='ErrorMessage'><br /><br /><br />" & strEmailError & "</div>")
		        End If
                Response.Write("<input type='button' id='btnDrillDown_OnSelected' name='btnDrillDown_OnSelected' onclick='DrillDown_OnSelected()' style='display:none' />")
		        Response.Write("<input type='hidden' id='hdDrillDown_SelectedID' name='hdDrillDown_SelectedID' />")
			%>
			<input type="hidden" id="hdSel" name="hdSel" />
</asp:Content>
