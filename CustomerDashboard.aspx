<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master"
    Inherits="BuyerEaseBH.CustomerDashboard" CodeFile="CustomerDashboard.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>

<asp:Content ID="CONTENT" runat="server" ContentPlaceHolderID="MainContent">
  <script type="text/javascript" language ="javascript">

      function descrip(desc) {
          //document.getElementById(desc).style.display = 'inline';
      }
      function descrip1(desc1) {
          // document.getElementById(desc1).style.display='none';
      }      
  </script>

  <script src="JQuery/CommonJQuery.js" type="text/javascript"></script>
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta name="GENERATOR" content="Microsoft Visual Studio .NET 7.1" />
		<meta name="CODE_LANGUAGE" content="Visual Basic .NET 7.1" />
		<meta name="vs_defaultClientScript" content="JavaScript" />
		<meta name="vs_targetSchema" content="http://schemas.microsoft.com/intellisense/ie5" />
    
            <%
			    ' ===== Top Band ===============================================
                Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                
                If CommonFxn.User.DashboardView > 0 And Val(CommonFxn.SystemValues.Item("Version")) > 2 Then
                    
                    'Header Part
                    FrontObject.GetHeaderSelection("MyDashboard", False, "MyDashboard")
                    
                    'Header News
                    FrontObject.GetHeaderNewsSelection("MyDashboard", True, "Dashboard")
                    
                    'Center DashBoard
                    GetModularDashboard()
                    
                    ' ===== Footer =================================================
                    FrontObject.GetFooterSelection("MyDashboard", dtFormConfig.Select("IsApplicable > 0").Length > 0, dtFormConfig.Select("ShowNoShow=0 And IsApplicable > 0").Length > 0, dtFormConfig.Select("Substring(ContentID,1,2) = 'CS' And IsApplicable > 0").Length > 1)
                    ' ==============================================================
                    Response.Write("</table>")
                Else 'Advance View Start========= By Deepak
                    ' ----- Header -------------------------------------------------
                    FrontObject.GetHeaderLayout(3, False, "MyDashboard")
                    ' --------------------------------------------------------------

                    ' ----- Menu ---------------------------------------------------
                    Response.Write("<tr class='silver' style='height:18px'>")
                    If CommonFxn.User.LoggedIn Then
                        Response.Write("<td nowrap align='left' valign='middle' style='width:70%'>")
				          
                        %>
                        <div style="Display:none;">
                        <cc1:C1Menu ID="C1MainMenu"  runat="server" 
                        WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false" CollapseAnimation="Fold" 
                        ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                        </div>
					    <%
                         Response.Write("</td>")
				    End If
				    FrontObject.GetHeaderNews()
				Response.Write("</tr>")
					    ' --------------------------------------------------------------
					    
                Response.Write("</table>")
			    ' ==============================================================

    					    ' ===== Center Spread ==========================================
    					    DisplayCenterSpread()
    					    ' ==============================================================

    					    ' ===== Footer =================================================
    					    FrontObject.GetFooterLayout(0, dtFormConfig.Select("IsApplicable > 0").Length > 0, dtFormConfig.Select("ShowNoShow=0 And IsApplicable > 0").Length > 0, dtFormConfig.Select("Substring(ContentID,1,2) = 'CS' And IsApplicable > 0").Length > 1)
					    ' ==============================================================
					    End If 
    					    Response.Write("<input type='button' name='btnReLoadCS' id='btnReLoadCS' value='Re-Load CS' onclick='ReLoadCS()' style='height:0; width:0; visibility:hidden' />")
    					    Response.Write("<input type='hidden' name='hdReLoadCSParam' id='hdReLoadCSParam' value='' />")
            %>
	<input type='button' name="ancLogout" id="ancLogout" value='Logout' runat="server" class="AncHomePage" style="height:0; width:0; visibility:hidden" />

    <script type="text/javascript" language="javascript">
        function AdjustModules() {
            var div = GetObjectByID('Nav');
            var boxInRow = parseInt((div.offsetWidth - ((div.offsetWidth * 8) / 100)) / div.firstChild.firstChild.offsetWidth);
            var iBoxCount = parseInt('<%=iBoxCount%>');
            var extraBox = iBoxCount % boxInRow;
            for (var i = 0; i < (boxInRow - extraBox); i++) {
                div.innerHTML = div.innerHTML + '<div><div class="ModulerDashboardTD1"><div class="ModulerDBTD1Img"><img src="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) %>/sysimages/blank1.png" height="60px" width="60px"></div><div class="ModulerDBTD1Txt"><span></span></div><div class="clear"></div></div></div>';
            }
        }
        //        AdjustModules();
    </script>
</asp:Content>