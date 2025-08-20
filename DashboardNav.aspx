<%@ Page Language="vb" MasterPageFile="~/Project.master" AutoEventWireup="false" Inherits="BuyerEaseBH.DashboardNav" CodeFile="DashboardNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<asp:Content ID="cont" runat="server" ContentPlaceHolderID="MainContent">
<script src="JQuery/CommonJQuery.js" type="text/javascript"></script>
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
		<META http-equiv="Content-Type" content="text/html; charset=iso-8859-1">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
			<table width="100%" border="0" cellpadding="0" cellspacing="0">
				<!-- =================== HEADER =================================== -->
				<%
				    ' ----- Header -------------------------------------------------
				    If CommonFxn.User.DashboardView = 0 Then
				        FrontObject.GetHeaderLayout(3, True, "DashboardNav")
				    Else
				        If strLinkID = "150" Then
				            FrontObject.GetHeaderSelection("DashboardNav", False, "DashboardNav", sPageKeyID:=strLinkID, blnTime:=False, blnTopLeftMenu:=False, blnTopRightMenu:=False)
				        Else
				            FrontObject.GetHeaderSelection("DashboardNav", True, "DashboardNav", sPageKeyID:=strLinkID)
				            If CommonFxn.User.LoggedIn Then FrontObject.GetHeaderNewsSelection("DashboardNav", False, "")
				        End If
				       
				    End If
				' --------------------------------------------------------------

				    ' ----- Menu ---------------------------------------------------                
				    If CommonFxn.User.LoggedIn And CommonFxn.User.DashboardView = 0 Then
				        Response.Write("<tr class='silver' style='height:18px'>")
				        Response.Write("<td nowrap align='left' valign='middle' style='width:70%'>")
				          
                        %>
                        <cc1:C1Menu ID="C1MainMenu" runat="server" 
            WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false" CollapseAnimation="Fold" 
            ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
					    <%
					        Response.Write("</td>")
					        FrontObject.GetHeaderNews()
					        Response.Write("</tr>")
				    End If
				    
				' --------------------------------------------------------------

				' ----- Body ---------------------------------------------------
				Response.Write("<tr>")
					Response.Write("<td colspan='3' align='center' valign='middle' style='BORDER-TOP: white 1px solid'>")
					    Response.Write("<iframe id='ifrBody' name='ifrBody' frameborder='0' width='100%' height='100%' src='sysImages/blank.gif'>")
						Response.Write("</iframe>")
					Response.Write("</td>")
				Response.Write("</tr>")
				' --------------------------------------------------------------

				' ----- Footer -------------------------------------------------
					    If CommonFxn.User.DashboardView = 0 Then
					        ' FrontObject.GetFooterLayout(3)
					    Else
					        ' FrontObject.GetFooterSelection("DashboardNav", DashBoardViewVisibility:=False)
					    End If
				' --------------------------------------------------------------
				%>
			</table>
	<input type='button' name="ancLogout" id="ancLogout" value='Logout' runat="server" class="AncHomePage" style="height:0; width:0; visibility:hidden" />
    <input type='button' name="ancLogoutBuyer" id="ancLogoutBuyer" value='Logout' runat="server" class="AncHomePage" style="height:0; width:0; visibility:hidden" />
<script language="javascript" type="text/javascript">
    //onload='javascript:resizeIframe(this);'
    function resizeIframe(obj) {
        obj.style.height = obj.contentWindow.document.body.scrollHeight + 'px';
    }
    </script>


<script type="text/javascript">
    $(document).ready(function () {
        $('a.login-window').click(function () {

            // Getting the variable's value from a link 
            var loginBox = $(this).attr('href');

            //Fade in the Popup and add close button
            $(loginBox).fadeIn(300);

            //Set the center alignment padding + border
            var popMargTop = ($(loginBox).height() + 24) / 2;
            var popMargLeft = ($(loginBox).width() + 24) / 2;

            $(loginBox).css({
                'margin-top': -popMargTop,
                'margin-left': -popMargLeft
            });

            // Add the mask to body
            $('body').append('<div id="BuyerMask"></div>');
            $('#BuyerMask').fadeIn(300);

            return false;
        });

        // When clicking on the button close or the mask layer the popup closed
        $('a.close, #BuyerMask').live('click', function () {
            $('#BuyerMask , .login-popup').fadeOut(300, function () {
                $('#BuyerMask').remove();
            });
            return false;
        });
    });
</script>
 </asp:Content>