<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Login" CodeFile="Login.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrLogin" runat="server">
   <%--  <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />--%>
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" href="Styles.css" rel="stylesheet" type="text/css">
    <%--<link href="sysImages/Homeimages/buyereasestyle.css" rel="stylesheet" type="text/css" />--%>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
  <body onload="pload()" style="margin: 0 0 0 0">
  <div runat="server">
  <script language="javascript">

/*
	<%
		Response.Write("|" & Session("ErrorMessage") & "|")

        Dim blnHttps as Boolean
        If Instr(Request.Url.Host,".com") > 0 And CommonFxn.User.LoggedIn Then blnHttps = True
        blnHttps = False
	%>
*/
			function SetBody(jForm)
				{
					switch (jForm) {
						case 7:				// LogIN
							if (ValidateForm(0)) document.Form1.btnLogon.click();
							break;

						case 8:				// Mail me my Password
							if (ValidateForm(1)) document.Form1.btnGetPwd.click();
							break;

						case 45:				// How to Join
							window.location = "ProductInfo/HowToJoin.aspx";
							break;
						}
				}

		function ValidateForm(jCallFrom)
			{
				var strMessage='';
				if(jCallFrom==1)
						strMessage = "Please provide your user id (or your email address) in the designated area so that your login details can be sent to the email address that we have on file for you";
					else strMessage = "Please specify your user id in the designated area to login you in!";

				if(document.Form1.txtLogin != null)
					{
						if(IsBlank(document.Form1.txtLogin.value))
							{
								alert(strMessage);
								document.Form1.txtLogin.focus();
								return false;
							}
					}
				return true;
			}
		function pload()
			{
				if(<%=intOK%>==1)
				parent.parent.location='<%=Iif(blnHttps,"https://" & Request.Url.Host,"") & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DashboardNav.aspx?Page=11';

				if(document.Form1.txtLogin != null) document.Form1.txtLogin.focus();
			}		
	</script>
  </div>
    <form id="Form1" method="post" runat="server" onsubmit="return ValidateForm(0);">
		<table width='100%' border='0' cellpadding='5'>
			<%
				Dim strValue as String
				Response.Write("<tr>")

				'' -- If no Error, First Instance of the Page ------------------------
				If True Or Trim(CommonFxn.ErrObj.Message) = "" Then
					Response.Write("<td rowspan=3 align='left' valign='top'>")
						Response.Write(LoadAboutTheProduct())
					Response.Write("</td>")

					Response.Write("<td width='10' rowspan=3 align='right' valign='top' class='GroupBorderRight'>&nbsp;</td>")
				End If
				'' -------------------------------------------------------------------------
				
				Response.Write("<td align='center' valign='top'>")

			    If Not CommonFxn.User.LoggedIn Or (CommonFxn.ErrObj.id > 2000 And CommonFxn.ErrObj.id < 2100) Then
			        Response.Write("<table border='0' cellpadding='0' cellspacing='0' id='login'>")
			        Response.Write("<tr>")
			        Response.Write("<td width='30' class='GroupHead'><img src='sysImages/HomeImages/link-leftblue.gif' width='30' height='20' /></td>")
			        Response.Write("<td width='" & IIf(Trim(CommonFxn.ErrObj.Message) = "", 140, 240) & "' align='center' class='GroupHead' >Customer Login</td>")
			        Response.Write("<td width='30' align='right'><img src='sysImages/HomeImages/link-rightblue.gif' width='30' height='20' /></td>")
			        Response.Write("</tr>")
			        Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")

			        '' -- Show Error Message - if Payment is outstanding -----------------------
			        If CommonFxn.ErrObj.id = 104 And Trim(CommonFxn.PErrorMessage) <> "" Then
			            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td align=Left class='ErrorMessage'><div align='justify'>" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "<br />")) & "</div></td>")
			            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

			        '' -- Show Error Message - Normally if Login Failed ------------------------
			        ElseIf Trim(CommonFxn.ErrObj.Message) <> "" Then

			            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.Message) & "</td>")
			            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

			            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td class='NormalJutify'>")
			            Response.Write("If you are a registered user, please login to use BuyerEase. ")
			            Response.Write("If you have not yet registered, you are requested to contact System Administrator.")
			            'Response.Write("<A class='AncHomePage' href='javascript:SetBody(45)'>clicking here.</A>")
			            Response.Write("</td>")
			            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
			            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")
			        End If
			        '' -------------------------------------------------------------------------

			        Response.Write("<tr>")
			        Response.Write("<td colspan='3' class='GroupBorderRight GroupBorderLeft Groupborderbottom'>")
			        Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='3'>")

			        Response.Write("<tr>")
			        Response.Write("<td align='Right' class='questions'>&nbsp;User ID</td>")
			        Response.Write("<td align='left'>")
			        Response.Write("<input id='txtLogin' name='txtLogin' type='text' class='InputText' style='width: 110px' maxlength=50 value='" & strLoginID & "'>&nbsp;")
			        Response.Write("</td>")
			        Response.Write("</tr>")
			        Response.Write("<tr>")
			        Response.Write("<td align='Right' class='questions'>&nbsp;Password</td>")
			        Response.Write("<td align='left'>")
			        Response.Write("<input id='txtPassword' name='txtPassword' type='password' class='InputText' style='width: 110px' maxlength=50>&nbsp;")
			        Response.Write("</td>")
			        Response.Write("</tr>")
			        Response.Write("<tr>")
			        Response.Write("<td align='left'>&nbsp;</td>")
			        Response.Write("<td align='Left'>")
											   
			        Response.Write("<INPUT name='btnLogMeIn' id='btnLogMeIn' class='InputButtonBorder XXSmall' type='button' value='Login' accessKey='L' style='width:45px' onclick='SetBody(7)'>")
			        If Trim(CommonFxn.ErrObj.Message) = "" Then
			           ' Response.Write("&nbsp;<INPUT name='btnJoinNow' id='btnJoinNow' class='InputButtonBorder XXSmall' type='button' value='Join Now' style='width:60px' onclick='SetBody(45)'>")
			        Else
			            Response.Write("&nbsp;<INPUT name='btnGetMePwd' id='btnGetMePwd' class='InputButtonBorder XXSmall' type='button' value='Password' style='width:60px' onclick='SetBody(8)'>")
			        End If
			        Response.Write("</td>")
			        Response.Write("</tr>")
			        Response.Write("</table>")
			        Response.Write("</td>")
			        Response.Write("</tr>")

			        '' -- Talk About Forgotten Password ----------------------------------------
			        If Trim(CommonFxn.ErrObj.Message) <> "" Then
			            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft'>&nbsp;</td></tr>")

			            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td align='Left' class='AncHomePage'>Forgotten Password</A></td>")
			            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

			            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td class='NormalJutify'>")
			            Response.Write("If you have forgotten your password, please provide ")
			            Response.Write("your user id (or your email address) in the area above ")
			            Response.Write("designated as <strong>User ID</strong> and click the box marked as <strong>Password</strong>.<BR>")
			            Response.Write("We shall send your login details to the email address that we have on file for you.")
			            Response.Write("</td>")
			            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

			            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom FourPX'>&nbsp;</td></tr>")
			        End If
			        '' -------------------------------------------------------------------------
			        Response.Write("</table>")
			    End If
			    Response.Write("<br />")
					
					
			    Response.Write("</td>")

			    If False And Trim(CommonFxn.ErrObj.Message) <> "" Then  ' Why Signup
			        Response.Write("<td width='10' align='right' valign='top' class='GroupBorderRight'>&nbsp;</td>")
			        Response.Write("<td align='left' valign='top' class='questions'>")
			        Response.Write("<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>")

			        Response.Write("<tr height='20'>")
			        Response.Write("<td colspan='3' align='left' valign='middle' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Why Register?</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td width='1%' class='BorderBlackLeft'>&nbsp;</td>")
			        Response.Write("<td align='left' valign='middle' class='NormalJutify'>")
			        Response.Write("<P>Registering is easy, simple, & quick. You go through the express lane ")
			        Response.Write("while shopping, procuring, or servicing, even if the other part ")
			        Response.Write("(your vendor or buyer) is on the other side of the globe</P>")
					
			        Response.Write("<P>You can create & share your product catalogue, manage product-line ")
			        Response.Write("development, and track your purchase orders from order to shipment.")
			        Response.Write("You can have the exception reported at its own and have the important ")
			        Response.Write("details & information available - <i>anytime, anywhere</i>")
			        Response.Write("You get your own personal corner at the site where you can run ")
			        Response.Write("your business in an effective, efficient, and secure way, ")
			        Response.Write("with the latest cyber crayons, such as:</P>")
			        Response.Write("</td>")
			        Response.Write("<td width='1%' class='BorderBlackRight'>&nbsp;</td>")
			        Response.Write("<tr>")
					
			        Response.Write("<tr>")
			        Response.Write("<td colspan=3 class='BorderBlackLeft BorderBlackRight FourPX'>&nbsp;</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td width='1%' class='BorderBlackLeft'>&nbsp;</td>")
			        Response.Write("<td align='left' valign='middle' class='NormalJutify'>")
			        Response.Write("<UL>")
			        Response.Write("<LI>Style Library</LI>")
			        Response.Write("<LI>Sample Tracking</LI>")
			        Response.Write("<LI>PO Tracking</LI>")
			        Response.Write("<LI>Purchase Order</LI>")
			        Response.Write("<LI>Statistics</LI>")
			        Response.Write("<LI>Exception Reporting</LI>")
			        Response.Write("<LI>File Cabinet</LI>")
			        Response.Write("<LI>News & Events</LI>")
			        Response.Write("<LI>Private Message Board</LI></UL>")
			        Response.Write("</td>")
			        Response.Write("<td width='1%' class='BorderBlackRight'>&nbsp;</td>")
			        Response.Write("<tr>")

			        Response.Write("<tr>")
			        Response.Write("<td width='1%' class='BorderBlackLeft'>&nbsp;</td>")
			        Response.Write("<td align='left' valign='middle' class='NormalJutify'>")
			        Response.Write("<P>Oh, did we mention that trying these features (and more) are free?</P>")
			        Response.Write("If you have not yet registered, please do so by ")
			        Response.Write("<A class='AncHomePage' href='javascript:SetBody(45)'>clicking here.</A></P>")
			        Response.Write("</td>")
			        Response.Write("<td width='1%' class='BorderBlackRight'>&nbsp;</td>")
			        Response.Write("<tr>")

			        Response.Write("<tr>")
			        Response.Write("<td colspan=3 class='BorderBlackBottom BorderBlackLeft BorderBlackRight FourPX'>&nbsp;</td>")
			        Response.Write("</tr>")

			        Response.Write("</TABLE>")
			        Response.Write("</td>")
			    End If
			    Response.Write("</tr>")

			    If Trim(CommonFxn.ErrObj.Message) = "" Then
			        Response.Write("<tr>")
			        Response.Write("<td align='center'>")
			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\HomeImages\MenuImage2.gif"
			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
			         "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
			         "&Width=200&Height=71"
			        Response.Write("<img src='" & strValue & "' hspace='0' vspace='0'>")
			        Response.Write("<br />")
			        Response.Write("</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td height='165' align='center'>")
			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\HomeImages\MenuImage3.gif"
			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
			         "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
			         "&Width=200&Height=150"
			        Response.Write("<img src='" & strValue & "' hspace='0' vspace='0'>")
			        Response.Write("</td>")
			        Response.Write("</tr>")
			    End If

				%>
			
		</table>
		<INPUT name="btnLogon" id="btnLogon" runat="server" type="submit" value="" style="width:0px; height:0px">
		<INPUT name="btnGetPwd" id="btnGetPwd" runat="server" type="button" value="" style="width:0px; height:0px">
    </form>
  </body>
</html>
