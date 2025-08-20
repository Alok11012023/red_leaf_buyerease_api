<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.BuyerEaseContents" CodeFile="BuyerEaseContents.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrbuyereasecontents" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
			<%--	<link href="sysImages/Homeimages/buyereasestyle.css" rel="stylesheet" type="text/css" />--%>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()"  style="margin-left:5; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">

	function SetBody(jForm)
		{
			switch (jForm) {
				case 20:				// About BuyerEase
					window.open("http://www.BuyerEase.com");
					break;
				case 41:				// Business Proposition
				case 71:				// Disclaimer
				case 72:				// Security Poicies
				case 73:				// Licene To Use
					document.all.ifrBody.src = "StaticPage.aspx?PageType="+jForm;
					break;
				case 40:                //Business Activities vis-a-vis buyerEase
				    document.all.ifrBody.src="Buyinghouse.aspx?PageType="+jForm
				      break;
				      
				case 42:				// Modules And Functions
				    document.all.ifrBody.src="Features.aspx?PageType="+jForm
				        break;
				case 43:				// Technical Features
				case 44:
				    document.all.ifrBody.src="SalientFeatures.aspx?OpenMode=1&PageType="+jForm;
				        break;
				//case 44:				// Salient Features
				case 51:				// FAQs
				case 52:				// Downloads
					document.all.ifrBody.src = "FAQ/FAQs.aspx?OpenMode=1&PageType="+jForm;
					break;

				case 45:				// How to Join
					document.all.ifrBody.src = "HowToJoin.aspx";
					break;

				case 76:				// Contact Us
					document.all.ifrBody.src = "ContactUs.aspx";
					break;

				default:				// Login Page
					document.all.ifrBody.src = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Login.aspx?TimeDiff="+document.Form1.hdTimeDiff.value;
				}
		}

	function GetTimeDiffrence()
		{
			var sDate=new Date(<%= (Now.Date.Year) & "," & (Now.Date.Month-1) & "," & Format(Now,"dd,HH,mm,ss")%>);
			var lDate = new Date();
			Datediff = lDate-sDate;
			document.Form1.hdTimeDiff.value = Datediff/1000;  
		}			


	function pload()
	{

		GetTimeDiffrence();

		document.all.ifrBody.height = screen.availHeight - 270;
		SetBody(<%=intContent%>);
	}
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" border="0" cellpadding="0" cellspacing="0">
				<tr>
					<td width='1%' align="center" valign="top">
						<table width="100%" border="0" cellpadding="0" cellspacing="0">
				            <tr><td colspan="2" align="center" class="FourPX">&nbsp;</td></tr>
                            <tr>
                                <td align="center" colspan="3">
                                    <%
									    Dim strValue as String
									    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\HomeImages\BuyerEaseLogo.gif"
                                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                         "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                         "&Width=160&Height=60"
                                        Response.Write("<img style='cursor:pointer' onclick='javascript:SetBody(20)' src='" & strValue & "' hspace='0' vspace='0'>")
                                    %>
                                </td>
                            </tr>
                            <tr><td class='FourPX' colspan="3">&nbsp;</td></tr>
							<tr>
								<td width="30" height="20" align="left" valign="top"><img src="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/sysImages/HomeImages/link-leftblue.gif" width="30" height="20" /></td>
								<td width="240" align="center" valign="middle" class='GroupHead'>Links</td>
								<td width="30" align="right" valign="top"><img src="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/sysImages/HomeImages/link-rightblue.gif" width="30" height="20" /></td>
							</tr>
							<tr>
								<td colspan="3" class="GroupBorderLeft GroupBorderRight Groupborderbottom">
									<table width="100%" border="0" cellspacing="0" cellpadding="2">
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(40)">Business Activities</a>
											</td>
										</tr>
										
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(41)">Business Proposition</a>
											</td>
										</tr>
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><p><a class='AncHomePage' href="javascript:SetBody(42)">Module &amp; Features</a>
												</p>
											</td>
										</tr>
								
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(44)">Salient Features</a>
											</td>
										</tr>
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(45)">How to Join? </a>
											</td>
										</tr>
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(51)">FAQs - Questions?</a></td>
										</tr>
										<tr>
											<td width="9%"><span class="bold maroon">&raquo;</span></td>
											<td width="91%"><a class='AncHomePage' href="javascript:SetBody(52)">Downloads</a></td>
										</tr>
									</table>
								</td>
							</tr>
						</table>
						<br />
						<table width="163" border="0" cellpadding="0" cellspacing="0">
							<tr>
								<td colspan="3" align="center">
									<%
									    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\HomeImages\MenuImage1.gif"
									    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
									     "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
									     "&Width=160&Height=160"
									    Response.Write("<img src='" & strValue & "' hspace='0' vspace='0'>")
									%>
								</td>
							</tr>
							<tr><td colspan="3" class='FourPX'>&nbsp;</td></tr>
                        </table>
            			<input type="hidden" id="hdTimeDiff" name="hdTimeDiff" />
					</td>
					<td width='99%' align="center" valign="Top">
						<iframe id="ifrBody" name="ifrBody" frameborder="no" width="100%" height="100%" src="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/sysImages/blank.gif">
						</iframe>
					</td>
				</tr>
			</table>
		</form>
	</body>
</html>
