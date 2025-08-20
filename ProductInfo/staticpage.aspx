<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.StaticPage" CodeFile="StaticPage.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrstaticpage" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" leftMargin="10" topMargin="10" rightMargin="0" bottomMargin="0">
    <div runat="server">
    <script language="javascript">  

	function FillForm()
		{
			window.open('JoiningForm.html','_blank','toolbar=no, scrollbars=yes,width=640,height=500');
		}
	function pload()
		{
		}
		</script>
    </div>
    <form id="Form1" method="post" runat="server">
		<%
			Select Case intPageType 
				Case 41, 42 				' Business Proposition, Modules And Functions
						Response.Write("<table width='90%' border='0' cellpadding='0' cellspacing='0'>")
						Response.Write("<tr><td align='center' valign='top'>")

						If intPageType = 41 Then
							Response.Write("<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/Homeimages/business-proposition.jpg' alt='BuyerEase - Business Proposition' width='580' height='367'>")
						Else
							Response.Write("<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/Homeimages/buyerease-modules.jpg' alt='BuyerEase - Modules &amp; Functons' width='580' height='320'>")
						End If
						Response.Write("</td></tr>")
						Response.Write("</table>")

				Case 45 				' How to Join
					Response.Write("<table align='left' width='90%' border='0' cellpadding='0' cellspacing='0'>")
					Response.Write("<tr><td align='Left' valign='top'>")

					Response.Write("<p align='left'><strong>Information regarding &quot;How To Join&quot; BuyerEase.com :</strong></p>")
					Response.Write("<p align='Justify'>To join <strong>BuyerEase.com</strong>, please fill up the form and submit it online. After verifying your details, the first admin login name will be treated as provided by you on this form. Balance login names as per your number of licenses will be created by your administrator. Please note administrator is counted as your first user and he can create balance users as per number of licenses you buy.</p>")
					Response.Write("<br><br></td></tr>")

					Response.Write("<tr><td align='center' valign='top'>")
		            Response.Write("<input name='Submit' id='Submit' type='submit' class='InputButtonBorder' onClick='FillForm()' value='Continue'>")
					Response.Write("</td></tr>")
					
					Response.Write("</table>")

				Case 71 				' Disclaimer
					Response.Write("<table align='left' width='90%' border='0' cellpadding='0' cellspacing='0'>")
					Response.Write("<tr><td align='Left' valign='top'>")

					Response.Write("<p align='left'><strong>DISCLAIMER</strong></p>")
					Response.Write("<p align ='Justify'><strong><strong>FSL</strong> Software Technologies Limited</strong>, (hereinafter referred to as '<strong>FSL</strong>') has taken reasonable precautions to ensure that your access to this website is secure and free from any viruses, trojans or similar destructive software. However, <strong>FSL</strong> does not, in any manner and for any purpose, warrant that your access to this website will be secure and free from any viruses, trojans or similar destructive software and you are hereby cautioned that <strong>FSL</strong> will not, <strong>UNDER ANY CIRCUMSTANCES</strong>, accept any liability for any damage sustained as a result of your accessing this website. You are expressly advised to carry out your own security precautions and checks prior to and whilst accessing the website.</p>")
					Response.Write("<p align ='Justify'><strong>FSL</strong> expressly disclaims, in any manner and for any purpose, any and all warranties with regard to any portion of any content contained on the website and expressly cautions the visitor not to place any reliance whatsoever on the information and/or statements contained within this website, without verifying the authenticity of the information/ statements from independent sources. <strong>FSL</strong> does not undertake the responsibility of regularly updating the content herein and does not undertake any liability in any matter arising as a result of any action/ inaction which places reliance upon the information and/ or statements made available on this website. Further, <strong>FSL</strong> shall stand indemnified by the visitor against any and all claims that arise as a result of misuse by the visitor of the contents and/ or services provided within the website.</p>")
					Response.Write("<br><p align='left'><strong>INTELLECTUAL PROPERTY</strong></p>")
					Response.Write("<p align ='Justify'>Any and all content contained within this website is the property of <strong><strong>FSL</strong> Software Technologies Limited</strong>, (hereinafter referred to as '<strong>FSL</strong>'). No portion of any content contained herein may be copied without the express permission of <strong>FSL</strong> for any purpose whatsoever.</p>")

					Response.Write("</td></tr>")
					Response.Write("</table>")

				Case 72 				' Security Poicies

					Response.Write("<table align='left' width='90%' border='0' cellpadding='0' cellspacing='0'>")
					Response.Write("<tr><td align='Left' valign='top'>")

					Response.Write("<p align='left'><strong>SECURITY POLICY</strong></p>")
					Response.Write("<p align ='Justify'><strong>Data Security &amp; confidentiality:</strong>  We agree and shall maintain the confidentiality of the data keyed in by the customer as their property Buyerease.com and FSL shall not rent, license or sell such data.  However, the software, application, and the data loaded by <strong>FSL Software Technologies Ltd.</strong> to smoothen the operations at <strong>Buyerease.com</strong> shall remain sole property of FSL Software Technologies Ltd and the customer authority/ access is limited to using the application up to an extent of the features provided and for the time the lease is not expired and/or renewed.</p>")
					Response.Write("<p align ='Left'><p>Besides this, <strong>Buyerease.com</strong> is hosted on a secured server.</p>")
					Response.Write("<p align ='Left'><strong>Security Papers for Buyerease.com deployment on ASP Model</strong></p>")
					Response.Write("<p align ='Justify'>FSL Software Technologies Ltd has provided adequate security checks at various levels to ensure that customer data is comprehensively protected from internal and external threats. We are sure you will agree that we cannot make public our security policy, practices and procedures but from a customer standpoint, the security essentially has been covered.</p>")

					Response.Write("<br><p align ='Left'><strong>1. Physical Location of Server &ndash; Installed and Maintained by</strong></p>")
					Response.Write("<ul><li>The server is physically located in the data center,maintainted and run by <strong>ThePlanet.com Internet Services, Inc.</strong>, in Dallas, <strong><strong>TX, USA</strong></strong></li></ul>")
					
					Response.Write("<br><br><p align ='Left'><strong>2. Security Architecture</strong></p>")

					Response.Write("<ul><li><strong>Buyerease.com</strong> invokes a security architecture that involves four different areas of protection.</li>")
					Response.Write("<li>The physical site involves <strong>ThePlanet.com</strong> security and maintenance.</li>")
					Response.Write("<li>The firewall perimeter defences include access routers, firewalls, switches and intrusion monitoring tools at network level.</li>")
					Response.Write("<li>The server and session security includes operating system protection (hardened operating system), application tampering monitoring tools, assurance and verification and server-level intrusion monitoring tools.</li>")
					Response.Write("<li>The application layer security provides tiered access to data.</li></ul>")
					
					Response.Write("<br><br><p align ='Left'><strong>3. Daily Data Backup</strong></p>")
					Response.Write("<ul><li>The copies of backup are maintained on secondary drives + cross servers.</li></ul>")

					Response.Write("</td></tr>")
					Response.Write("</table>")

				Case 73 				' Licene To Use
					Response.Write("<table align='left' width='90%' border='0' cellpadding='0' cellspacing='0'>")
					Response.Write("<tr><td align='Left' valign='top'>")

					Response.Write("<p align='left'><strong>License to USE:<br>")
					Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;(if agreed, then proceed further)</strong></p>")
					Response.Write("<p align='Justify'><strong>FSL Software Technologies Ltd.</strong> (hereinafter called <strong>FSL</strong>), hereby grants you a non-exclusive paid-up license to use the services as offered at <strong>Buyerease.com</strong> on internet. These services are limited to the agreement signed between you and FSL .</p>")
					Response.Write("<p align='left'><strong>1. Title, Proprietary Rights, &amp; Trade Secrets</strong></p>")
					Response.Write("<p align='Justify'>The services are trade secrets of <strong>FSL</strong> embodying substantial creative efforts, copyright-able material and confidential ideas, information, and expression.</p>")
					Response.Write("<p align='left'><strong>2. Restricted to Use</strong></p>")
					Response.Write("<p align='Justify'>No part of <strong>Buyerease.com</strong>  may be copied, duplicated, distributed, rented, sub-licensed, leased or reproduced by any means without written consent of <strong>FSL</strong>.  No part of the related documents may be copied, in part or in whole, by any means whatsoever.</p>")
					Response.Write("<p align='left'><strong>3. Limited Warranty</strong></p>")
					Response.Write("<p align='Justify'>We have taken full efforts to produce software and its services of highest quality with satisfaction.  <strong>Buyerease.com</strong> services are supplied on <strong>&ldquo;As Is Where Is&rdquo;</strong> basis without Warranty of any kind express or implied including without limitation-implied warranties of merchant-ability or fitness for a particular purpose.  Neither <strong>FSL</strong> nor its marketing agent / distributor / dealer / any type of authorized agent shall be held responsible for any loss or expense incurred in the use of repair to or servicing of the software or its services.</p>")
					Response.Write("<p align='Justify'>Neither <strong>FSL</strong> nor anyone else who has been involved in the design, development, production, or distribution of <strong>FSL&rsquo;s</strong> software shall be liable for any direct, indirect incidental or consequential damage such as but not limited to, loss of anticipated profits or benefits resulting from the use of the software.</p>")
					Response.Write("<p align='left'><strong>4. Terms</strong></p>")
					Response.Write("<p align='Justify'>This license is effective until terminated, <strong>FSL</strong> may terminate the license granted to you and would require you to return all material supplied to you by <strong>FSL</strong>, either directly or through anybody else.</p>")
					Response.Write("<p align='left'><strong>5. Jurisdiction</strong></p>")
					Response.Write("<p align='Justify'>All disputes are subjected to the Delhi Jurisdiction.</p>")
					Response.Write("<p align='left'><strong>6. Acceptance and Registration</strong></p>")
					Response.Write("<p align='Justify'>You acknowledge that you have read this agreement, understood it and agree to by bound by its terms and conditions.  You further agree that it is the complete and exclusive statement of the agreement between us relating to the subject matter of this agreement. </p>")


					Response.Write("<br><br></td></tr>")
					Response.Write("</table>")

				Case 79 				' Thank you
					Response.Write("<table align='left' width='90%' border='0' cellpadding='0' cellspacing='0'>")
					Response.Write("<tr><td align='Left' valign='top'>")

					Response.Write("<p align='left' class='ancHomePage'><strong>Thank you</strong></p>")
					Response.Write("<p align='Justify' class='questions'>Your feedback has being forwarded. Our customer service executive shall process your request and shall contact you at the earliest.</p>")
					Response.Write("<p align='Justify' class='questions'>Thank you once again.</p>")
					Response.Write("<br><br></td></tr>")
					
					Response.Write("</table>")

			End Select
		%>
    </form>

  </body>
</html>
