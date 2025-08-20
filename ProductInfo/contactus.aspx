<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ContactUs" CodeFile="ContactUs.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrcontactus" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 10 10 10 10">
<div runat="server">
<script language="javascript">  
		

	var strMandatoryFieldList = '--Name--Email--Comments--Subject--';

	function validate()
		{
			var max = document.contact.elements.length;
			for (var i=0;i<max ; i++)
				{
					if( !IsBlank(document.contact.elements[i].value) && strMandatoryFieldList.indexOf(document.contact.elements[i].value) >= 0 && IsBlank(document.contact.elements[i+1].value) )
						{
							alert('Please enter '+document.contact.elements[i].value);
							document.contact.elements[i+1].focus();
							return false;
						}

					if(document.contact.elements[i].value=='Email')
						{
							if( !checkLocalEmail(document.contact.elements[i+1]) ) return false;
						}

					if(document.contact.elements[i].value=='Subject')
						{
							document.contact.subject.value=document.contact.elements[i+1].value;
						}
				}
			return true;
		}

	function checkLocalEmail(theField) 
		{
			var theValue=theField.value
			if (/^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/.test(theValue)) return (true);

			alert("Invalid E-mail Address! Please re-enter.")
			theField.focus()
			return false;
		}

	function pload()
		{
			document.contact.value[0].focus();
            <%
	            If Not Page.IsPostBack Then
        	        Response.Write("   jsSetWindowPosition(580, 420, true);" & vbNewLine)
	            End If
            %>
		}
		</script>
</div>
	<form name="contact" method="post" action="http://fsltechnologies.com/webcomponent/mail/SendMailWithoutDB.jsp" onsubmit="return validate()">
		<table width="100%" border="0" cellpadding="0" cellspacing="0">
			<tr>
				<td width='1%'>&nbsp;</td>
				<td align='center' valign='top'>
					<table width="320" border="0" align="center" cellpadding="3" cellspacing="0">
						<tr height="22">
							<td colspan="2" align="left" class="BorderBlackTop BorderBlackLeft BorderBlackRight silver AncHomePage">
								&nbsp;Write to us and we shall contact you...
									<input type="hidden" name="to" id="to" value="<%=Trim(strMailTo)%>">
									<input type="hidden" name="cc" id="cc" value="">
									<!-- not need for non DB Application <INPUT type="hidden" name="requestFor" value="feedback"> -->
									<input type="hidden" name="subject" id="subject" value=""> 
									<input type="hidden" name="header" id="header" value="">
									<input type="hidden" name="siteurl" id="siteurl" value="http://www.buyerEase.com">
									<input type="hidden" name="confirmationPage" id="confirmationPage" value="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/ProductInfo/StaticPage.aspx?PageType=79">
							</td>
						</tr>
						<tr>
							<td colspan=4 class="BorderBlackLeft BorderBlackRight BorderBottom questions">
								&nbsp;Items designated with * are mandatory fields
							</td>
						</tr>
						<tr>
							<td width="1%" class="BorderBlackLeft BorderRight BorderBottom questions">&nbsp;Name<sup>*</sup>&nbsp;</td>
							<td width="99%" class="BorderBlackRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Name">
								<input name="value" id="value" type="text" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<tr>
							<td width="1%" class="BorderBlackLeft BorderRight BorderBottom questions">&nbsp;Email<sup>*</sup>&nbsp;</td>
							<td width="99%" class="BorderBlackRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Email">
								<input name="value" id="value" type="text" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<tr>
							<td width="1%" class="BorderBlackLeft BorderRight BorderBottom questions">&nbsp;Phone&nbsp;</td>
							<td width="99%" class="BorderBlackRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Phone">
								<input name="value" id="value" type="text" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<tr>
							<td width="1%" class="BorderBlackLeft BorderRight BorderBottom questions">&nbsp;Subject<sup>*</sup>&nbsp;</td>
							<td width="99%" class="BorderBlackRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Subject">
								<input name="value" id="value" type="text" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<tr>
							<td colspan=2 class="BorderBlackLeft BorderBlackRight XXSmall questions" valign='Baseline'>&nbsp;Comment<sup>*</sup>&nbsp;</td>
						</tr>

						<tr>
							<td colspan=2 class="BorderBlackLeft BorderBlackRight BorderBottom">
								&nbsp;
								<input type="hidden" name="label" id="label" value="Comments">
								<textarea name="value" rows="4" class="InputText" id="comments" style ="width:95%"></textarea>
							</td>
						</tr>

						<tr>
							<td colspan=2 class="BorderBlackLeft BorderBlackRight BorderBlackBottom" align="center">
								<input type="submit" name="Submit" id="Submit" class="InputButtonBorder XXSmall" style="width: 60px; height:20px" value="Submit" />
								&nbsp;
								<input name="reset" id="reset" type="reset"class="InputButtonBorder XXSmall" style="width: 60px; height:20px" value="Reset" />
								<input type="hidden" name="label" id="label" value="HostNameAddress">
								<input type="text" name="value" id="value" style="visibility: hidden; width:0px; height:0px" value="<%=Request.UserHostAddress%>">
							</td>
						</tr>

					</table>
				</td>
				
				<td width='1%'>&nbsp;</td>
			</tr>
		</table>
    </form>
  </body>
</html>
