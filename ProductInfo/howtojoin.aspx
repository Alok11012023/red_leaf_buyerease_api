<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.HowToJoin" CodeFile="HowToJoin.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrhowtojoin" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" leftMargin="10" topMargin="0" rightMargin="10" bottomMargin="0">
<div runat="server">
<script language="javascript">  

	var strMandatoryFieldList = '--Name--Company_Name--Company_Adderess--Country--Email--';
	var strMandatoryFieldList2 = '--Nature_Of_Business--';
	function validate()
		{
			document.contact.value[0].value = GetBusinessNature();

			var max = document.contact.elements.length;
			for (var i=0;i<max ; i++)
				{
					if( !IsBlank(document.contact.elements[i].value) && strMandatoryFieldList.indexOf('--'+document.contact.elements[i].value+'--') >= 0 && IsBlank(document.contact.elements[i+1].value) )
						{
							alert('Please enter '+strTrans(document.contact.elements[i].value,"_"," "));
							document.contact.elements[i+1].focus();
							return false;
						}
					
					if( !IsBlank(document.contact.elements[i].value) && strMandatoryFieldList2.indexOf('--'+document.contact.elements[i].value+'--') >= 0 && IsBlank(document.contact.elements[i+1].value) )
						{
							alert('Please enter '+strTrans(document.contact.elements[i].value,"_"," "));
							return false;
						}

					if(document.contact.elements[i].value=='Email')
						{
							if( !checkLocalEmail(document.contact.elements[i+1]) ) return false;
						}
				}

			/*
			var str='';
			for (var i=0;i<document.contact.label.length; i++)
				{
					str += document.contact.label[i].value +' = '+ document.contact.value[i].value +'\n';
				}
			alert(str);
			*/
			return true;
		}

	function checkLocalEmail(theField) 
		{
			var thevalue=theField.value
			if (/^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/.test(thevalue)) return (true);

			alert("Invalid E-mail Address! Please re-enter.")
			theField.focus()
			return false;
		}

	// --------------------- Form Level -------------------------------------
	function GetBusinessNature()
		{
			var i, str='';
			if(document.contact.BusinessNature == null) return '';

			if(document.contact.BusinessNature.length == null) 
					{
						if(document.contact.BusinessNature.checked) 
							str = document.contact.BusinessNature.value;
					}
				else
					{
						for(i=0; i<document.contact.BusinessNature.length; i++)
							{
								if(document.contact.BusinessNature[i].checked) 
									{
										str += ( (IsBlank(str)) ? '' : ', ') + document.contact.BusinessNature[i].value;
									}
							}
					}

			if( !IsBlank(document.contact.txtBusinessNatureOther.value) && document.contact.txtBusinessNatureOther.value!= document.contact.hdBusinessNatureOther.value) 
				{
					str += ( (IsBlank(str)) ? '' : ', ') + document.contact.txtBusinessNatureOther.value;
				}

			return str;
		}

	function SetOther(jCallFrom)
		{
			if(jCallFrom == 1)		// from Other Textbox
					{
						if( !IsBlank(document.contact.txtBusinessNatureOther.value) ) document.contact.chkBusinessNatureOther.checked = true;
							else document.contact.txtBusinessNatureOther.value=document.contact.hdBusinessNatureOther.value;
					}
				else				// from Other Checkbox
					{
						if(document.contact.chkBusinessNatureOther.checked) document.contact.txtBusinessNatureOther.focus();
					}
		}
	function SetOtherOnFocus()
		{
			if(document.contact.txtBusinessNatureOther.value==document.contact.hdBusinessNatureOther.value)
				document.contact.txtBusinessNatureOther.value='';
		}
	function SelRadio(jValueFld, jValue)
		{
			if(jValueFld != null) jValueFld.value = jValue;
		}
	function pload()
		{
			//document.contact.value[2].focus();
			document.contact.hdBusinessNatureOther.value = document.contact.txtBusinessNatureOther.value;
		}
		</script>
</div>
	<form name="contact" method="post" action="http://fsltechnologies.com/webcomponent/mail/SendMailWithoutDB.jsp" onsubmit="return validate()">
		<table align='left' width='100%' border='0' bordercolor=red cellpadding='0' cellspacing='0'>
			<%
				Response.Write("<tr>")
					Response.Write("<td width='50%' colspan=3 align='Left' valign='top'>")
						Response.Write("<p align='left'  class='AncHomePage'>&quot;How To Join&quot; BuyerEase.com:</p>")
						Response.Write("<p align='Justify' class='questions'>")
						Response.Write("To join <strong>BuyerEase.com</strong>, please fill up the form and submit it online. Our customer service executive shall process your request and shall contact you at the earliest.</p>")
						'Response.Write("After verifying your details, the first admin login name will be treated as provided by you on this form. Balance login names as per your number of licenses will be created by your administrator. Please note administrator is counted as your first user and he can create balance users as per number of licenses you buy.")
					Response.Write("</td>")

					Response.Write("<td width='1%' rowspan=3 align='right' valign='top' class='GroupBorderRight'>&nbsp;</td>")
					Response.Write("<td width='1%' rowspan=3 align='right' valign='top' class='FourPX'>&nbsp;</td>")
					Response.Write("<td rowspan=3 align='right' valign='top'>")
					' -- Why Register ----------------------------------------------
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
						Response.Write("</td>")
						Response.Write("<td width='1%' class='BorderBlackRight'>&nbsp;</td>")
						Response.Write("<tr>")

						Response.Write("<tr>")
						Response.Write("<td colspan=3 class='BorderBlackBottom BorderBlackLeft BorderBlackRight FourPX'>&nbsp;</td>")
						Response.Write("</tr>")

						Response.Write("</TABLE>")
					' -- END - Why Register -----------------------------------------
					Response.Write("</td>")
				Response.Write("</tr>")

				Response.Write("<tr>")
					Response.Write("<td colspan=3  class='FourPX'>")
			    Response.Write("<input type='hidden' name='to' id='to' value='BuyerEase@fsltechnologies.com'>")
						Response.Write("<input type='hidden' name='cc' id='cc' value=''>")
						Response.Write("<!-- not need for non DB Application <input type='hidden' name='requestFor' id='requestFor' value='feedback'> -->")
						Response.Write("<input type='hidden' name='subject' id='subject' value='New Registration'>")
						Response.Write("<input type='hidden' name='header' id='header' value=''>")
						Response.Write("<input type='hidden' name='siteurl' id='siteurl' value='http://www.buyerEase.com'>")
						Response.Write("<input type='hidden' name='confirmationPage' id='confirmationPage' value='ProductInfo/StaticPage.aspx?PageType=79'>")
						
						Response.Write("<input type='hidden' name='label' id='label' value='Nature_Of_Business'>")
						Response.Write("<input type='text' name='value' id='value' class='FourPX' style='visibility: hidden; width: 1px, height: 1px'>")
						Response.Write("<input type='hidden' name='label' id='label' value='Saluation'>")
						Response.Write("<input type='text' name='value' id='value' value='Mr.' class='FourPX' style='visibility: hidden; width: 1px, height: 1px'>")
					Response.Write("</td>")
				Response.Write("</tr>")
			%>

			<tr>
				<td width='1%'>&nbsp;</td>
				<td width='47%'align=center valign=top>
					<table width="100%" border="0" align="center" cellpadding="3" cellspacing="0">
						<tr class="GroupHead" height="22">
							<td colspan="4" align="left">&nbsp;Registration Details
							</td>
						</tr>
						
						<tr>
							<td colspan=4 class="GroupBorderLeft GroupBorderRight questions">
								&nbsp;Items designated with an Asterix (*) are mandatory fields.
							</td>
						</tr>

						<tr height="22">
							<td colspan="4" align="left" class="GroupBorderLeft GroupBorderRight silver AncHomePage">
								&nbsp;Your Contact Details
							</td>
						</tr>

						<!-- Name ------------------------------------------------------>
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight questions">&nbsp;Full Name<sup>*</sup>&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Name">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Saluation ----------------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;</td>
							<td width="99%" colspan=3 nowrap class="GroupBorderRight BorderBottom questions">
								<input type="radio" name="Prefix" id="Prefix" value="Mr." checked onclick='SelRadio(document.contact.value[1],this.value)'>Mr.&nbsp;
								<input type="radio" name="Prefix" id="Prefix" value="Ms." onclick='SelRadio(document.contact.value[1],this.value)'>Ms.&nbsp;
								<input type="radio" name="Prefix" id="Prefix" value="Mrs." onclick='SelRadio(document.contact.value[1],this.value)'>Mrs.&nbsp;
								<input type="radio" name="Prefix" id="Prefix" value="Dr." onclick='SelRadio(document.contact.value[1],this.value)'>Dr.&nbsp;
								&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
							</td>
						</tr>

						<!-- Email Address --------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Email<sup>*</sup>&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Email">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Job Title ------------------------------------------------>
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Job Title&nbsp;</td>
							<td width="99%" colspan=3  class="GroupBorderRight BorderBottom questions">
								<input type="hidden" name="label" id="label" value="Job_Title">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Company Name ---------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Company<sup>*</sup>&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Company_Name">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Website --------------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Website&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Website">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%" value="http://">
							</td>
						</tr>


						<!-- City -------------------------------------------->
						<tr>
							<td width="1%" valign=top nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;City&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Company_City">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Country --------------------------------------------------->
						<tr>
							<td width="5%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Country<sup>*</sup>&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Country">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Phone ----------------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Phone&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Phone">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>

						<!-- Fax & Mobile ---------------------------------------------->
						<tr>
							<td width="1%" nowrap class="GroupBorderLeft BorderRight BorderBottom questions">&nbsp;Fax&nbsp;</td>
							<td width="99%" colspan=3 class="GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Fax">
								<input type="text" name="value" id="value" class="InputNoBorder"  style="width:100%">
							</td>
						</tr>
						<!-------------------------------------------------------------->

						<tr><td colspan=4 class="GroupBorderLeft GroupBorderRight FourPX">&nbsp;</td></tr>

						<!-- Nature of Business ---------------------------------------->
						<tr height="22">
							<td colspan="4" align="left" valign=top class="GroupBorderLeft GroupBorderRight silver AncHomePage">
								&nbsp;Your Nature of Business<sup>*</sup>
							</td>
						</tr>

						<tr>
							<td colspan=4 class="GroupBorderLeft GroupBorderRight BorderBottom">
								<Table cellpadding="2" border=0 cellspacing=0>
									<tr>
										<td width="1%" nowrap>&nbsp;<input type="checkbox" name="BusinessNature" id="BusinessNature" value="Importer"></td>
										<td width="32%" nowrap class="questions">Importer&nbsp;</td>
										<td width="1%" nowrap>&nbsp;<input type="checkbox" name="BusinessNature" id="BusinessNature" value="Buying Agent"></td>
										<td width="32%" nowrap class="questions">Buying Agent&nbsp;</td>
									</tr>

									<tr>
										<td width="1%" nowrap>&nbsp;<input type="checkbox" name="BusinessNature" id="BusinessNature" value="Exporter"></td>
										<td nowrap class="questions">Exporter&nbsp;</td>
										<td width="1%" nowrap>&nbsp;<input type="checkbox" name="BusinessNature" id="BusinessNature" value="Manufacturer"></td>
										<td width="33%" nowrap class="questions">Manufacturer&nbsp;</td>
									</tr>
									
									<tr>
										<td width="1%" nowrap>&nbsp;<input type="checkbox" name="chkBusinessNatureOther" id="chkBusinessNatureOther" value="Others" onclick='SetOther(0)'></td>
										<td width="32%" nowrap class="questions">Others&nbsp;</td>
										<td nowrap colspan=2 class="questions">
											&nbsp;&nbsp;<input type="text" name="txtBusinessNatureOther" id="txtBusinessNatureOther" class="InputBorder XXSmall" onblur='SetOther(1)' style="width:90%" value="<please specify>" onfocus="SetOtherOnFocus()">
											<input type="hidden" name="hdBusinessNatureOther">
										</td>
									</tr>
								</Table>
							</td>
						</tr>
						<!-------------------------------------------------------------->

						<tr><td colspan=4 class="GroupBorderLeft GroupBorderRight FourPX">&nbsp;</td></tr>

						<!-- Message --------------------------------------------------->
						<tr height="22">
							<td colspan="4" align="left" valign=top class="GroupBorderLeft GroupBorderRight silver AncHomePage">
								&nbsp;Your Message
							</td>
						</tr>

						<tr>
							<td colspan=4 class="GroupBorderLeft GroupBorderRight BorderBottom">
								<input type="hidden" name="label" id="label" value="Comments">
								<textarea name="value" id="value" rows="6" class="InputText" style="width:100%"></textarea>
							</td>
						</tr>
						<!-------------------------------------------------------------->

						<tr><td colspan=4 class="GroupBorderLeft GroupBorderRight FourPX">&nbsp;</td></tr>

						<tr><td colspan=4 align=center class="GroupBorderLeft GroupBorderRight">
								<input type="submit" name="Submit" id="Submit" class="InputButtonBorder XXSmall" style="width: 60px; height:20px" value="Submit"/>
								&nbsp;
								<input name="reset" id="reset" type="reset"class="InputButtonBorder XXSmall" style="width: 60px; height:20px" value="Reset" />
								<input type="hidden" name="label" id="label" value="HostNameAddress">
								<input type="text" name="value" id="value" style="visibility: hidden; width:0px; height:0px" value="<%=Request.UserHostAddress%>">
						</td></tr>

						<tr><td colspan=4 class="GroupBorderLeft GroupBorderRight GroupBorderBottom FourPX">&nbsp;</td></tr>
						<!-------------------------------------------------------------->
					</table>
					<br>
				</td>
			
				<td width='1%'>&nbsp;</td>
			</tr>
		</Table>
    </form>
  </body>
</html>
