<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Customers" CodeFile="Customers.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCustomers" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body leftMargin="10" topMargin="10" rightMargin="0" bottomMargin="0">
<div runat="server">
<script type="text/javascript" language="javascript">  
		function SetBody(jForm)
		{
			switch (jForm) {
			    case 54:                //Business activity vis-a-vis BuyerEase
			         parent.frames.ifrBody.location.href = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/ProductInfo/BuyingHouse.aspx?OpenMode=1&PageType="+jForm;
			           break;
//Ashish [28-04-2007]
//Desciption:Modification
//Purpose:To Add New Page For Modules And Function
				
                default:				// Login Page
					parent.frames.ifrBody.location.href= "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Login.aspx?TimeDiff="+document.Form1.hdTimeDiff.value;
				}
		}
        </script>
</div>
	<form id="Form1" method="post" runat="server">
		
			
			<%
			    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' >") 
			    Response.Write("<tr height='20px'>")
			    Response.Write("<td width='70%' align='left' valign='Top' class=' AncHomePage '>&nbsp;Software for Customer, Buyer, Buying Offices, Retailers, Private Labels</td>")
			    Response.Write("<td  width='30%' align='left' valign='Top'>")
			    Response.Write("<A class='AncHomePage XXSmall  ' href='javascript:SetBody(54)' align='right'>Click here to learn about Software for Buying House, Buying Agent, Liaison Office </A>")
			    Response.Write("</td")
			    Response.Write("</tr>")
			    Response.Write("</table>")
			 
			    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' >")
                Response.Write("<tr height='20px' class='silver'>")
			    Response.Write("<td colspan='4' width='30%' align='middle' valign='Middle' class='AncHomePage BorderBlackLeft BorderBlackTop  BorderBlackRight '>Activities / Work Flow</td>")
			    Response.Write("<td colspan='2' width='20%'align='middle' valign='Middle' class=' AncHomePage  BorderBlackTop BorderBlackRight'>Department Responsible</td>")
			    Response.Write("<td  width='1%' align='left' valign='Top' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td colspan='2' width='45%' align='left' valign='Middle' class=' AncHomePage  BorderBlackTop BorderBlackRight'>How BuyerEase caters to the requirements</td>")
			    Response.Write("</tr>")
			    
			    'Second Row
                Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;a)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop  '>Identifying vendors for their product requirements</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("<td colspan='2' width='44%' align='left' valign='Middle' class=' NormalJutify  BorderBlackTop '>")
			    Response.Write("<UL align='left'>")
			    Response.Write("<LI>Managing a comprehensive profile, keeping the terms, compliance requirements and processes.</LI>")
			    Response.Write("<LI>Managing a comprehensive vendor profile having its capacities, business and terms.</LI></UL>")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    'Third Row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;b)</td>")
			    Response.Write("<td  width='1%' align='left' valign='middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='middle' class='NormalJutify BorderBlackTop  '>Coordinating with the vendor for product development – conversion of concept / artwork to samples</td>")
			    Response.Write("<td  width='1%' align='left' valign='middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td rowspan='2' width='44%' align='left' valign='Middle' class='  NormalJutify BorderBlackTop '>")
			    Response.Write("Raises a sample request (or sample development request) covering product specifications, labeling and package instructions, testing protocols, development life cycle, milestones and price slabs")
			    Response.Write("</td>")
			    Response.Write("<td rowspan='2' width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    'Fourth Row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;c)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='middle' class='NormalJutify BorderBlackTop'>Getting the various samples, quotes etc from the vendor.</td>")
			    Response.Write("<td  width='1%' align='left' valign='middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("</tr>")
			    
			    'Fifth(Row)
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;d)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop   '>Managing / organizing their communications in a structured fashion for the style, product, purchase order etc. to be readily available.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Organising comments and change requests for each sample and / or its activity so that no information is lost")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    'Sixth row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;e)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop'>Tracking sample development life cycle, managing and recording the development history, critical call-outs, price negotiation, product specs and logs</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/>Agent/Liaison  Officer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Providing alerts and exceptions to the team (if configured, to the vendors and agent/Liaison  officer) as per the milestones due (or going to be due)")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    'Seventh Row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;f)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop '>Defining compliances for the vendors – recording / auditing compliance for vendors’ facilities, factories, policies and processes.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/>Agent/Liaison  Officer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Providing systematic and structured compliance requirements (like social compliance, CTPAT etc.) enabling a checklist as well as for compliance audit generating the compliance report and passed / fail grades as per the compliance requirement.")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    'Eight row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;g)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop'>Recording price negotiations and negotiating / finalizing the delivery targets and terms of sale with the vendor.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Generating and recording full time and activity calendar for the activities / milestones required from receiving the order to the shipment.")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    '9th Row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;h)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop'>Tracking various purchase orders from order to delivery via production monitoring.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/> Agent/Liaison  Officer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Providing alerts and exceptions to the team (if configured, to the vendors and agent/Liaison  officer) as per the milestones due (or going to be due)")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    '10th row
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;i)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop'>Keeping the information about development, production and logistics to be readily available for anyone concerned.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("<td rowspan='2' colspan='2' width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("<UL align='left'>")
			    Response.Write("<LI>Status, reports, alerts, exceptions and work done can either be sent via mail to the team, vendor and agent/Liaison  officer.</LI>")
			    Response.Write("<LI>Even an interface for the vendor and agent/Liaison  officer is provided so that they can track the POs in production.</LI></UL>")
			    Response.Write("</td>")
			    Response.Write("<td rowspan='2' width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;j)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop  '>Providing approvals, labels, price tags, delivery extensions etc., as and when required by the vendor.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;k)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop '>Recording or executing the quality inspections suing methods like AQL for initial, mid and final level inspections</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or<br/> Agent/Liaison Officer</td>")
			    Response.Write("<td colspan='2' width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("<UL align='left'>")
			    Response.Write("<LI>Provides a comprehensive quality inspection based on AQL for each of the defecting piece for critical, major and minor defect.</LI>")
			    Response.Write("<LI>Generates quality report with rejection or inspecting the shipment to release.</LI>")
			    Response.Write("<LI>Managing the history of earlier inspections for the PO/Item.</LI></UL>")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;l)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop '>Organizes shipment, logistics, consolidation  information via agents or themselves.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/> Agent/Liaison Officer </td>")
			    Response.Write("<td colspan='2' width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("<UL align='left'>")
			    Response.Write("<LI>Provides a comprehensive invoicing interface for recording vendors’ invoice or generating an invoice on behalf of the vendor.</LI>")
			    Response.Write("<LI>Facilitates vessel planning as well as vessel loading, managing AWB / BL and container details.</LI>")
			    Response.Write("<LI>A single sail out of the vessel/flight marks of the invoice loaded as sailed out, initiating post shipment activities</LI></UL>")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;m)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop'>Recording making payments to the vendor.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/>  Agent/Liaison Officer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Records payment collection activities with due dates and receipt of payments.")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='5%' align='middle' valign='Middle' class='NormalJutify BorderBlackLeft BorderBlackRight  BorderBlackTop '>&nbsp;n)</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='28%'align='left' valign='Middle' class='NormalJutify BorderBlackTop '>Recording managing raising the claims and arrive at settlement with the vendor.</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop'>&nbsp;</td>")
			    Response.Write("<td width='20%'align='Left' valign='Middle' class=' NormalJutify  BorderBlackTop BorderBlackRight'>Buyer and/or <br/> Agent/Liaison Officer</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop '>&nbsp;</td>")
			    Response.Write("<td width='44%' align='left' valign='Middle' class=' NormalJutify NormalJutify BorderBlackTop '>")
			    Response.Write("Records and manages various claims for sampling, purchase order or shipment - helping customer and vendor to arrive at some settlement for the claims raised.")
			    Response.Write("</td>")
			    Response.Write("<td  width='1%' align='left' valign='Middle' class='BorderBlackTop BorderBlackRight'>&nbsp;</td>")
			    Response.Write("</tr>")
			    Response.Write("<tr>")
			    Response.Write("<td colspan='9' width='1%' align='left' valign='Middle' class=' BorderBlackTop '>&nbsp;</td>")
			    Response.Write("</tr>")
			    Response.Write("</table>")
		  
			%>    
			
			
    </form>
  </body>
</html>
