<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Features" CodeFile="features.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrFeatures" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body leftMargin="10" topMargin="0" rightMargin="10" bottomMargin="0">
<div runat="server">
<script language="javascript">  
        </script>
</div>
	<form id="Form1" name="contact" method="post" runat="server">
		<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>
			<%
			
			    ' === Coordination & Merchandising ==================================================
			    Response.Write("<tr height='20px'>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Coordination</td>")
			    Response.Write("<td width='1%' rowspan='9' class='GroupBorderRight FourPX'>&nbsp;</td>")
			    Response.Write("<td width='1%' rowspan='9' class='FourPX'>&nbsp;</td>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Merchandise</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                    Response.Write("<UL align='left'>")
                                    Response.Write("<LI>Associate Information – Customer, Buyer, Vendor, Exported, Supplier</LI>")
                                    Response.Write("<LI>Team Profile – Merchandiser, Quality Inspector,Logistic People,Management</LI>")
                                    Response.Write("<LI>User Profile – Employee, Buyer, Vendor	</LI>")
                                    Response.Write("<LI>Production Route</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%' align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                    Response.Write("<UL align='left'>")
                                    Response.Write("<LI>Purchase Order</LI>")
                                    Response.Write("<LI>Purchase Order Tracking – Time & Activity Calendar</LI>")
                                    Response.Write("<LI>Sample Tracking – Product Line Development	</LI>")
                                    Response.Write("<LI>Style Library</LI>")
                                    Response.Write("<LI>Material(s) – Accessories, Labels</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%'  align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")
			    ' ===================================================================================

			    ' === Quality & Logistics ===========================================================
			    Response.Write("<tr height='20px'>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Quality</td>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Logistics</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                        Response.Write("<UL align='left'>")
                                        Response.Write("<LI>Quality Inspection</LI>")
                                        Response.Write("<LI>Quality Defects</LI>")
                                        Response.Write("<LI>Compliance – Setup & Audit</LI>")
                                        Response.Write("<LI>Quality Level – AQL </LI>")
                                        Response.Write("<LI>Inspection Level – General, Special</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%' align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                    Response.Write("<UL align='left'>")
                                    Response.Write("<LI>Invoice</LI>")
                                    Response.Write("<LI>Consolidation – Initial Booking & Final Consolidation – Vessel / Flight, AWB / BL, Container</LI>")
                                    Response.Write("<LI>Payments</LI>")
                                    Response.Write("<LI>Claims</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%'  align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")
			    ' ===================================================================================

			    ' === MIS & Miscelleneous ===========================================================
			    Response.Write("<tr height='20px'>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;M I S</td>")
			    Response.Write("<td width='49%' valign='bottom' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>&nbsp;Miscellaneous</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                        Response.Write("<UL align='left'>")
			                            Response.Write("<LI>Purchase Order Periodic Comparison</LI>")
			                            Response.Write("<LI>Purchase Order Growth Comparison</LI>")
			                            Response.Write("<LI>Purchase Order Growth Comparison</LI>")
			                            Response.Write("<LI>Customer Statistics</LI>")
			                            Response.Write("<LI>Vendor Statistics</LI>")
			                            Response.Write("<LI>Exception Reporting</LI>")
			                            Response.Write("<LI>Graphs</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%' align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("<td width='49%' class='BorderBlackLeft BorderBlackRight BorderBlackBottom'>")
			        Response.Write("<table align='left' width='100%' border='0' cellpadding='0' cellspacing='0'>")
			            Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='NormalJutify'>")
                                    Response.Write("<UL align='left'>")
			                        Response.Write("<LI>Address Book – Yellow Pages, Personal Address Book</LI>")
			                        Response.Write("<LI>Alert Configuration – Alerts, Exceptions, Intimations</LI>")
			                        Response.Write("<LI>Company Details – Mail Configuration, Holidays & Weekly-offs	</LI>")
			                        Response.Write("<LI>File Cabinets</LI>")
			                        Response.Write("<LI>News & Events</LI></UL>")
                                    Response.Write("</td>")
				           Response.Write("<td width='2%'  align='right' valign='top' class='FourPX'>&nbsp;</td>")
			            Response.Write("</tr>")
			        Response.Write("</table>")
			    Response.Write("</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("<td width='49%' class='FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")
			    ' ===================================================================================

            %>
        </table>
    </form>
  </body>
</html>
