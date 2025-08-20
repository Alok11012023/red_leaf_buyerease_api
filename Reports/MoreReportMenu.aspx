<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MoreReportMenu" CodeFile="MoreReportMenu.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMoreReportMenu" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div>
    <script type="text/javascript" language="javascript">
			function ReportSubSystem_OpenReport(repID, RpString, RpMore, RpstrText, RpstrFullTextRight, RowID, OptID)
			    {
			        var jRepSel = <%=IIf(CommonFxn.User.UserPreferences.Item("ReportSelection") > 0, 1, 0)%>, jURL='';
	                switch(repID) {	
			                case 'MIS071':				// PO Periodic Comparison
			                case 'MIS072':				// PO Growth Comparison
			                case 'ASSOCIATEPROFILE':				// Associate Profile
        		                   window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/ReportViewer.aspx?rptType=" + repID + "&OptionID="+OptID+"&ParamInfo=" + RpString + "&MoreCriteria=" + RpMore + "&SetText=" + strTrans(strTrans(RpstrText, "#", "%23"), "&", "%26") +"&FullSetText=" + strTrans(strTrans(RpstrFullTextRight, "#", "%23"), "&", "%26") +"&URepID=" + RowID);
					                break;
                            
                            case 'MIS044':				// PO QA MIS
                            case 'MIS054':				// PO Statement
                            case 'MIS054PO':			// Vendor PO Statement
                            case 'MIS074':				// PO Status Summary
                            case 'MIS083':				// PO Shipment Summary
							case 'MIS076':				// Performance Report
                            case 'MIS077':				// Delivery Performance - Delay Analysis
							case 'MIS081':              // Order Analysis
                            case 'MIS084':				// Bussiness Snapshot
                            case 'MIS084A':				// Business Revenue Growth Comparison
                            case 'MIS084B':				// On-Time Deliveries Comparison
                            case 'MIS084C':				// Claims Comparison
                            case 'MIS084D':				// Inspection Summaries
                            case 'MIS084E':				// Compliance Status
                            case 'MIS085':				// Purchase Order Status
							case 'MIS088':				// PO Periodic Comparison
							case 'MIS089':				// PO Growth Comparison
                            case 'MIS219':				// PO Track Status
                            case 'MIS219N':             // Customer PO Not Allocated / TNA Not Generated Count
                            case 'MIS220':				// PO Rejection Count
                            case 'MIS230':				// PO Production Planning

                            case 'MIS016':				// Vendor (Sample Request) Quotation Analysis
							case 'MIS017':				// Sample Request Statistical Analysis
                            case 'MIS018':				// SR Track Status
                            case 'MIS018N':				// SR Pending To Process
							case 'MIS020':				// Sample Request Hit Rate
							case 'MIS022':				// Sample Throughput
							case 'MIS021':				// Sample Periodic Comparison
							case 'MIS061':				// Quality Analysis
							case 'MIS062':				// Quality Throughput
                            case 'MISItemMst':			// Quality Throughput

                            case 'MISASS0':				// Associate Count

                            case 'MIS092':				// Payment Ageing
                            case 'MIS022C':				// Commission Statement - MIS
                            case 'MIS023C':				// Commission Statement - Po Wise
                            case 'MIS085':				// Customer PO Columnar - MIS
                            case 'MIS217ITEM':			// Customer PO Tracking Statement (Item Wise)

							case 'STK078':				// Stock Ledger
							case 'STK080':				// Location wise Stock in-hand
							case 'STK081':				// Stock Age Analysis
							case 'Ven011':				// Style Master Listing - 2 
                                    jURL = ( (jRepSel>0) ? "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx" : "Specialdttohtml.aspx");
		                            window.open(jURL + "?ParamInfo=" + repID + "&OptionID="+OptID+"&setDefValue=" + RpString + "&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" + RpMore + "&SetText=" + strTrans(strTrans(RpstrText, "#", "%23"), "&", "%26") +"&FullSetText=" + strTrans(strTrans(RpstrFullTextRight, "#", "%23"), "&", "%26") +"&URepID=" + RowID);
				                    break;
			                default:
			                        jURL = ( (jRepSel>0) ? "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx" : "DtToHtml.aspx");
			                        window.open(jURL + "?ParamInfo=" + repID + "&OptionID="+OptID+"&setDefValue=" + RpString + "&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" + RpMore + "&SetText=" + strTrans(strTrans(RpstrText, "#", "%23"), "&", "%26") +"&FullSetText=" + strTrans(strTrans(RpstrFullTextRight, "#", "%23"), "&", "%26") +"&URepID=" + RowID);
					                break;
		                }		

		        }
			function back()
		        {
			        window.close();
		        }    
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
					<tr class="GroupHead" style = " height : 22">
					    <td>Report Sub System&nbsp;</td>
					    <td nowrap align="right">&nbsp;
						    <%if intOpenMode <> 1 then%>
							    <input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnbck" />
						    <%End if%>
					    </td>
					</tr>
					<tr>
					    <td valign="middle" nowrap align="left" colspan="2">&nbsp;Search&nbsp;
					        <input id="TxtSearch" class="InputText" style="WIDTH: 300px; HEIGHT: 22px" type="text" size="11" name="TxtSearch" runat="server" /> 
					        <input id="Buttgo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 20px" type="button" value="Go" name="Buttgo" runat="server" />
					    </td>    
					</tr>
			</table>
			<%
			    DisplayData()
			%>
		</form>
	</body>
</html>
