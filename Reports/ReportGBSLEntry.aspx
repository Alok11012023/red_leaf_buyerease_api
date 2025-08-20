<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ReportGBSLEntry"
    CodeFile="ReportGBSLEntry.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div id="Div1" runat="server">
        <script type="text/javascript" language="javascript">
			
			function goback()
			    {
				    window.close()		
			    }
			 function SetOptionValue(jNo)
		        {
		            if (document.Form1.rdoBLLading == null) return;
		            if(document.Form1.rdoBLLading[0].checked)
		                document.Form1.hdOptValue.value = 0; 
		            else
		                document.Form1.hdOptValue.value = 1; 
		        }
		        function SetDetails()
		            {
		            if (document.Form1.chkPO != null)
		            if (document.Form1.chkPO.checked) 
		                {
		               document.Form1.cboDetails.disabled = false;
		                }
		            else  document.Form1.cboDetails.disabled = true;
		            }
		        function SetInspectionDetails()
		            {
		             if  (document.Form1.txtDiscountAmount != null)         
		                {
		                if (document.Form1.CBODiscountEffect.value == 0)
		                    {
//		                       make the textbox disable
                            document.Form1.txtDiscountAmount.style.visibility = 'hidden';
                            document.Form1.txtDiscountCaption.style.visibility = 'hidden';
                            document.Form1.txtCaption.style.visibility = 'hidden';
		                    }
                        else
                            {
                            document.Form1.txtDiscountAmount.style.visibility = 'visible';
                            document.Form1.txtDiscountAmount.focus();
                            document.Form1.txtDiscountCaption.style.visibility = 'visible';
                            document.Form1.txtCaption.style.visibility = 'visible';
                            }
		                }
		            }
		    function pLoad()
		        {

                    <%
	                    If Not Page.IsPostBack Then
        	                Response.Write("   jsSetWindowPosition(680, 430, true);" & vbNewLine)
	                    End If
                    %>

				  if  (document.Form1.CBODiscountEffect != null)         
				        {
				      SetInspectionDetails();
				        }
		        if (document.Form1.cboDetails != null)
		            {
    		            SetDetails();
		            }
		        }
		        
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table width="100%" cellpadding="0" cellspacing="0">
       <%  FrontObject.GetPageHeader("ReportGBSLEntry", False, False, 2, 2, Trim(strReportName), "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:goback() />&nbsp;")%>
        
        <tr>
            <td align="right" colspan="4" class=" BorderBottom" nowrap>
                &nbsp;
                <input type="submit" id="btnMail" name="btnMail" value="Mail" runat="server" class="InputButtonBorder XXSmall"
                    style="width: 60px; height: 20px" />
                <input type="submit" id="btnPDF" name="btnPDF" value="PDF" runat="server" class="InputButtonBorder XXSmall"
                    style="width: 60px; height: 20px" />
                <input type="submit" id="btnPrint" name="btnPrint" value="Print" runat="server" class="InputButtonBorder XXSmall"
                    style="width: 60px; height: 20px" />
            </td>
        </tr>
    </table>
    <% 			    
        Select Case strModule
            Case "INV"
                DisplayShippingReportData()
            Case "PO"
                DisplayPOReportData()
            Case "POEXPO"
                DisplayPOReportData()
            Case "PI"
                DisplayPIReportData()
            Case "INSP"
                DisplayInspectionData()
            Case "SAMINV"
                DisplaySampleInvoiceData()
            Case "POFFER"
                DisplayProductOfferData()
                'Added case for displaying Vendor PO Print Report Data By Amit Tiwari On 21-Oct-2014   
            Case "VPO"
                DisplayVPOReportData()
                'Added case for displaying PO MRP Print Report Data By Amit Tiwari On 20-Nov-2014   
            Case "POMRP"
                DisplayPOMRPReportData()
            Case "GENERALINVOICE"
                DisplayGeneralInvoice()
                '-------Amit Tiwari - 26-Mar-2015 - Added VPO Invoice Crystal Report ---------------------------------
            Case "VPOINVOICEPRINT"
                DisplayVPOInvoice()
                '-------Amit Tiwari - 08-May-2015 - Added Fabric Inspection For Divine Sourcing Crystal Report ---------------------------------
            Case "QR"
                DisplayFabricInspection()
            Case "ENQ"
                DisplayEnq()
        End Select
    %>
    <%If strRptType = "SHIPINST" Then%>
    <input type="hidden" name="hdOptValue" id="hdOptValue" />
    <% End If%>
    <br /><br /><br /><br /><br /> <br /><br /><br /><br /><br /> <br /><br /><br /><br /><br /><br /><br /><br />
    <%  FrontObject.GetPageFooter("ReportGBSLEntry", False, True, 5, 1, "", "")%>

    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    </form>
</body>
</html>
