<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProcessMail" CodeFile="ProcessMail.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrProcessMail" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <script src="Scripts/TNAAlerts.js" type="text/javascript"></script>
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
        function GenerateAndSendMailCommon() {
         if(<%=intRptTrue%>>0){
             GenerateReports();
             DisplayMailLog("<br /><br />")
           }
         if(<%=IntTNATrue%>>0){ 
             GenerateTNAAlert(); 
           }

        }
	function GenerateReports()					
		{	
		    DisplayMailLog("&nbsp;<span class='question Bold'>&nbsp;&nbsp;Initializing Mail Object....</span>");
		    // ------------- Start ------------------------------
		    var retVal, arrRet;
			retVal = ProcessMail.PrepareToSend();
			arrRet = retVal.value.split("|");
			if( getNumeric(arrRet[0]) == 1)
			    {
		            DisplayMailLog("&nbsp;<span class='ErrorMessage'>" +arrRet[1]+"</span><br />");
		            DisplayMailLog("<br />&nbsp;<span class='ErrorMessage Bold'>Process Aborted.</span><br />");
			        return;
			    }
            DisplayMailLog("&nbsp;<span class='question'>" +arrRet[1]+" reports due to generate.</span><br /><br />");
		    // --------------------------------------------------
            
		    // ------------- Run --------------------------------
		    var iProcessError = 0, iMailError = 0;
		    while (1) {
		        iProcessError = ShowNextReport(); if (iProcessError != 0) break;
		        iProcessError = GenerateNextReport();
		        //if (iProcessError != 0) continue;

		        while (iProcessError == 0) {
                    iMailError = FetchNextMail(); if(iMailError != 0) break;
                    iMailError = SendNextMail(); if(iMailError != 0) continue;
                }
                if (iProcessError == 0 || iProcessError == 7) ProcessMail.UpdateReportDone()
		    }
		    // --------------------------------------------------
		    
		    // ------------- Stop -------------------------------
	        ProcessMail.ProcessComplete();
		    // --------------------------------------------------
	       
            
          


		}

	function ShowNextReport()					
		{	
		    var jString = '';
	        var retVal = ProcessMail.FetchNextReport();
	        var arrRet = retVal.value.split("|");

			switch (getNumeric(arrRet[0])) {
			    case 0:             // Show Report Details
                        jString = "&nbsp;&nbsp;<span class='question'>" 
                            +arrRet[1]+ ". " 
                            +"Generating report " +arrRet[3]+ "</span>";
                        DisplayMailLog(jString);
			            break;
			    case 9:             // Job Over
		                DisplayMailLog("<br />&nbsp;&nbsp;<span class='question Bold'>" +arrRet[1]+ " out of " +arrRet[2]+ " reports are successfully generated & sent.</span><br />");
			            break;
			    default:             // Error
		                DisplayMailLog("&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ "</span><br /><br />");
		                DisplayMailLog("&nbsp;<span class='ErrorMessage Bold'>Process Aborted.</span><br />");
			            break;
			    }
            return getNumeric(arrRet[0]);
		}

	function GenerateNextReport()					
		{	
	        var retVal = ProcessMail.GenerateNextReport();
	        var arrRet = retVal.value.split("|");
	        
	        if(getNumeric(arrRet[0]) == 0)
                DisplayMailLog("...&nbsp;<span class='question'>report generated.</span><br />");
            else DisplayMailLog("...&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ ".</span><br />");
            return getNumeric(arrRet[0]);
		}

	function FetchNextMail()					
		{	
		    var jString = '';
	        var retVal = ProcessMail.FetchNextRecipient();
	        var arrRet = retVal.value.split("|");
			
			switch (getNumeric(arrRet[0])) {
			    case 0:             // Show Report Details
                        jString = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class='question'>" 
                            +arrRet[1]+ ". " 
                            +"Sending mail to " +arrRet[3]+ ( IsBlank(arrRet[4]) ? "" : " &lt;" ) +arrRet[4]+ ( IsBlank(arrRet[4]) ? "" : "&gt;..." ) + "</span>";
                        DisplayMailLog(jString);
			            break;
			    case 9:             // Job Over
		                DisplayMailLog("<br />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class='question Bold'>&nbsp;&nbsp;&nbsp;&nbsp;" +arrRet[1]+ " out of " +arrRet[2]+ " mails are successfully sent.</span><br />");
			            break;
			    default:             // Error
		                DisplayMailLog("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ "</span><br /><br />");
		                DisplayMailLog("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class='ErrorMessage Bold'>Sending Mail Aborted.</span><br />");
			            break;
			    }
            return getNumeric(arrRet[0]);
		}

	function SendNextMail()					
		{	
	        var retVal = ProcessMail.SendNextMail();
	        var arrRet = retVal.value.split("|");
	        
	        if(getNumeric(arrRet[0]) == 0)
                DisplayMailLog("...&nbsp;<span class='question'>mail sent.</span><br />");
            else DisplayMailLog("...&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ ".</span><br />");
            return getNumeric(arrRet[0]);
		}

	function DisplayMailLog(jMsg)
		{	
		    document.body.innerHTML += jMsg;
		}

	    // =====================================================================================
		function back()
			{
				window.close();
			}	
		function pload()
			{
			}

			function getNumeric(textValue) {
			    var numValue;
			    if (textValue == null) return 0;
			    var str = textValue.toString();
			    while (str.substring(0, 1) == '0') str = str.substring(1);
			    numValue = parseFloat(str);
			    if (isNaN(numValue)) numValue = 0;
			    return numValue;
			}
			function IsBlank(str) {
			    var str;
			    var regexp = / /g;
			    str = str.replace(regexp, "");
			    if (str != "") return false;
			    else return true;
			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">&nbsp;Generate Reports&nbsp;</td>
					<td nowrap colspan="2" align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>

				<tr><td colspan='7' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td nowrap width="1%">&nbsp;</td>
					<td width="98%" nowrap colspan='5' class="BorderRight BorderBottom">
						<%						    
						    If intRptTrue > 0 Then Response.Write(Format(RepMail.TotalReports, "##,##0") & IIf(Format(RepMail.TotalReports, "##,##0") > 1, " are", "") & " pending to generate & Send")
						    If intRptTrue > 0 And IntTNATrue > 0 Then Response.Write("&nbsp; <br><h3>+</h3><br>")
						    If IntTNATrue > 0 Then Response.Write(Format(RepMail.TotalTNA, "##,##0") & IIf(Format(RepMail.TotalTNA, "##,##0") > 1, "", "") & " TNA alerts pending to Send")
						%>
					</td>
                    
					<td nowrap width="1%">&nbsp;</td>
				</tr>

				<tr>
					<td colspan='7' align='center' class="NinePx" height="20">
					<%
					    Response.Write("<input id='btnSend' class='InputButtonBorder XXSmall' style='width: 260px;height: 22px' type='button' value='Click here to Generate & Send Reports' name='btnSend' " & IIf(RepMail.TotalReports + RepMail.TotalTNA > 0, "", " disabled ") & " onclick='GenerateAndSendMailCommon()' />")
					%>
					</td>
				</tr>
				<tr><td colspan='7' class='BorderPageBottom NinePx'>&nbsp;</td></tr>
			</table>	
		</form>
	</body>
</html>
