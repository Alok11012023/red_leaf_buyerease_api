<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.DefaultNew" CodeFile="default.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrDefault" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
	<link href="Styles.css" rel="stylesheet" type="text/css">
</head>
<body onload="pload()" style="margin: 10 0 10 0">
    <form id="Form1" method="post" runat="server" onSubmit="return ValidateForm()">
		<%If blnProceedWithLogin Then%>
             <div align='center' class="questext2Big"><br /><br /><i>Please wait while your request is redirected....</i></div>
       <%Else%>
		<table align='center' width='300' border='0' cellpadding='1' cellspacing='0'>
            <tr class='GroupHead SmallCaps' style='height:24px'>
                <td nowrap colspan='3' align='left'>&nbsp;Configuration&nbsp;</td>
            </tr>

            <tr id="trErrorMessage" runat="server" style='height:24px'>
                <td id="tdErrorMessage" runat="server" colspan='3' align='justify' class="GroupBorderLeft GroupBorderRight ErrorMessage">&nbsp;</td>
            </tr>

            <tr id="trForm" runat="server">
                <td nowrap colspan='3' align='center' valign="top" class="GroupBorderLeft GroupBorderRight GroupBorderBottom questetx2">
                    <table width="100%" border="0" cellspacing="0" cellpadding="3">
                        <tr class='silver' style='height:24px'>
                            <td nowrap colspan='4' align='left' class='questext2 Bold'>&nbsp;Database&nbsp;</td>
                        </tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;Server&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtDBServer" name="txtDBServer" type="text" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;Database&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtDBName" name="txtDBName" type="text" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;User ID&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtDBUser" name="txtDBUser" type="password" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;Password&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtDBPassword" name="txtDBPassword" type="password" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>

                        <tr class='silver' style='height:24px'>
                            <td nowrap colspan='4' align='left' class='BorderTopSilver questext2 Bold'>&nbsp;Access Path&nbsp;</td>
                        </tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;HTTP&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtGlobalWebPath" name="txtGlobalWebPath" type="text" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;FTP&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtFTPPath" name="txtFTPPath" type="text" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>

                        <tr class='silver' style='height:24px'>
                            <td nowrap colspan='4' align='left' class='BorderTopSilver questext2 Bold'>&nbsp;Domain&nbsp;</td>
                        </tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;Server&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtServerDomain" name="txtServerDomain" type="text" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;User ID&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtServerUserName" name="txtServerUserName" type="password" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>
						<tr>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
							<td nowrap width="1%" align="left" class="BorderTop BorderRight">&nbsp;Password&nbsp;</td>
							<td nowrap width="97%" align="left" class="BorderTop">
                                <input id="txtServerPassword" name="txtServerPassword" type="password" class="InputNoBorder questext2" style="width: 98%" runat="server" />	
                            </td>
							<td nowrap width="1%" align="left" class="BorderTop">&nbsp;&nbsp;&nbsp;</td>
						</tr>

                        <tr class='yellow' style='height:32px'>
                            <td nowrap colspan='2' align='left' class='BorderTopSilver'>&nbsp;</td>
                            <td nowrap colspan='2' align='left' class='BorderTopSilver questext2'>
							    <input name="btnConnect" id="btnConnect" runat="server" class="InputButtonBorder SmallCaps" type="submit" value=" Connect " style="width:100px; height: 24px" accessKey="C" />													</td>
                            </td>
                        </tr>
                    </table>
                </td>
            </tr>
		</table>
        <%End If %>
        <input type="hidden" id="hdTimeDiff" name="hdTimeDiff" />
    </form>
  </body>
</html>
