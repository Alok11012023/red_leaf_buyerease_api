<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionPlanCalendar" CodeFile="InspectionPlanCalendar.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrInspectionPlanCalendar" runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="javascript:pload();" style="margin: 0 0 0 0">    
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID ="smCalendar" EnablePageMethods = "true" runat="server"></asp:ScriptManager>
             <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" style="height:24">
				    <td nowrap align="left" colspan='2'>&nbsp;<asp:Literal ID="ltlFormCaption" runat="server" />&nbsp;</td> 
			    </tr>
                <tr>
					<td colspan='2'>&nbsp;</td> 
				</tr>
                <tr>
                    <td style="width:35%" valign="top" class="BorderRightSilver" >
                        <table cellspacing ='5' cellpadding='2' width='100%' border='0'>
                            <tr>
                                <td width="100%" colspan="2">
                                    <%
                                        DisplaySelectionCriteria()
                                    %>
                                </td>
                            </tr>
                            <!--- Buttons ------------------------>
                            <tr>
                                <td nowrap align="left" width = "2%" valign = "middle" class = "questext2">&nbsp;
                                    <input type = "button" id = "btnReset" name = "btnReset" value = "Reset" onclick = "javascript:jsReset_All();" class = "InputButtonBorder XXSmall" style = "WIDTH: 80px; HEIGHT: 20px" />
                                </td>
	                            <td nowrap align="right" width = "98%" valign="middle" class = "questext2">
                                    <input type = "button" id = "btnApply" name = "btnApply" value = "Apply" onclick = "javascript:AddMonth(0);" class = "InputButtonBorder XXSmall" style = "WIDTH: 80px; HEIGHT: 20px" />
	                            </td>
                            </tr>
                        </table>
                    </td>
                    <td style="width:65%" align="center" valign = "top">
                        <asp:UpdatePanel ID="pnlUpdateInspCalendar" runat="server">
                            <ContentTemplate>
                                <asp:Panel runat="server" ID="pnlMain" Height="600" Width="600">
                                    <span runat="server" id="spnMain"></span>
                                    <input type='hidden' id = 'hdMode' name ='hdMode' runat = 'server' />
                                    <input type='hidden' id = 'hdCurrentDate' name ='hdCurrentDate' runat = 'server' />
                                    <input type='hidden' id = 'hdAddValue' name ='hdAddValue' runat = 'server' />
                                    <input type='hidden' id = 'hdParamIDs' name ='hdParamIDs' />
                                    <input type='hidden' id = 'hdParamDs' name ='hdParamDs' />
                                    <input type='hidden' id = 'hdParamQry' name ='hdParamQry' />
                                    <input type='hidden' id = 'hdActivityConfig' name ='hdActivityConfig' />
                                    <input type="submit" name="btnReload" id="btnReload" value="" runat="server" class="InputButtonBorder XXSmall" style="WIDTH:0px; HEIGHT:0px;visibility:hidden" />
                                </asp:Panel> 
                            </ContentTemplate>
                            <Triggers>
                                <asp:AsyncPostBackTrigger ControlID="btnReload" EventName="ServerClick"/>
                            </Triggers>
                        </asp:UpdatePanel>
                    </td>
                </tr>
			 </table>     
		</form>
	</body>
</html>
