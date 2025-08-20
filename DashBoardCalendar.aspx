<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.DashBoardCalendar" CodeFile="DashBoardCalendar.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrDashBoardCalendar" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="javascript:pload();" style="margin: 0 0 0 0">    
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID ="smCalendar" runat="server"></asp:ScriptManager>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" style="height:24">
					   <td nowrap align="left" colspan='2'>&nbsp;Electronic Data Interchange</td>
				    </tr>
                      <tr>
                       <td style="width:10%">
                        Filter
                        </td>
                        <td style="width:90%" align="center">
                            <asp:UpdatePanel ID="pnlUpdateCal" runat="server">
                                <ContentTemplate>
                                     <asp:Panel runat="server" ID="pnlMain" Height="600" Width="600">
                                     <br />
                                        <span runat="server" id="spnMain"></span>
                                        <div runat="server" id="divHidden" style='display:none'>
                                            <asp:HiddenField runat="server" ID="hdHeight" />
                                            <asp:HiddenField runat="server" ID="hdWidth" />
                                            <asp:HiddenField runat="server" ID="hdEnable" />
                                            <asp:HiddenField runat="server" ID="hdMode" />

                                            <asp:HiddenField runat="server" ID="hdCurrentDate" />
                                            <asp:HiddenField runat="server" ID="hdDisplayDate" />
                                            <asp:HiddenField runat="server" ID="hdSelectedValue" />

                                            <asp:HiddenField runat="server" ID="hdSPName" />
                                            <asp:HiddenField runat="server" ID="hdSPParam" />
    
                                            <asp:HiddenField runat="server" ID="hdConfigParam" />
                                            <asp:HiddenField runat="server" ID="hdBaseURL" />
                                            <asp:HiddenField runat="server" ID="hdAddValue" />
                                        </div>
                                        <input type="submit" name="btnReload" id="btnReload" value="" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px" />
                                    </asp:Panel>
                                </ContentTemplate>
                            </asp:UpdatePanel>
                        </td>
                    </tr>
			 </table>
		</form>
	</body>
</html>
