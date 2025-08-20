<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EDINavX" CodeFile="EDINavX.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="javascript:pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		  <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" style="height:24">
					    <td nowrap align="left" colspan='2'>&nbsp;Electronic Data Interchange</td>
					    <td nowrap align="right">
						    <%if intOpenMode <> 1 then%>
							    <input type="button" id="btnbck" name="btnbck" value="Home" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:home()" />&nbsp;
						    <%end if%>	
					    </td>
				    </tr>

				    <tr>
                        <td align='left' valign='middle' nowrap width="10%" class='questext2 BorderLeftSilver'>
                            &nbsp;Profile:&nbsp;
						    <asp:dropdownlist id="cboProfileType" AutoPostBack="True" runat="server" Font-Size="X-Small" Font-Bold="true" Width="140px" Height="22" TabIndex='1'></asp:dropdownlist>
                            <input id="hdDateFrom" name="hdDateFrom" runat="server" type="hidden" />
                            <input id='hdDateTo' name='hdDateTo' runat='server' type='hidden' />
						    <%
						        If Not cboProfileType.Visible Then Response.Write("<span class='Bold'>" & cboProfileType.SelectedItem.Text & "</span>")
						    %>
                        </td>
                        <td nowrap style="width:25%"  align='left' class='questext2 BorderLeft BorderRight'>
                            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                                <tr>
                                    <%
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>&nbsp;&nbsp;&nbsp;For the Period from &nbsp;</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>")
                                        Response.Write(FrontObject.GetC1DateTextHTML("txtDateFrom", "hdDateFrom2", IIf(String.IsNullOrEmpty(hdDateFrom.Value), Request("StartDate"), hdDateFrom.Value)))
                                        Response.Write("</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>&nbsp;Till&nbsp;</td>")
                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>")
                                        Response.Write(FrontObject.GetC1DateTextHTML("txtDateTo", "hdDateTo2", hdDateTo.Value))
                                        Response.Write("</td>")

                                        Response.Write("<td nowrap width='1%'  align='left' valign='middle' class='questext2'>")
                                        Response.Write("&nbsp;&nbsp;<input type=radio id='rdShowFilter' name='rdShowFilter' value='0' " & IIf(intFilter = 0, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdShowFilter[0], document.Form1.hdShowFilter)' TabIndex='133' />")
                                        Response.Write("<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdShowFilter[0], document.Form1.hdShowFilter)' />Show All</a>")
                                        Response.Write("&nbsp;")
                                        Response.Write("<input type=radio id='rdShowFilter' name='rdShowFilter' value='1' " & IIf(intFilter > 0, " checked ", "") & " onclick='javascript:SetRadioLabel(document.Form1.rdShowFilter[1], document.Form1.hdShowFilter)' TabIndex='133' />")
                                        Response.Write("<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdShowFilter[1], document.Form1.hdShowFilter)' />Show Pending Task only</a>")
                                        Response.Write("<input type='hidden' id='hdShowFilter' name='hdShowFilter' value='" & intFilter & "' />")
                                        Response.Write("</td>")
                                    %>
                                    <td nowrap width='1%'  align='left' valign='middle' class='questext2'>&nbsp;&nbsp;
                                        <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" tabindex='6' />
                                        &nbsp;&nbsp;
                                    </td>
                                    <td nowrap width='94%'  align='left' valign='middle' class='questext2'>&nbsp;&nbsp;</td>
                                </tr>
                            </table>
                        </td>						     

                        <td nowrap style="width:25%" align='right' class='questext2 BorderLeftSilver BorderRightSilver'>
                             <input type="button" name="btnMap" id="btnMap" value="Auto Map" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='2'  />&nbsp;
		                     <input type="button" name="btnProcess" id="btnProcess" value="Auto Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='3' />&nbsp;
		                     <input type="button" name="btnSkip" id="btnSkip" value="Auto Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='3' />&nbsp;
                        </td>
				    </tr>                    
				  </table>
				  <%FillGrid%>               				
			    <!---------------------------------------------------------------------------->
                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
			    <input type='hidden' id = 'hdDtlID'  name='hdDtlID'/>
			    <input type='text' name = 'hdDtl' id = 'hdDtl' style='WIDTH: 0px; HEIGHT: 0px'/>			    
			    <!-- -------------------------------------------------------------------------->
                <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
				        Height="170px" Width="200px" 
				        WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
				        VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
				        UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
				        ClientOnAfterClose="HideC1Calendar">
		        </cal1:C1Calendar>
		</form>
	</body>
</html>
