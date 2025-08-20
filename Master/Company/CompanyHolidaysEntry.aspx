<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CompanyHolidaysEntry" CodeFile="CompanyHolidaysEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
    </head>
<body onload="pload()" style="margin: 0 0 0 0">
	<form id="Form1" method="post" runat="server">
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr class="GroupHead" height="22">
				<td noWrap align="left"><a name="Top">&nbsp;Holiday(s) Details</a>&nbsp;</td>
				<td noWrap align="right">
					<input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" TabIndex='76' />&nbsp;
				</td>
			</tr>
    		<tr>    
				    <td noWrap align="left" class="BorderBottom">
				        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				    </td>
				    <td noWrap align="right" colspan="3" class="BorderRight BorderBottom">&nbsp;
					    <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex ='71' />
				    </td>
			</tr>	
            <tr>
                    <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;Date<sup>*</sup>&nbsp;</td>
					<td class="BorderRight BorderBottom" >
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtDate", "hdDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt")), , intMode > 0, True))
						%>
					</td>    			    
	           </tr>
                <tr>
			        <td width='1%' nowrap align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Description<sup>*</sup>&nbsp;</td>
			        <td width='59%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>
						<%
						    Response.Write("<input id='txtHolidayDescr' name='txtHolidayDescr' type='text' value='" & Replace(dtHdr.Rows(0).Item("HolidayDescr"), "'", "&#39;") & "' class='InputNoBorder questext2' maxlength='50' style='width:100%' TabIndex='3' />")
						%>
		            </td>
	            </tr>
           </table> 
	        <table cellspacing="0" cellpadding="0" width="100%" border="0">
			    <tr><td colspan="6" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td></tr>
	        </table>
            <asp:ScriptManager ID="ScriptManager1" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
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
