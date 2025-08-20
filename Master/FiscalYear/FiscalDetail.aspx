<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.FiscalDetail" CodeFile="FiscalDetail.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd"><html xmlns="http://www.w3.org/1999/xhtml">
    <head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
	<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='26'>
					<td nowrap align="left" colspan="3"><a id="Top" class='GroupHead'>&nbsp;Financial Year Details</a></td>
				    <td noWrap align="right">
					    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
				    </td>
				</tr>
				<tr>
					<td noWrap align="left" colspan="2">
                        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td> 
					<td noWrap align="right" colspan="2">
					    <input type="submit" name="btnUpdate" id="btnUpdate" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
					</td>
				</tr>
	    	    <%
	    	        Response.Write("<tr>")
	    	        Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>Year Name&nbsp;</td>")
	    	        Response.Write("<td width='38%' valign='middle' class='BorderRight BorderBottom BorderTop questext2'>")
	    	        Response.Write("<input type='text' name='txtYearname' id='txtYearname' maxlength=15 value='" & Replace(dtYear.Rows(0).Item("YearName"), "'", "&#39;") & "' " & IIf(intmode > 0, "", " readOnly ") & " class='InputNoBorder questext2' style='width:100%' />")
	    	        Response.Write("</td>")
	    	        Response.Write("<td nowrap width='2%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>Code&nbsp;</td>")
	    	        Response.Write("<td width='38%' valign='middle' class='BorderRight BorderBottom BorderTop questext2'>")
	    	        Response.Write("<input type='text' name='txtYearID' id='txtYearID' maxlength=15 value='" & Replace(dtYear.Rows(0).Item("YearID"), "'", "&#39;") & "' readOnly class='InputNoBorder questext2' style='width:100%' />")
	    	        Response.Write("</tr>")

	    	        Response.Write("<tr>")
	    	        Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>Year Opening Date&nbsp;</td>")
	    	        Response.Write("<td width='38%' valign='middle' class='BorderRight BorderBottom BorderTop questext2'>")
	    	        Response.Write(FrontObject.GetC1DateTextHTML("txtFromDate", "hdFromDate", CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("FromDate")), , intmode > 0, True))
	    	        Response.Write("</td>")
	    	        Response.Write("<td nowrap width='2%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>Closing Date&nbsp;</td>")
	    	        Response.Write("<td width='38%' valign='middle' class='BorderRight BorderBottom BorderTop questext2'>")
	    	        Response.Write(FrontObject.GetC1DateTextHTML("txtToDate", "hdToDate", CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("ToDate")), , intmode > 0, True))
	    	        Response.Write("</td>")
	    	        Response.Write("</tr>")
	    	        %>
			</table>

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
