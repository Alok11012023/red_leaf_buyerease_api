<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SelectionCriteria" CodeFile="selectioncriteria.aspx.vb" validateRequest=false %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">    
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
     <%If blnSkipSelection Then%>
     <div align='center' class="questext2Big"><br /><br /><i><img src="../sysImages/loading1.gif" /></i></div>
             <div align='center' class="questext2Big"><br /><br />Please wait....</div>
     <%Else%>
         <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" 
        WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
        VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
		    <%
    DisplayForm()
		    %>

          <%End If %>
		</form>
	</body>
</html>

	