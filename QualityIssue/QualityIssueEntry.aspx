<%@ Page Language="VB" AutoEventWireup="false" CodeFile="QualityIssueEntry.aspx.vb" Inherits="BuyerEaseBH.QualityIssueEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="HdrQuality" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
    <%
        DisplayData()
    %>
    <input type="button" id="btnSubmit" name="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px; display: none" tabindex='72' />
    <input type="button" id="btnSaveComments" name="btnSaveComments" value="Update" runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px; display: none" tabindex='72' />
    <span style="display:none">
        <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red" ></asp:Label>
    </span>
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
  
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
        <CaptionButtons>
            <CollapseExpandButton Visible="False"></CollapseExpandButton>
            <CloseButton Visible="True"></CloseButton>
            <Icon Visible="False"></Icon>
            <MaximizeButton Visible="False"></MaximizeButton>
            <MinimizeButton Visible="False"></MinimizeButton>
            <PinButton Visible="False"></PinButton>
            <ReloadButton Visible="False"></ReloadButton>
        </CaptionButtons>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
