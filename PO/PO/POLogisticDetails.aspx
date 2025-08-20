<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POLogisticDetails" CodeFile="POLogisticDetails.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdPOLogisticHdr" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr class="GroupHead" height="22">
            <td nowrap align="left" colspan="3">&nbsp;<%=strPOTypesDescr%></td>
            <td nowrap align="right">&nbsp;
                <%If intOpenMode <> 1 Then%>
                    <input id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
                <%End If%>
            </td>
        </tr>
        <tr>
            <td valign="middle" nowrap align="left">
                &nbsp;&nbsp;Search
                <input id="TxtSearch" class="InputText" style="width: 100px; height: 24px" type="text" size="11" name="TxtSearch" runat="server" />
                <input id="Buttgo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px" type="button" value="Go" name="Buttgo" runat="server" />
                <%
                    strVal = "jsOpenReport(" & Chr(34) & "009LD" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                         & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                         & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                         & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & Buttgo.ClientID & Chr(34) & ")"
                    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                         & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strVal & "' />")
                %>
            </td>
            <td valign="middle" nowrap align="left">
                <%
                    Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' >")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ") ' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                %>
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px; height: 0px; visibility: hidden;' />
                &nbsp;
            </td>
            <td noWrap align='right' width='22%' >
                <input type='button' id='btnUpdate' name='btnUpdate' value='Update' onclick='javascript:SaveDetails()' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; display: none' />
                &nbsp;
			</td>
        </tr>
    </table>
    <%
        FillGrid()
    %>

     <table cellspacing='0' cellpadding='1' width='100%' border='0'>
		<% If lblErrorMsg.Visible Then %>	
		    <tr>
			    <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
				    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
			    </td>
		    </tr>
		<%end if%>    

        <%
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' colspan='3' class='questext2'>")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            If IsPOApprovalEnabled Then
                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            End If
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")

            Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")
			Response.Write("</td>")

            Response.Write("<td align='right' valign='top' colspan='3'>")
            Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                    & " href='javascript:RestoreFormContent()' class='questext2 XXSmall'>Restore Hidden Components</a>")
            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
            Response.Write("</td>")
            Response.Write("</tr>")
        %>
    </table>
    <div style="display: none">
        <input type="button" id="btnUpTnA" name="btnUpTnA" value="Generate TnA..." runat="server" />
        <input type="submit" id="btnUpAddActivity" name="btnUpAddActivity" value="Add..." runat="server" />
	    <input type="button" id="btnUpReviseTnA" name="btnUpReviseTnA" value="Revise TnA..." runat="server" />
    </div>
    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
    <input type='Submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px; display: none' value='' />

    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
        Height="170px" Width="200px" 
        WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
        VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
        UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
        ClientOnAfterClose="HideC1Calendar">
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
