<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOInvoiceNAV"
    CodeFile="VPOInvoiceNAV.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <script type="text/javascript">
        function jsInvoiceCallForm(jRootPath, jGenID, jType1, jType2, jType3) {

            switch (jGenID) {

                case 'NewInvoiceAddEntry':
                    window.open(jRootPath + "/Shipping/VPOInvoiceAddEntry.aspx?OptionID=" + jType1 + "&VPOItemHdrID=" + jType2 + "&pRowID=" + jType3 + "");
                    break; 
                case 'NewInvoiceEntry':
                    window.open(jRootPath + "/Shipping/VPOInvoiceEntry.aspx?OptionID=" + jType1 + "&AssoType=" + jType2 + "&pRowID=" + jType3 + "");
                    break;
                case 'GeneralInvoiceAddEntry':
                    window.open(jRootPath + "/Shipping/GeneralAddEntry.aspx?OptionID=" + jType1 + "&VPOItemHdrID=" + jType2 + "&pRowID=" + jType3 + "");
                    break;
                case 'GeneralInvoiceEntry':
                    window.open(jRootPath + "/Shipping/GeneralInvoiceEntry.aspx?OptionID=" + jType1 + "&intmode=" + jType2 + "&pRowID=" + jType3 + "");
                    break;
                default:
                    break;
            }
            return;
        }

</script>
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='3'>
                &nbsp;Invoice Navigation
            </td>
        </tr>
        <tr style="height: 24">
            <td nowrap align='center' width='20%'>
                &nbsp;Search
                <input id="txtSearch" class="InputText" type="text" style="width: 80px; height: 20px"
                    name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <%
                    sValue = "jsOpenReport(" & Chr(34) & "VPO_InvoiceNav" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
             & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
             & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
             & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                        & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                %>
               <%-- <input id="btnRefresh" class="InputNoButtonBorder" style="width: 0px; height: 0px;
                    visibility: hidden;" type="button" value="" name="blnRefresh" runat="server" />--%>
            </td>
            <td nowrap align='center' width='50%'>
                <%
                    'If CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0 Then
                    Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    'End If
                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                %>
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                    style='width: 0px; height: 0px; visibility: hidden' />
                <input type='button' runat='server' id='btnView' name='btnView' value='View' style='width: 0px;
                    height: 0px; visibility: hidden' />
                &nbsp;
            </td>
            <td nowrap align='right' valign='top' width='30%'>
                <div style="text-align: right; width: auto; display: inline-block;">
                    <cc1:C1Menu ID="mnuPOReports" runat="server" Orientation="Horizontal" WindowCollisionDetection="true"
                        ExpandDelay="500" CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold"
                        ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/"
                        UseEmbeddedVisualStyles="false" />
                </div>
            </td>
            <!--td nowrap width='1%' align='right' valign='top'>&nbsp;</td-->
        </tr>
    </table>
    <%FillGrid()%>
    <!---------------------------------------------------------->

    <% If lblErrorMsg.Visible Then%>
        <table>
            <tr>
                <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                        ForeColor="Red"></asp:Label>&nbsp;
                </td>
            </tr>
        </table>
        <%End If%>

    <input type="hidden" name="hdChkDelInvoice" id="hdChkDelInvoice" />
    <input type="submit" id="btnRefreshFromChild" name="btnRefreshFromChild" style="visibility: hidden" />
    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
    <!-- ----------------------------------------------------------------------- -->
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
