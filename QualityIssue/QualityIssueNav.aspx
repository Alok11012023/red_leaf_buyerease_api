<%@ Page Language="VB" AutoEventWireup="false" CodeFile="QualityIssueNav.aspx.vb" Inherits="BuyerEaseBH.QualityIssueNav" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQualityIssue" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='2'>&nbsp;Quality Issue(s)</td>
            <td nowrap align="right">
                &nbsp;
                <%If intOpenMode <> 1 Then%>
                <input name="btnbck" id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()"
                    type="button" value="Exit" />
                <%End If%>
            </td>
        </tr>
        <tr style="height: 24">
            <td nowrap align='left'>
                &nbsp;Search
                <input id="txtSearch" name="txtSearch" class="InputText" type="text" runat="server" />
                <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;
                    height: 20px" type="button" value="Go" runat="server" />
                <%
                    strValue = "jsOpenReport(" & Chr(34) & "QI018" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                      & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                      & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                      & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                    Response.Write("<input id='btnAdvSearch' name='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                       & " value='Adv Search' onclick='javascript:" & strValue & "' />")
                %>
            </td>
            <td nowrap align='left'>
                <%
                    Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' id='btnPageBack' name='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' id='btnPageNext' name='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                 %>
                <input type='submit' id='btnPageReload' name='btnPageReload' runat='server' value='Refresh' style='width: 0px; height: 0px; visibility: hidden' />
                <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' value='' style='width: 0px; height: 0px; visibility: hidden' />
                &nbsp;
            </td>
            <td nowrap align='right'>
                <%
                    If blnAdd Then
                        strVal = "onclick='jsCallMasterForm(" & Chr(34) & "QualityIssue" & Chr(34) & ");'"
                        Response.Write("<input id='btnQualityIssue' name='btnQualityIssue' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' " & strVal & " type='button' value='Add' />&nbsp;")
                    End If
                    If CommonFxn.GetOption("401094") Then
                        strValue = "jsOpenReport(" & Chr(34) & "QI018" & Chr(34) & ", " & Chr(34) & "401094000" & Chr(34) & ", 0, 0, 0, 0, " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
                        Response.Write("<input id='btnList' name='btnList' class='InputButtonBorder XXSmall' style='width: 70px; height: 20px; margin-right: 2px' type='button' value='Listing' onclick='javascript:" & strValue & "' />")
                    End If
                %>
            </td>
        </tr>
    </table>
    
    <%
        FillGrid()

        Response.Write("<input type='hidden' id='hdBulkActionType' name='hdBulkActionType' />")
        Response.Write("<input type='hidden' id='hdBulkActionParameter' name='hdBulkActionParameter' />")
        Response.Write("<input type='hidden' id='hdBulkUpdateAddParam' name='hdBulkUpdateAddParam' />")
         
        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
        
        Response.Write("<input type='hidden' id='hdStyleID' name='hdStyleID' />")
        
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
