<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ReportConfigureRights" CodeFile="ReportConfigureRights.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>  
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr class="GroupHead" style="height: 22px">
            <td nowrap width='2%' colspan="2" style="height: 22px">Report Configuration Users</td>
            <td align="right">
                <%Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:CloseME()'/>")%>
            </td>
        </tr>
        <tr style="height: 24px">
            <td nowrap width='1%' align="left" class="questext2">&nbsp;Search&nbsp;</td>
            <td nowrap width='1%' align="left" class="questext2">
                <input type="text" id="txtSearch" name ="txtSearch" class="InputText" runat="server" />
                <input type="button" id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px" value="Go" runat="server" />
                <%
                    strValue = "javascript:jsOpenReport(" & Chr(34) & "071A" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                    Response.Write("<input type='button' id='btnAdvSearch' name='btnAdvSearch' value='Adv Search' onclick='" & strValue & "' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' />")
                %>
                </td>
                <td nowrap align="center" class="questext2">
					<%
                    Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
					Response.Write("<input type='hidden' id='hdSelectedCol' name='hdSelectedCol' value='" & intSelectedColPage & "'/>")
					%>  
				    <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px; height: 0px; visibility: hidden' />
                    <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
                  </td>
                </tr>
            </table>
    <!------------------------------------------------------------------------------->
    <%
        FillGrid()
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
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
