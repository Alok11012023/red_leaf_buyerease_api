<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PINav" CodeFile="PINav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdPIHdr" runat="server">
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
            <td nowrap align="left" colspan="3">Performa Invoice</td>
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
                    strVal = "jsOpenReport(" & Chr(34) & "PI01" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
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
                <%
                    If blnAdd Then
                        Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' onclick='javascript:AddPI()' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;' />")
                    End If
                %>
			</td>
        </tr>
    </table>
    <%
        FillGrid()
    %>
  <table cellspacing='0' cellpadding='1' width='100%' border='0'>
    <tr>
        <td noWrap align='right' width='100%' >
        <%
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' onclick='javascript:BulkAction()' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;' />")
            End If
        %>
            
        </td>
    </tr>
  </table>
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
            Response.Write("</td>")

            Response.Write("<td align='right' valign='top' colspan='3'>")
            Response.Write("</td>")
            Response.Write("</tr>")
        %>
    </table>
    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
    <input type='Submit' id='btnSearchGo' name='btnSearchGo' runat='server' class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; display: none' value='' />
    <input type='Submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; display: none' value='' />
    <input type='hidden' id='hdPerformaInvoice_PO_AddRowID' name='hdPerformaInvoice_PO_AddRowID' />
    <input type='hidden' id='hdPerformaInvoice_PO_AddRowDs' name='hdPerformaInvoice_PO_AddRowDs' />
    <input type='button' id='btnPerformaInvoice_PO_AddRow' name='btnPerformaInvoice_PO_AddRow' onclick='PerformaInvoice_PO_HelpSelected()' style='width: 0px; height: 0px; display:none' />
              
    <%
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
