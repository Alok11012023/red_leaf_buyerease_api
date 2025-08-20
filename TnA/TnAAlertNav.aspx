<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnAAlertNav"
    CodeFile="TnAAlertNav.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">
        function Bind_pRowID() {
            var tbl = GetObjectByID('tblTnAAlertHdr');
            var sVal='';
            for (i = 0; i < tbl.rows.length; i++) {
                if (GetValueByID('chkTnATempHdrSelect_' + i,'nchk') == 1)
                    sVal = sVal + (sVal != ''?',':'') + GetValueByID('hdTnAAlertHdrpRowID_' + i);
            }
            if (IsBlank(sVal)) {
                alert('Please select atleast one record.');
                return false;
             }
            SetValueByID('hdDeletepRowIDList', '', sVal);
            return true;
        }

        function toggle_CloseBtn(td, index) {
            if (td.innerHTML == 'Open') {
                td.innerHTML = "<input type='button' value='Close Now' onclick=javascript:CloseNow(" + index + ") />";
            }
            else if (td.innerHTML != 'Closed') {
            td.innerHTML = 'Open';
            }
    }

    function CloseNow(index) {
        if (confirm('Are you sure to change the status of these activities from Open to Close?')) {
            SetValueByID('hdCloseRecordID', '', GetValueByID('hdTnAAlertHdrpRowID_' + index));
            SetAttributeByID('<%=btnClose.ClientID %>', '', 'click');            
        }
    }

    </script>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;TnA Alert History&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>
            </td>
        </tr>
        <tr style="height: 24px;">
            <td nowrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
            <label id="lblMsg" name="lblMsg" runat="server" style="color: Red; font-weight: bold;"
                    visible="false">
                </label>
            </td>
            <td nowrap colspan='2' width='66%' align='left'>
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
				            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
				            <input type='button' runat='server' id='btnView' name='btnView' value='View' style='width: 0px;height: 0px; visibility:hidden' />
					        &nbsp; 
            </td>
            <td nowrap width='12%' align='right'>
                <% If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") AndAlso blnDelete Then%>
                <input type="submit" id="btnDelete" name="btnDelete" title="Delete" class="InputButtonBorder XXSmall" onclick="return Bind_pRowID()"
                    style="width: 70px; height: 20px;" runat="server" value="Delete" />
                <% End If%>
                <% If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") AndAlso blnGenerate Then%>
                <input type="submit" id="btnGenerate" name="btnGenerate" title="Generate New TnA Alert List" class="InputButtonBorder XXSmall"
                    style="width: 70px; height: 20px;" runat="server" value="Generate" />
                <% End If%>
                &nbsp;
            </td>
        </tr>
    </table>
    <%
        FillGrid()
    %>
    <input type="submit" id="btnClose" name="btnClose" value="Close" class='InputButtonBorder XXSmall' style="width:0px; height:0px; display:none;" runat="server" />
    <input type="hidden" id="hdDeletepRowIDList" name="hdDeletepRowIDList" value="" />
    <input type="hidden" id="hdCloseRecordID" name="hdCloseRecordID" runat="server" value="" />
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
