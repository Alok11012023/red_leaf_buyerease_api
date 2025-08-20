<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.DataSplit" CodeFile="DataSplit.aspx.vb" %>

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
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">
        function OpenDataSplitEntry(sMode) {
            var sHtlm = '';
            if (AjaxObj == null) return;
            sHtml = DataSplit.GetNewEntryFormHTML().value;
            SetValueByID('dvNewEntryForm', 'html', sHtml);
            jsC1Window_ShowWithOutUrl('c1Window1', '', 'Add Path ...', 0, false, false, 420, 180);
            ValidatePath();
        }
        function ValidatePath(submit) {
            var sVal, drive, base, sub, arr ;
            if (AjaxObj == null) return;
            drive = GetValueByID('cboDrive', 'cbo');
            base = GetValueByID('txtBaseFolder', '');
            if (base == '') {
                alert('Base Folder can not be blank');
                SetAttributeByID('txtBaseFolder','','focus');
                return false;
            }
            sub = GetValueByID('txtSubFolder', '');
            if (sub == '') {
                alert('Sub Folder can not be blank');
                SetAttributeByID('txtSubFolder', '', 'focus');
                return false;
            }

            SetValueByID('tdFullPath', 'html', drive + base + '\\' + sub + '\\');

            if (submit == true) {
                sVal = DataSplit.ValidatePath(drive, base, sub).value;
                arr = sVal.split('#');
                alert(arr[0]);
                if (arr[1] == "0")
                    return false;
                return true;
            }        
        }

        function callSubmit() {
            if (ValidatePath(true) == true)
                window.location.href = window.location.href;
        }
    </script>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;Data Split Configuration&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>
               
            </td>
        </tr>
        <tr style="height:24px;">
            <td nowrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
            </td>
            <td nowrap colspan='2' width='66%' align='left'>              
                &nbsp;
            </td>
            <td nowrap width='12%' align='right'>
                <%
                    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
                        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='OpenDataSplitEntry(1)' type='button' value='Add' name='btnAdd'>&nbsp;")
                    End If
                %>
                &nbsp;
            </td>
        </tr>
    </table>
    <%
        FillGrid()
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

    <cw1:C1Window ID="c1Window1" runat="server" StartPosition="Manual" AllowMove="True"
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
        <ContentTemplate>
           <div id ="dvNewEntryForm" name="dvNewEntryForm"></div>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
