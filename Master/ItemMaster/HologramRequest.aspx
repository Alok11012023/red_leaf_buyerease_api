<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.HologramRequest"
    CodeFile="HologramRequest.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <title>Hologram Request</title>
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">
        var POIndex_Expand = '';
        var rows = '<%=dtItem.Rows.Count%>';               

        function SelectAllChk(checked) {
            for (var i = 0; i < rows; i++)
                SetValueByID('chkPO_' + i, 'chk', checked);
        }

        function SelectAllChkItem(checked, ItemCount, POID) {
            for (var i = 0; i < ItemCount; i++)
                SetValueByID('chk' + POID + '_' + i, 'chk', checked);
        }
       
        function ValidateSelection() {            
            var rowsSelected = false;
            for(var i = 0 ; i < rows; i++)
            {
                if (GetValueByID('chkPO_' + i,'nchk') > 0)
                {
                    rowsSelected = true;
                    break;
                }
            }
            if(!rowsSelected)
            {
                alert('Please select atleast one record to proceed.');
                return false;
            }
            return true;
        }
        
        function BuildSaveString() {
            var str = '';
            for (var i = 0; i < rows; i++)
                if (GetValueByID('chkPO_' + i, 'chk'))
                    str = str + (IsBlank(str) == false ? ',' : '') + GetValueByID('chkPO_' + i);

            SetValueByID('hdSaveString', '', str);

            if (IsBlank(str)) {
                alert('Please select atleast one record to proceed.');
                return false;
            }
            return true;
        }
    </script>
    <table cellspacing='0' cellpadding='0' style="position: fixed; top: 0px; left: 0px;
        z-index: 1000; background-color: white;" width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;Hologram Request&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>                 
            </td>
        </tr>
        <tr style="height: 28px;">
            <td nowrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
           
                &nbsp;Search
                <input id="txtSearch" class="InputText" type="text" style="width: 80px; height: 20px"
                    name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <%
                    sValue = "jsOpenReport(" & Chr(34) & "HologramRequest" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                        & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                %>
                <input id="btnRefresh" class="InputNoButtonBorder" style="width: 0px; height: 0px;
                    visibility: hidden;" type="button" value="" name="blnRefresh" onclick="javascript:RefreshData()" />
                <input id="btnRefresh1" class="InputNoButtonBorder" style="width: 0px; height: 0px;
                    visibility: hidden;" type="button" value="" name="blnRefresh1" runat="server" />
            </td>
            <td nowrap colspan='2' width='66%' align='left'>
                <% If True Then
                        'If CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0 Then
                        Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                        Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                        If intTotalPages > 1 And intSelectedPage > 0 Then
                            Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                            Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick=' GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        'End If
                        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
               End If %>
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                    style='width: 0px; height: 0px; visibility: hidden' />
                <input type='button' runat='server' id='btnView' name='btnView' value='View' style='width: 0px;
                    height: 0px; visibility: hidden' />
                &nbsp;
                <asp:label id="lblMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
            </td>
            <td nowrap width='12%' align='right' style="padding-right:10px;"> 
                <input type="submit" id="btnUpdate" runat="server" value="Update to Item"  onclick="javascript: return BuildSaveString();" class='InputButtonBorder XXSmall' style="height:20px;"/>
                <input type="submit" id="btnRemove" runat="server" value="Remove" onclick="javascript: return BuildSaveString();" class='InputButtonBorder XXSmall' style="height:20px; display:none;"/>
            </td>
        </tr>
    </table>
    <div style='margin-top: 52px; background-color: white; z-index: 999;'>
        <%
            FillGrid()
        %>
    </div>
    <input type="hidden" id="hdTnAPending_Save" name="hdTnAPending_Save" value="" />
    <input type="hidden" id="hdTnAPending_Mode" name="hdTnAPending_Mode" value="0" />    
    <input type="hidden" id="hdTnAPending_IsAdvSearch" name="hdTnAPending_IsAdvSearch" value="0" /> 
    <input type="hidden" id="hdSaveString" name="hdSaveString" value="" runat="server"/>
    <input type="hidden" id="hdRemoveString" name="hdRemoveString" value=""/>
    <%  Response.Write("<input type='hidden' id='hdTnAPending_ScrollPosY' name='hdTnAPending_ScrollPosY' />")
        Response.Write("<input type='hidden' id='hdTnAPending_ScrollPosX' name='hdTnAPending_ScrollPosX' />")
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(Replace(Request("hdParam"), "$", "'"))) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(Request("hdParamText"))) & "' />")
    %>

    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="True"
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
