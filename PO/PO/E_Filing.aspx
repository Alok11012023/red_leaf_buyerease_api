<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EFiling"
    CodeFile="E_Filing.aspx.vb" %>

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
    <title>E-Filing</title>
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">
        var POIndex_Expand = '';
        var POCount = '<%=dtPO.Rows.Count%>';

        function UploadEncl(ContextType, ContextID, EnclType, chkIsImportant, POID, rowIndex) {
            var sParam = ContextID + '|0';
            SetValueByID('hdCallBackFunc', '', ContextType + '|' + POID + '|' + rowIndex);
            SetValueByID('hdTnAPending_ScrollPosY', '', document.scrollingElement.scrollTop);
            SetValueByID('hdTnAPending_ScrollPosX', '', document.scrollingElement.scrollLeft);
            jsShowUploadExpress(ContextType, sParam, '', '301061000', 'btnRefresh', '', 'E', EnclType, '1', GetValueByID(chkIsImportant, 'nchk'));            
        }

        function changeImportance(pRowID, IsImportant) {
            if (AjaxObj == null) return;
            AjaxObj.ChangeEnclImportance(pRowID, IsImportant ? 1 : 0);
        }

        function UploadEnclForMultipleContextID(ContextType, EnclType) {
            var ContextIDs = '';
            for (var i = 0; i < POCount; i++) {
                if (GetValueByID('chkPO_' + i, 'chk'))
                    ContextIDs += (IsBlank(ContextIDs) == false ? ',' : '') + GetValueByID('chkPO_' + i);
            }
            if (IsBlank(ContextIDs)) {
                alert('Please select atleast one PO.');
                return;
            }
            SetValueByID('hdCallBackFunc', '', ContextType + '||');
            SetValueByID('hdTnAPending_ScrollPosY', '', document.scrollingElement.scrollTop);
            SetValueByID('hdTnAPending_ScrollPosX', '', document.scrollingElement.scrollLeft);
            jsShowUploadExpress(ContextType, ContextIDs + '|0', '', '301061000', 'btnRefresh', '', 'E', EnclType,'1');
        }

        function UploadEnclForMultipleContextID_Item(ContextType, EnclType, ItemCount, POID, rowIndex) {
            var ContextIDs = '';
            for (var i = 0; i < ItemCount; i++) {
                if (GetValueByID('chk' + POID + '_' + i, 'chk'))
                    ContextIDs += (IsBlank(ContextIDs) == false ? ',' : '') + GetValueByID('chk' + POID + '_' + i);
            }
            if (IsBlank(ContextIDs)) {
                alert('Please select atleast one Item.');
                return;
            }
            SetValueByID('hdCallBackFunc', '', ContextType + '|' + POID + '|' + rowIndex);
            jsShowUploadExpress(ContextType, ContextIDs + '|0', '', '301061000', 'btnRefresh', '', 'E', EnclType, '1');
        }

        function SelectAllChk(checked) {            
            for (var i = 0; i < POCount; i++)
                SetValueByID('chkPO_' + i, 'chk', checked);
        }

        function SelectAllChkItem(checked, ItemCount, POID) {
            for (var i = 0; i < ItemCount; i++)
                SetValueByID('chk' + POID + '_' + i, 'chk', checked);
        }

        function ExpandPO(iRow, POID, refresh) {
            if (refresh == undefined) refresh = false;

            var td = GetObjectByID('tdPOExpand_' + iRow);
            if (!IsBlank(td.innerHTML) && !refresh) {
                td.innerHTML = '';
                SetAttributeByID('trPOExpand_' + iRow, '', 'display', 'none');
                SetAttributeByID('imgPO_Expand_' + iRow, '', 'src', '../sysImages/Plus.gif');
            }
            else {
                SetAttributeByID('trPOExpand_' + iRow, '', 'display', '');
                td.innerHTML = "<img alt='loading...' src='../sysImages/loading.gif'/>";
                PageMethods.LoadSKUDetails(POID, iRow, LoadSKUDetails_OnSuccess, LoadSKUDetails_OnFailure);
            }
        }

        function LoadSKUDetails_OnSuccess(sResult, sUserContext, sMethodName) {
            var arr = sResult.split('~');
            var iRow = arr[0];
           
            GetObjectByID('tdPOExpand_' + iRow).innerHTML = arr[1];
            SetAttributeByID('trPOExpand_' + iRow, '', 'display', '');
            SetAttributeByID('imgPO_Expand_' + iRow, '', 'src', '../sysImages/Minus.gif');
        }

        function LoadSKUDetails_OnFailure(sResult, sUserContext, sMethodName) {}

        function ExpandPOItem(iRow, POItemDtlID, refresh) {
            if (refresh == undefined) refresh = false;

            var td = GetObjectByID('tdPOItemExpand_' + POItemDtlID);
            if (!IsBlank(td.innerHTML) && !refresh) {
                td.innerHTML = '';
                SetAttributeByID('trPOItemExpand_' + POItemDtlID, '', 'display', 'none');
                SetAttributeByID('imgPOItem_Expand_' + POItemDtlID, '', 'src', '../sysImages/Plus.gif');
            }
            else {
                SetAttributeByID('trPOItemExpand_' + POItemDtlID, '', 'display', '');
                td.innerHTML = "<img alt='loading...' src='../sysImages/loading.gif'/>";
                PageMethods.LoadActivityDetails(POItemDtlID, iRow, LoadActivityDetails_OnSuccess, LoadActivityDetails_OnFailure);
            }
        }

        function LoadActivityDetails_OnSuccess(sResult, sUserContext, sMethodName) {
            var arr = sResult.split('~');
            var POItemDtl = arr[0];
            GetObjectByID('tdPOItemExpand_' + POItemDtl).innerHTML = arr[1];
            SetAttributeByID('trPOItemExpand_' + POItemDtl, '', 'display', '');
            SetAttributeByID('imgPOItem_Expand_' + POItemDtl, '', 'src', '../sysImages/Minus.gif');
        }

        function LoadActivityDetails_OnFailure(sResult, sUserContext, sMethodName) {}               

    	function RefreshData() {
    	    var a = GetValueByID('hdCallBackFunc').split('|');
    	    
    	    if (a[0] == '11')
    	        ExpandPO(a[2], a[1], true);
    	    else if (a[0] == '41')
    	        ExpandPOItem(a[2], a[1], true);
    	    else
    	        SetAttributeByID('<%=btnRefresh1.ClientID%>', '', 'click');
    	}
    </script>
    <table cellspacing='0' cellpadding='0' style="position: fixed; top: 0px; left: 0px;
        z-index: 1000; background-color: white;" width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;E-Filing&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>
                <input type="button" id="btnUpdate" name="btnUpdate" value="Update" style="width: 0px;
                    height: 0px; visibility: hidden;" runat="server" />&nbsp;
                 <input type="submit" id="btnNotApplicable" name="btnNotApplicable" value="Not Applicable" style="width: 0px;
                    height: 0px; visibility: hidden;" runat="server" />&nbsp;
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
                    sValue = "jsOpenReport(" & Chr(34) & "EFiling" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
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
                <label id="lblMsg" name="lblMsg" runat="server" style="color: Red; font-weight: bold;"
                    visible="false">
                </label>
            </td>
            <td nowrap width='12%' align='right'>              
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
    <input type="hidden" id="hdCboFilter" name="hdCboFilter" value="1" runat="server"/>
    <input type="hidden" id="hdCallBackFunc" name="hdCallBackFunc" value=""/>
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
