<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnAPending"
    CodeFile="TnAPending.aspx.vb" %>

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
    <title>TnA Pending Activity List</title>
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <script type="text/javascript" language="javascript">

        function TnAPending_SetActualDate(iRow, Group, IsTwoDate) {
            var sDt, sVal = "";
            sDt = "CompleteDate_" + Group + iRow;
            sVal = GetValueByID("hd" + sDt);
            if (sVal == '') sVal = GetSystemDateV5(0);
            SetValueByID("txt" + sDt, '', sVal);
            SetValueByID("hd" + sDt, '', sVal);
            if (IsTwoDate) {
                sDt = "CompleteDate0_" + Group + iRow;
                sVal = GetValueByID("hd" + sDt);
                if (sVal == '') sVal = GetSystemDateV5(0);
                SetValueByID("txt" + sDt, '', sVal);
                SetValueByID("hd" + sDt, '', sVal);
            }
        }

        function callSubmit() {
            Save_hdTnAPending(0);
            SetValueByID('hdTnAPending_ScrollPosY', '', document.scrollingElement.scrollTop);
            SetValueByID('hdTnAPending_ScrollPosX', '', document.scrollingElement.scrollLeft);
            SetAttributeByID('btnUpdate', '', 'click');
        }
        function Save_hdTnAPending(CalledFrom) {
            var i = 0, sVal = '', j = 0;
            j = GetValueByID('hdTnAPending_RowsCount');
            for (i = 0; i < j; i++) {

                // CalledFrom = 0-Save, 1-Process
                if (CalledFrom == 0 && IsBlank(GetValueByID('hdCompleteDate_' + i)) && IsBlank(getRemarks(i)) && IsBlank(GetValueByID('hdExpectedDate_' + i)))
                    continue;
                else if (CalledFrom == 1 && !GetValueByID('chkSelect_' + i, 'chk'))
                    continue;

                if (sVal != '') sVal = sVal + '|~!'
                sVal = sVal + GetValueByID('hdTnAIDList_' + i) + '~' +
                    GetValueByID('hdTempIDList_' + i) + '~' +
                    GetValueByID('chkCompleteDate_' + i, 'nchk') + '~' +
                    GetValueByID('hdCompleteDate_' + i) + '~' +
                    (CalledFrom == 0 ? getRemarks(i) + '###' + getSelectedRemark(i) : getRemarks(i) + '###' + getSelectedRemark(i)) + '~' +
                    GetValueByID('hdExpectedDate_' + i) + '~' +
                    GetValueByID('hdTnAPending_POItemDtlIDList_' + i) + '~' +
                    GetValueByID('hdTnAPending_ActivityID_' + i) + '~' +
                    GetValueByID('hdTnAPending_IsTestReport_' + i) + '~' +
                    GetValueByID('hdTnAPending_POItemHdrIDList_' + i) + '~' +
                    GetValueByID('hdTnAPending_RowGroupNo_' + i) + '~' +
                    GetValueByID('hdCompleteDate0_' + i);
            }
            SetValueByID('hdTnAPending_Save', '', sVal);
        }

        function callNotApplicable() {
            Save_hdTnANotApplicable();
            SetValueByID('hdTnAPending_ScrollPosY', '', document.scrollingElement.scrollTop);
            SetValueByID('hdTnAPending_ScrollPosX', '', document.scrollingElement.scrollLeft);
            SetAttributeByID('btnNotApplicable', '', 'click');
        }
        function Save_hdTnANotApplicable() {
            var i = 0, sVal = '', j = 0;
            j = GetValueByID('hdTnAPending_RowsCount');
            for (i = 0; i < j ; i++) {

                if (!GetValueByID('chkSelect_' + i, 'chk'))
                    continue;
                if (GetValueByID('chkSelect_' + i, 'chk') && IsBlank(getSelectedRemark(i))) {
                    alert("Please Enter Remarks for Not Applicable.");
                    return false;
                }
                if (sVal != '') sVal = sVal + '|~!'
                sVal = sVal + GetValueByID('hdTnAIDList_' + i) + '~' +                   
                    getSelectedRemark(i);
            }
            SetValueByID('hdTnAPending_Save', '', sVal);
        }

        function getRemarks(iRow) {
            var i, sVal = '';
            var tblRemarks = GetObjectByID('tblRemarks' + iRow);
            for (i = 0; i < tblRemarks.rows.length; i++) {
                // if new row and no remark entered.
                if (IsBlank(GetValueByID('hdTnAPending_Remarks_pRowID_' + iRow + '_' + i)) && IsBlank(GetValueByID('txtTnAPending_Remarks_' + iRow + '_' + i, ''))) continue;

                if (sVal != '') sVal = sVal + '!|!'
                sVal = sVal + GetValueByID('hdTnAPending_Remarks_pRowID_' + iRow + '_' + i) + '|';
                sVal = sVal + GetValueByID('rdTnAPending_Remarks_' + iRow + '_' + i, 'nchk') + '|';
                sVal = sVal + GetValueByID('txtTnAPending_Remarks_' + iRow + '_' + i, '') + '|';
                sVal = sVal + GetValueByID('hdTnAPending_Remarks_UserID_' + iRow + '_' + i, '')+ '|';
                sVal = sVal + GetValueByID('hdTnAPending_Remarks_' + iRow + '_' + i, '');
            }
            return sVal;
        }

        function getSelectedRemark(iRow) {
            var i;
            var tblRemarks = GetObjectByID('tblRemarks' + iRow);
            for (i = 0; i < tblRemarks.rows.length; i++)
                if (GetValueByID('rdTnAPending_Remarks_' + iRow + '_' + i, 'chk'))
                    return GetValueByID('txtTnAPending_Remarks_' + iRow + '_' + i, '');
        }

        function onDateChange(iRow, id, isExpected) {
            if (IsBlank(GetValueByID('txtCompleteDate_' + iRow)) && IsBlank(GetValueByID('txtCompleteDate0_' + iRow)))
                SetValueByID('chkCompleteDate_' + iRow, 'chk', false);

            var oDt = GetObjectByID("txtCompleteDate_" + iRow);
            ValidatingDateField(oDt, 0, 'hdCompleteDate_' + iRow, 0, 0);
            //NextActivityTargetDtValidation(iRow);
        }

        function onDateChange0(iRow) {
            if (IsBlank(GetValueByID('txtCompleteDate0_' + iRow)) && IsBlank(GetValueByID('txtCompleteDate_' + iRow)))
                SetValueByID('chkCompleteDate_' + iRow, 'chk', false);

            var oDt = GetObjectByID("txtCompleteDate0_" + iRow);
            ValidatingDateField(oDt, 0, 'hdCompleteDate0_' + iRow, 0, 0);
        }

        function AddNewRemark(iRow, showRadio) {
            var tblRemarks = GetObjectByID('tblRemarks' + iRow);
            var j = tblRemarks.rows.length;
            var objRow = tblRemarks.insertRow(j);
            var objCell = objRow.insertCell(0);
            objCell.innerHTML = "<input type='radio' id = 'rdTnAPending_Remarks_" + iRow + "_" + j + "' name='rdTnAPending_Remarks_" + iRow + "' title='Select to update this remark in TnA' checked='true' style='display:" + (showRadio ? '' : 'none') + "'/>" +
                                " <input type='hidden' id='hdTnAPending_Remarks_pRowID_" + iRow + "_" + j + "' name='hdTnAPending_Remarks_pRowID_" + iRow + "_" + j + "' value=''/>" +
                                " <input type='hidden' id='hdTnAPending_Remarks_UserID_" + iRow + "_" + j + "' name='hdTnAPending_Remarks_UserID_" + iRow + "_" + j + "' value='<%=CommonFxn.User.ID%>'/>";
            objCell = objRow.insertCell(1);
            objCell.innerHTML = "<textArea class='questext2' id = 'txtTnAPending_Remarks_" + iRow + "_" + j + "' name='txtTnAPending_Remarks_" + iRow + "_" + j + "' ></textArea>";
            //SetAttributeByID('txtTnAPending_Remarks_' + iRow + '_' + GetObjectByID('tblRemarks' + iRow).rows.length, '', 'focus');
        }

        function OnRemarkChange(iRow, j) {
            var rowsCount = GetValueByID('hdTnAPending_RowsCount');
            var rowNo = GetValueByID('hdTnAPending_RowGroupNo_' + iRow);

            // Change for each Row Group
            for (i = iRow + 1; i < rowsCount; i++) {
                if (GetValueByID('hdTnAPending_RowGroupNo_' + i) != rowNo) return;
                SetValueByID('txtTnAPending_Remarks_' + i + '_' + j, 'html', GetValueByID('txtTnAPending_Remarks_' + iRow + '_' + j, 'html'));
            }
        }

        function OnActualBoxChange(iRow, IsTwoDate) {
            TnAPending_SetActualDate(iRow, '', (IsTwoDate > 0 ? true:false));
        }

        function Process() {
            if (!isRecordSelected()) {
                alert('Pleae select atleast one record.');
                return false;
            }
            //SetValueByID('hdTnAPending_ScrollPos', '', document.body.scrollTop);
            Save_hdTnAPending(1);
            return true;
        }

        function isRecordSelected() {
            var i, rowsCount;
            rowsCount = GetValueByID('hdTnAPending_RowsCount');
            for (i = 0; i < rowsCount; i++)
                if (GetValueByID('chkSelect_' + i, 'nchk') == 1) return true;
            return false;
        }

        function ExpandRow(iRow) {
            var html = '';
            if (AjaxObj == null) return;

            jsC1Window_ShowWithOutUrl('c1WinControl', '', 'SKU Details ...', 1, false, false, 580, 300, true);
            html = TnAPending.LoadSKUDetails(GetValueByID('hdTnAIDList_' + iRow)).value;
            SetValueByID('dvSKUDetails', 'html', html);
        }

        function OnSelectChange(iRow) {
            var rowsCount = GetValueByID('hdTnAPending_RowsCount');
            var rowNo = GetValueByID('hdTnAPending_RowGroupNo_' + iRow);

            // Change for each Row Group
            for (i = iRow; i < rowsCount; i++) {
                if (GetValueByID('hdTnAPending_RowGroupNo_' + i) != rowNo) return;
                SetValueByID('chkSelect_' + i, 'chk', GetValueByID('chkSelect_' + iRow, 'chk'));
            }
        }

        function NextActivityTargetDtValidation(iRow) {
            if (IsBlank(GetValueByID('hdTnAPending_NxATargetDt_List_' + iRow))) return;
            var sDt = '', arr = '';
            arr = GetValueByID('hdTnAPending_NxATargetDt_List_' + iRow).split(',');
            for (i = 0; i < arr.length; i++) {
                if (compareDateV5(arr[i], GetValueByID('txtCompleteDate_' + iRow), 0) < 0) {
                    alert("Revise Target date is greater than Target Date (" + arr[i] + ") of Next TnA Activity!");
                    SetValueByID('txtCompleteDate_' + iRow, '', '');
                    SetAttributeByID('txtCompleteDate_' + iRow, '', 'focus', '');
                    return;
                }
            }
        }

        function onChangeFxn(CalledFrom, iRow, j, iCanProcess) {
            var isExpanded, Group;
            var rowsCount = GetValueByID('hdTnAPending_RowsCount');
            var rowNo = GetValueByID('hdTnAPending_RowGroupNo_' + iRow);
            Group = '';

            switch (CalledFrom) {
                case 1: //ExpandRow
                    isExpanded = GetValueByID('hdTnAPending_RowExpandStatus_' + iRow);
                    SetValueByID('hdTnAPending_RowExpandStatus_' + iRow, '', (isExpanded == 0 ? 1 : 0));
                    break;
                case 6: //onDateChange - Expected Delivery Dt
                    ValidatingDateField(GetObjectByID("txtExpectedDate_" + Group + iRow), 0, 'hdExpectedDate_' + Group + iRow, 0, 0);

                    if (!IsBlank(GetValueByID('txtExpectedDate_' + Group + iRow)) && compareDateByID('hdTnAPending_LDelDt_' + Group + iRow, 'txtExpectedDate_' + Group + iRow, 0) > -1) {
                        alert('Expected Delivery Date can not be Less than or Equal to Latest Delivery date.');
                        SetValueByID('txtExpectedDate_' + Group + iRow, '', '');
                    }
                    break;
            }

            // Change for each Row Group
            //for (i = iRow; i < rowsCount; i++) {
            i = iRow;
            if (GetValueByID('hdTnAPending_RowGroupNo_' + i) != rowNo) return;

            switch (CalledFrom) {
                case 0:  //OnSelectChange                  
                    //                        SetValueByID('chkSelect_' + i, 'chk', GetValueByID('chkSelect_' + iRow, 'chk'));
                    break;
                case 1: //ExpandRow
                    SetAttributeByID('trTnAPendingRow_' + i, '', 'display', (isExpanded == 0 ? '' : 'none'));
                    break;
                case 2: //Is Actual Check Box Change
                    if (GetValueByID('chkCompleteDate_' + iRow, 'chk') == true)
                        TnAPending_SetActualDate(i, Group);
                    SetValueByID('chkCompleteDate_' + i, 'chk', GetValueByID('chkCompleteDate_' + iRow, 'chk'));
                    break;
                case 3: //Remark Selection Change
                    //                        SetValueByID('rdTnAPending_Remarks_' + i + '_' + j, 'chk', GetValueByID('rdTnAPending_Remarks_' + iRow + '_' + j, 'chk'));
                    //                        Group = '';
                    break;
                case 4: //OnRemarkTextChange
                    //SetValueByID('txtTnAPending_Remarks_Group' + i + '_' + j, 'html', GetValueByID('txtTnAPending_Remarks_Group' + iRow + '_' + j));
                    //Group = '';
                    break;
                case 5: //onDateChange - Actual Dt
                    SetValueByID('hdCompleteDate_' + i, '', GetValueByID('hdCompleteDate_' + iRow));
                    SetValueByID('txtCompleteDate_' + i, '', GetValueByID('txtCompleteDate_' + iRow));

                    if (IsBlank(GetValueByID('txtCompleteDate_' + iRow)))
                        SetValueByID('chkCompleteDate_' + i, 'chk', false);

                    ValidatingDateField(GetObjectByID("txtCompleteDate_" + i), 0, 'hdCompleteDate_' + i, 0, 0);
                    break;
                case 6: //onDateChange - Expected Delivery Dt
                    SetValueByID('hdExpectedDate_' + i, '', GetValueByID('hdExpectedDate_' + iRow));
                    SetValueByID('txtExpectedDate_' + i, '', GetValueByID('txtExpectedDate_' + iRow));
                    break;
                case 7: //Add New Remark
                    //                        var tblRemarks = GetObjectByID('tblRemarks' + i);
                    //                        var j = tblRemarks.rows.length;
                    //                        var objRow = tblRemarks.insertRow(j);
                    //                        var objCell = objRow.insertCell(0);
                    //                        objCell.innerHTML = "<input type='radio' id = 'rdTnAPending_Remarks_" + i + "_" + j + "' " + (Group==''?"onchange='onChangeFxn(3," + i + "," + j +")'" :'') + " name='rdTnAPending_Remarks_" + Group + i + "' title='Select to update this remark in TnA' checked='true' style='display:" + (iCanProcess == 1 ? '' : 'none') + "'/>" +
                    //                                " <input type='hidden' id='hdTnAPending_Remarks_pRowID_" + i + "_" + j + "' name='hdTnAPending_Remarks_pRowID_" + i + "_" + j + "' value=''/>";
                    //                        objCell = objRow.insertCell(1);
                    //                        objCell.innerHTML = "<textArea class='questext2' id = 'txtTnAPending_Remarks_" + i + "_" + j + "' name='txtTnAPending_Remarks_" + i + "_" + j + "'" + (Group == '' ? "onchange='onChangeFxn(4," + i + "," + j + ")'" : '') + " ></textArea>";
                    break;
                default:
            } //switch

            //} //For
        } //function


        function FillTotalSKUCount() {
            var rowsCount = GetValueByID('hdTnAPending_RowsCount');
            var rowNo = GetValueByID('hdTnAPending_RowGroupNo_0');
            var count = 0, GroupID = 0;
            var arr;
            for (i = 0; i < rowsCount; i++) {
                //                if (GetValueByID('hdTnAPending_RowGroupNo_' + i) == rowNo) {
                //                    count++;
                //                }
                //                else {
                arr = GetValueByID('hdTnAIDList_' + i).split(',')
                SetValueByID('tdTnAPendingSKU_' + i, 'html', arr.length);
                //SetAttributeByID('imgTnAPending_Expand_' + (i - count), '', 'display', (count > 1 ? '' : 'none'));
                //SetAttributeByID('tdTnAPendingSKU_' + (i - count), '', 'cursor', (count > 1 ? 'Pointer' : ''));
                SetAttributeByID('tdTnAPendingSKU_' + i, '', 'title', 'Open SKU Details');
                //SetAttributeByID('tdTnAPendingSKU_' + (i - count), '', 'color', (count > 1 ? 'blue' : 'black'));
                //SetAttributeByID('tdTnAPendingSKU_' + (i - count), '', 'fontWeight', (count > 1 ? 'bold' : 'normal'));
                GroupID++;
                count = 1;
                //                }
                rowNo = GetValueByID('hdTnAPending_RowGroupNo_' + i);
            }
            //SetValueByID('tdTnAPendingSKU_' + (i - count), 'html', count);
        }

        function OnFilterChange() {
            SetValueByID('hdCboFilter', '', GetValueByID('cboFilter'));
            SetAttributeByID('btnPageReload','','click','');
        }

        function CallForm(jGenID, jRowID, jType, jType2, jType3)
		{		
			switch (jGenID) {
            	case 'POTnAWIZ':
            		    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POTnAWizard.aspx?OptionID="+jType+"&POItemDtlRowID="+jRowID+"&POTnARowID=" + jType2 + "","_blank");
            			break;				
			        }
			return;
    	}
    </script>
    <table cellspacing='0' cellpadding='0' style="position: fixed; top: 0px; left: 0px;
        z-index: 1000; background-color: white;" width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;TnA Pending Activities&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>
                <% If Not blnProcessed AndAlso blnProcessRight Then%>
                <input type="submit" id="btnProcess" name="btnProcess" value="Process" class="InputTopButton"
                    style="width: 60px; height: 22px" onclick="return Process()" runat="server" />
                <% End If%>
                
                <%  
                    Response.Write("&nbsp;<input class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnExit' id='btnExit' />")
                    ' Preload Images
                    Response.Write("<img id='imgTnAPending_Expand' name='imgTnAPending_Expand' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/sysImages/DownArrow.gif' style='display:none;' />")
                    Response.Write("<img id='imgTnAPending_Expand' name='imgTnAPending_Expand' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/sysImages/RightArrow.gif' style='display:none;' />")
                %>
                <input type="button" id="btnUpdate" name="btnUpdate" value="Update" style="width: 0px;
                    height: 0px; visibility: hidden;" runat="server" />&nbsp;
                 <input type="submit" id="btnNotApplicable" name="btnNotApplicable" value="Not Applicable" style="width: 0px;
                    height: 0px; visibility: hidden;" runat="server" />&nbsp;
            </td>
        </tr>
        <tr style="height: 28px;">
            <td nowrap colspan='3' width='22%' align='left' valign='middle' class='questext2'>
            &nbsp;Show
            <select id="cboFilter" name="cboFilter" class="questext2" onchange='javascript:OnFilterChange()'>
            <option value="0" selected>All</option>
            <option value="1">Pending</option>
            <option value="2">Processed</option>
            </select>
                &nbsp;Search
                <input id="txtSearch" class="InputText" type="text" style="width: 80px; height: 20px"
                    name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <%
                    sValue = "jsOpenReport(" & Chr(34) & "TnAPending" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                        & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                %>
                <input id="btnRefresh" class="InputNoButtonBorder" style="width: 0px; height: 0px;
                    visibility: hidden;" type="button" value="" name="blnRefresh" runat="server" />
            </td>
            <td nowrap colspan='2' width='66%' align='left'>
                <%  'If blnProcessRight Then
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
                %>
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
                <%                    
                    Response.Write("<input id='btnDownload' class='InputButtonBorder XXSmall' style='width:100px;height: 20px' onclick='window.open(" & Chr(34) & "TnAPending.aspx?OptionID=" & strOptionID & "&OpenMode=1&TempHdrID=" & strTempHdrID & "&LoadUserSelection=" & IIf(Trim(Request("hdParam")) <> "", 1, 0) & Chr(34) & ")' type='button' value='Download Excel' name='btnDownload'>&nbsp;")
                    If blnNotApplicable Then Response.Write("<input id='btnNotApplicable1' class='InputButtonBorder XXSmall' style='width:90px;height: 20px' onclick='callNotApplicable()' type='button' value='Not Applicable' name='btnNotApplicable1'>&nbsp;")
                    If Not blnProcessed Then Response.Write("<input id='btnSave' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='callSubmit()' type='button' value='Save' name='btnSave'>&nbsp;")
                %>
                <% If blnProcessRight AndAlso Not blnProcessed Then%>
                <input type="submit" id="btnClose" name="btnClose" value="Close" onclick="return confirm('Are you sure to change the status of these activities from Open to Close?');" class='InputButtonBorder XXSmall'
                    style="width: 70px; height: 20px;" runat="server" />&nbsp;
                <% End If%>
                &nbsp;
            </td>
        </tr>
    </table>
    <div style='margin-top: 52px; background-color: white; z-index: 999;'>
        <%
            FillGrid()
        %>
    </div>
    <%--<input type="hidden" id="hdTnAPending_RowsCount" name="hdTnAPending_RowsCount" value="0"
        />--%>
    <input type="hidden" id="hdTnAPending_Save" name="hdTnAPending_Save" value="" />
    <input type="hidden" id="hdTnAPending_Mode" name="hdTnAPending_Mode" value="0" />    
    <input type="hidden" id="hdTnAPending_IsAdvSearch" name="hdTnAPending_IsAdvSearch" value="0" /> 
    <input type="hidden" id="hdCboFilter" name="hdCboFilter" value="0" runat="server"/>
    <%  Response.Write("<input type='hidden' id='hdTnAPending_ScrollPosY' name='hdTnAPending_ScrollPosY' />")
        Response.Write("<input type='hidden' id='hdTnAPending_ScrollPosX' name='hdTnAPending_ScrollPosX' />")
        'Response.Write("<input type='hidden' id='hdTnAPending_IsAdvSearch' name='hdTnAPending_IsAdvSearch' value= ''/>")
        'Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(Replace(Request("hdParam"), "$", "'"))) & "' />")
        'Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(Request("hdParamText"))) & "' />")
    %>
    <input type='hidden' id='hdParam' name='hdParam' runat="server" />
    <input type='hidden' id='hdParamText' name='hdParamText' runat="server" />

    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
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
        <ContentTemplate>
            <div id='dvSKUDetails' name='dvSKUDetails'>
            </div>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
    <script type="text/javascript">
        function FillETD() { 
        <%= strETDScript %>        
        }
    </script>
</body>
</html>
