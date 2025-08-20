// ============= Constants ========================================================================
//------ Constants ------//
var tblMoreParam = null;
var MoreParam_Cols = 3;
var MoreParam_Mode = 0;
var MoreParam_Records = 0;
var MoreParam_Heading_Rows = 0;
var MoreParam_ListIndex = -1;

function MoreParam_setVars(iMode, iScreenType) {
    MoreParam_Mode = iMode;
}

function MoreParam_InitVars(sGroupType) {
    tblMoreParam = GetObjectByID('MoreParam_Table_' + sGroupType);
    MoreParam_Records = getNumeric(GetValueByID('hdMoreParam_Records' + sGroupType));
    MoreParam_ListIndex = getNumeric(GetValueByID('hdMoreParam_ListIndex' + sGroupType));
    MoreParam_Heading_Rows = 0;
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function MoreParam_SetIndex(sGroupType, iNewIndex) {
    MoreParam_InitVars(sGroupType);
    if (iNewIndex >= MoreParam_Records) return;
    if (iNewIndex == MoreParam_ListIndex) return;
    MoreParam_ListIndex = iNewIndex; SetValueByID('hdMoreParam_ListIndex' + sGroupType, '', MoreParam_ListIndex);
    jsTableSelectRow(tblMoreParam, iNewIndex, MoreParam_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MoreParam_addItem(sGroupType, sObjectID, sObjectDescr, sObjType, sOptions, sAdditionalSetting, sAddOnInfo, iValue, sValue1, sValue2, sParamHdrID, sParamDtlID, sRowID) {
    MoreParam_InitVars(sGroupType);
    if (tblMoreParam == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, aVal, objCell, IsHead, bCanEdit;

    iRow = MoreParam_Records;
    objRow = tblMoreParam.insertRow(iRow);
    MoreParam_Records++; SetValueByID('hdMoreParam_Records' + sGroupType, '', MoreParam_Records);
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    sRowID = SetDefault(sRowID, '');
    if (IsBlank(sRowID)) sRowID = 'New_' + sGroupType + '_' + iRow;

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    // -- Get Setting ------------------------------------------
    sAdditionalSetting = SetDefault(sAdditionalSetting, '');
    i = getInteger(sAdditionalSetting);
    bCanEdit = (MoreParam_Mode > 0 && i > 10);
    // ---------------------------------------------------------

    for (i = 0; i < MoreParam_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                // sHTML = "<span class='questext2'>" + (iRow - MoreParam_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML = "&nbsp;";
                sHTML += "<input type='hidden' id='hdMoreParam_ObjectID" + sGroupType + "_" + iRow + "' name='hdMoreParam_ObjectID" + sGroupType + "_" + iRow + "' value='" + sObjectID + "' />"
                    + "<input type='hidden' id='hdMoreParam_AdditionalSetting" + sGroupType + "_" + iRow + "' name='hdMoreParam_AdditionalSetting" + sGroupType + "_" + iRow + "' value='" + sAdditionalSetting + "' />"
                    + "<input type='hidden' id='hdMoreParam_ParamHdrID" + sGroupType + "_" + iRow + "' name='hdMoreParam_ParamHdrID" + sGroupType + "_" + iRow + "' value='" + sParamHdrID + "' />"
                    + "<input type='hidden' id='hdMoreParam_ParamDtlID" + sGroupType + "_" + iRow + "' name='hdMoreParam_ParamDtlID" + sGroupType + "_" + iRow + "' value='" + sParamDtlID + "' />"
                    + "<input type='hidden' id='hdMoreParam_RowID" + sGroupType + "_" + iRow + "' name='hdMoreParam_RowID" + sGroupType + "_" + iRow + "' value='" + sRowID + "' />";
                // objCell.style.display = "none";
                break;

            case 1:     //  Descr
                if (bCanEdit > 0) {
                    sHTML = "<input type='text' id='txtMoreParam_ObjectDescr" + sGroupType + "_" + iRow + "' name='txtMoreParam_ObjectDescr" + sGroupType + "_" + iRow + "' "
                    + " " + ((bCanEdit > 0) ? "" : " readonly ") + " value='" + sObjectDescr + "' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                }
                else
                    sHTML = "<span class='questext2'>" + sObjectDescr + "</span>";
                if (sObjType == 'RDL_DSR_ICO' && !IsBlank(sAddOnInfo)) {
                    aVal = sAddOnInfo.split("|");
                    if (aVal.length > 1 && !IsBlank(aVal[0]) && !IsBlank(aVal[1])) {
                        sHTML += "<img src='" + aVal[1] + "' alt='" + aVal[0] + "' />&nbsp;<span class='questext2'>" + aVal[0] + "</span>";
                    }
                }
                // if(bCanEdit < 1) objCell.style.backgroundColor = TABLE_HEADING_COLOR;
                break;

            case 2:     //  Create Object
                sHTML = jsMoreParam_CreatObject(sGroupType, sObjType, sOptions, sAddOnInfo, getInteger(iValue), sValue1, sValue2, MoreParam_Mode, iRow);
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
       // objCell.noWrap = "nowrap";
        iWidth = ((i < 1) ? "1%" : "40%");
        sAlign = ((i < 1) ? "right" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i > 0) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "MoreParam_SetIndex('" + sGroupType + "'," + iRow + ");"); 	//-- assign listindex --//
}

// ================================================================================================

// ============= Create Objects ===================================================================
function jsMoreParam_CreatObject(sGroupType, sObjType, sOptions, sAddOnInfo, iValue, sValue1, sValue2, iMode, iRow) {
    var sHTML = '', sHTML2 = '', sObjName = '', sOnChange = '',  sVal = '', aElement = '', aItemList = '';
    if (sGroupType == null || sGroupType == undefined || IsBlank(sGroupType)) return "&nbsp;"
    if (sObjType == null || sObjType == undefined || IsBlank(sObjType)) return "&nbsp;"
    sObjName = "MoreParam_Option" + sGroupType + "_" + iRow;

    switch (sObjType) {
        case 'TXT' :            // TextBox
            sHTML = "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:96%;' />";
            break;

        case 'TXTM':            // TextBox Area
            sHTML = "<textarea id='txt" + sObjName + "' name='txt" + sObjName + "' rows='4' cols='150' class='InputBorder questext2' "
                + " style='background-color: transparent;width:96%'  " + ((iMode > 0) ? "" : " readonly ") + " >" + sValue1 + "</textarea>";
            break;

        case 'RDL':            // Radio List
            sHTML = jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', '', true);
            break;

        case 'RDL_TXT':            // Radio List With Text
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='2%' align='left' valign='middle' class='BorderRightSilver'>";
            sHTML += jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', '', true);
            sHTML += "</td>";
            sHTML += "<td width='98%' align='left' valign='middle'>";
            sHTML += "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:98%;' />";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;

        case 'RDL_TXTIN':            // Radio List In Text
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='2%' align='left' valign='middle' class='BorderRightSilver'>";
            sOnChange = "javascript:jsMoreParam_SetRadioOptionToText('" + sObjName + "','##VALUE##')";
            sHTML += jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', sOnChange, true);
            sHTML += "</td>";
            sHTML += "<td width='98%' align='left' valign='middle'>";
            sHTML += "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:98%;' />";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;

        case 'RDL_TXT2':            // Radio List With 2 Text
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='2%' align='left' valign='middle' class='BorderRightSilver'>";
            sHTML += jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', '', true);
            sHTML += "</td>";
            sHTML += "<td width='48%' align='left' valign='middle' class='BorderRightSilver'>";
            sHTML += "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:98%;' />";
            sHTML += "</td>";
            sHTML += "<td width='48%' align='left' valign='middle'>";
            sHTML += "<input type='text' id='txt" + sObjName + "_2' name='txt" + sObjName + "_2' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue2 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:98%;' />";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;

        case 'RDL_DSR':                 // Radio List With Description
        case 'RDL_DSR_HD':              // Radio List With Description
        case 'RDL_DSR_ICO':             // Radio List With Icon + Description 
            if (sObjType == 'RDL_DSR_HD') {
                sOnChange = "javascript:jsMoreParam_SetPackingCartonRadio('" + sObjName + "','##VALUE##')";
            }
            else {
                sOnChange = "javascript:jsMoreParam_SetRadioDescrToText('" + sObjName + "','##VALUE##')";
            }
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='100%' align='left' valign='middle'>";
            sHTML += jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', sOnChange, true, 2);
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "<tr id='tr" + sObjName + "_Msg' name='tr" + sObjName + "_Msg' style='display:" + (IsBlank(sValue2) ? "none" : "") + ";'>";
            sHTML += "<td id='td" + sObjName + "_Msg' name='td" + sObjName + "_Msg' width='100%' align='left' valign='middle' class='ErrorMessage Bold'>";
            sHTML += sValue2 + "&nbsp;";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;

        case 'RDL_DSR_TXT':            // Radio List With Description and Text
            sOnChange = "javascript:jsMoreParam_SetRadioDescrToText('" + sObjName + "','##VALUE##')";
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='2%' align='left' valign='middle' class='BorderRightSilver'>";
            sHTML += jsBuildRadioListString(sObjName, sOptions, iValue, iMode, "1%", true, '', sOnChange, true, 2);
            sHTML += "</td>";
            sHTML += "<td width='98%' align='left' valign='middle'>";
            sHTML += "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:98%;' />";
            sHTML += "</td>";
            sHTML += "</tr>";

            sHTML += "<tr id='tr" + sObjName + "_Msg' name='tr" + sObjName + "_Msg' style='display:" + (IsBlank(sValue2) ? "none" : "") + ";'>";
            sHTML += "<td id='td" + sObjName + "_Msg' name='td" + sObjName + "_Msg' width='100%' colspan='2' align='left' valign='middle' class='ErrorMessage Bold'>";
            sHTML += sValue2 + "&nbsp;";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;

        case 'RDL_COLOR_CODE':            // Radio List With Color Code
            sHTML = '', sHTML2 = '';
            sOnChange = "javascript:SetRadioLabelByID('rd" + sObjName + "','hd" + sObjName + "','##VALUE##')";
            aItemList = sOptions.split("|");

            sHTML = "<table name='rdl" + sObjName + "' id='rdl" + sObjName + "' class='questext2' cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>";
            sHTML += "<tr>";
            for (i = 0; i < aItemList.length; i++) {
                aElement = aItemList[i].split("~");
                if (aElement.length < 2 || IsBlank(aElement[0]) || IsBlank(aElement[1])) continue;

                sVal = strTrans(sOnChange, "##VALUE##", "" + aElement[1] + "");
                sHTML += "<td rowspan='2' nowrap width='1%' align='right' valign='top' >";
                sHTML += "<input type='radio' id='rd" + sObjName + "_" + aElement[1] + "' name='rd" + sObjName + "' "
                    + " value='" + aElement[1] + "' " + ((allTrim(aElement[1]) == iValue) ? " checked " : "") + " "
                    + " onclick=" + sVal + " " + ((iMode > 0) ? "" : " disabled ") + " />";
                sHTML += "</td>";

                sHTML += "<td colspan='2' align='left' valign='top'>";
                sHTML += "<a class='questext' id='anc" + sObjName + "_" + aElement[1] + "' name='anc" + sObjName + "' "
                    + " href=" + sVal + " " + ((iMode > 0) ? "" : " disabled ") + " >" + aElement[0] + "</a>&nbsp;";
                sHTML += "</td>";

                sHTML2 += "<td nowrap align='right' valign='top' class='questext2' style='background-color: " + ((aElement.length > 3 && !IsBlank(aElement[3])) ? aElement[3] : "transparent") + ";'>&nbsp;&nbsp;</td>";
                sHTML2 += "<td nowrap align='left' valign='top' class='questext2'>&nbsp;" + ((aElement.length > 2 && !IsBlank(aElement[2])) ? aElement[2] : "&nbsp;") + "</td>";
                
            }
            sHTML += "</tr>";
            sHTML += "<tr>" + sHTML2 + "</tr>";
            sHTML += "</table>";
            sHTML += "<input type='hidden' name='hd" + sObjName + "' id='hd" + sObjName + "' value='" + iValue + "' />";
            break;

        case 'IMG_TXT':            // Image With TextBox
            if (IsBlank(sAddOnInfo)) return "&nbsp;";
            sHTML = "<table cellpadding='0' cellspacing='0' style='width:100%; background-Color:transparent;'>"
            sHTML += "<tr>";
            sHTML += "<td nowrap width='6%' align='right' valign='middle' class='BorderRightSilver'> ";
            sHTML += "<img id='img" + sObjName + "' name='img" + sObjName + "' "
                + " src='" + jRootPath + "/sysImages/" + sAddOnInfo + "' style='cursor: pointer; width:99%;' />&nbsp;";
            sHTML += "</td>";
            sHTML += "<td nowrap width='1%' align='left' valign='middle' class='BorderRightSilver'>";
            sHTML += "<input type='text' id='txt" + sObjName + "' name='txt" + sObjName + "' maxlength=4 "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue1 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:40px;' />";
            sHTML += "</td>";
            sHTML += "<td nowrap width='93%' align='left' valign='middle'>";
            sHTML += "<input type='text' id='txt" + sObjName + "_2' name='txt" + sObjName + "_2' "
                + " " + ((iMode > 0) ? "" : " readonly ") + " value='" + sValue2 + "' "
                + " class='InputNoBorder questext2' style='background-color: transparent; width:100%;' />";
            sHTML += "</td>";
            sHTML += "</tr>";
            sHTML += "</table>";
            break;
        default:
            sHTML = "&nbsp;"
            break;
    }
    return sHTML
}

// ================================================================================================

// ============= Save =============================================================================
function MoreParam_Save(sGroupType, sObjType) {
    MoreParam_InitVars(sGroupType);
    var i, str = '', sKey='', sAllKeys ='', strFldSep = "!~|";
    str = GetValueByID('hdQRItemDetails_MoreParameters_Save');
    for (i = MoreParam_Heading_Rows; i < MoreParam_Records; i++) {

        if (IsBlank(GetValueByID("hdMoreParam_ObjectID" + sGroupType + "_" + i)) && getInteger(GetValueByID("hdMoreParam_AdditionalSetting" + sGroupType + "_" + i)) > 0) {
            sKey = '|' + GetValueByID("txtMoreParam_ObjectDescr" + sGroupType + "_" + i) + '|';
            if (sAllKeys.indexOf(sKey) >= 0) {
                MoreParam_SetIndex(sGroupType, i);
                alert(GetValueByID("txtMoreParam_ObjectDescr" + sGroupType + "_" + i) + " " + sCap_51_281);
                return false;
            }
            sAllKeys += sKey;
        }

        str += ((str == '') ? "" : "|~!")
	        + sGroupType
	        + strFldSep + GetValueByID("hdMoreParam_RowID" + sGroupType + "_" + i)
            + strFldSep + GetValueByID("hdMoreParam_ParamHdrID" + sGroupType + "_" + i)
            + strFldSep + GetValueByID("hdMoreParam_ParamDtlID" + sGroupType + "_" + i)
	        + strFldSep + GetValueByID("hdMoreParam_AdditionalSetting" + sGroupType + "_" + i)
            + strFldSep + GetValueByID("hdMoreParam_ObjectID" + sGroupType + "_" + i)
	        + strFldSep + GetValueByID("txtMoreParam_ObjectDescr" + sGroupType + "_" + i)
	        + strFldSep + getInteger(GetValueByID("hdMoreParam_Option" + sGroupType + "_" + i))
            + strFldSep + GetValueByID("txtMoreParam_Option" + sGroupType + "_" + i, ((sObjType == 'TXTM'), 'html', ''))
            + strFldSep + GetValueByID("txtMoreParam_Option" + sGroupType + "_" + i + "_2");
    }
   SetValueByID('hdQRItemDetails_MoreParameters_Save', '', str);
   return true;
}

//function jsGetObjectValueToSave(sObjType, sGroupType, iRow, sFldSep) {
//    var sVal = '', sObjName;
//    sObjName = "MoreParam_Option" + sGroupType + "_" + iRow;
//    switch (sObjType) {
//        case 'TXT':            // TextBox
//            sVal = "0" + sFldSep + GetValueByID("txt" + sObjName) + sFldSep;
//            break;

//        case 'RDL':            // Radio List
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + sFldSep;
//            break;

//        case 'RDL_TXT':            // Radio List With Text
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + GetValueByID("txt" + sObjName) + sFldSep;
//            break;

//        case 'RDL_TXTIN':            // Radio List In Text
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + GetValueByID("txt" + sObjName) + sFldSep;
//            break;

//        case 'RDL_TXT2':            // Radio List With 2 Text
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + GetValueByID("txt" + sObjName) + sFldSep + GetValueByID("txt" + sObjName + "_2");
//            break;

//        case 'RDL_DSR':            // Radio List With Description
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + sFldSep;
//            break;

//        case 'RDL_COLOR_CODE':            // Radio List With Color Code
//            sVal = GetValueByID("hd" + sObjName) + sFldSep + sFldSep;
//            break;

//        case 'IMG_TXT':            // Image With TextBox
//            sVal = "0" + sFldSep + GetValueByID("txt" + sObjName) + sFldSep + GetValueByID("txt" + sObjName + "_2");
//            break;
//        default:
//            sVal = sFldSep + sFldSep + sFldSep;
//            break;
//    }
//    return sVal;    
//}
// ================================================================================================

// ============= Form Functionality ===============================================================
function jsMoreParam_SetRadioOptionToText(sObj, sSelectedValue) {
    SetRadioLabelByID('rd' + sObj, 'hd' + sObj, sSelectedValue);
    var sVal = GetValueByID('anc' + sObj + '_' + sSelectedValue, 'html');
    if (!IsBlank(sVal)) {
        SetValueByID('txt' + sObj, '', sVal);
    }
}

function jsMoreParam_SetRadioDescrToText(sObj, sSelectedValue) {
    SetRadioLabelByID('rd' + sObj, 'hd' + sObj, sSelectedValue);
    var sVal = GetValueByID('hdRdDs' + sObj + '_' + sSelectedValue, '');
    SetValueByID('td' + sObj + '_Msg', 'html', sVal);
    SetAttributeByID('tr' + sObj + '_Msg', 'html', 'display', (IsBlank(sVal) ? 'none' : ''));
}

function jsMoreParam_SetPackingCartonRadio(sObj, sSelectedValue) {
    jsMoreParam_SetRadioDescrToText(sObj, sSelectedValue);
    jsMoreParam_SetPackingCartonRadio_DisplayFields(getInteger(sSelectedValue), 1);
  
}

function jsMoreParam_SetPackingCartonRadio_DisplayFields(iSelectedValue, iCallType) {       // iCallType:- 1~InpectionReportItemDetail; 2~InpectionReportItemDetailViaHtml
    // SINGLE ITEM
    SetAttributeByID('tdMoreParam_SubGroupDescr_7010', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7010', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7015', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));

    SetAttributeByID('tdMoreParam_SubGroupDescr_7020', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7020', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7025', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));

    // TWIN SETS
    SetAttributeByID('tdMoreParam_SubGroupDescr_7030', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7030', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7035', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));

    SetAttributeByID('tdMoreParam_SubGroupDescr_7040', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7040', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_Table_7045', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    

    if (iCallType > 1) return;
    // SINGLE ITEM
    SetAttributeByID('tdMoreParam_TableButton_7010', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton1_7010', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton_7020', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton1_7020', 'html', 'display', (iSelectedValue == 1 ? '' : 'none'));

    // TWIN SETS
    SetAttributeByID('tdMoreParam_TableButton_7030', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton1_7030', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton_7040', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
    SetAttributeByID('tdMoreParam_TableButton1_7040', 'html', 'display', (iSelectedValue == 2 ? '' : 'none'));
}

function MoreParam_AddNewRow(sGroupType, sObjType, sOptions, sAdditionalSetting, sParamHdrID) {
    
    // --- Insert Row ----------------------
    MoreParam_addItem(sGroupType, '', '', sObjType, sOptions, sAdditionalSetting, '', 0, '', '', sParamHdrID, '', '');

    // --- Focus on New Row ----------------
    MoreParam_SetIndex(sGroupType, MoreParam_Records - 1);
    var oTxt = GetObjectByID('txtMoreParam_ObjectDescr' + sGroupType + '_' + (getInteger(MoreParam_Records) - 1));
    if (oTxt != null) oTxt.focus();
}
// ================================================================================================i
