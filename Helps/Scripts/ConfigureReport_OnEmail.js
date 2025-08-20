// ============= Constants ========================================================================
//------ Constants ------//
var tblConfigureReport_OnEmail = null;
var ConfigureReport_OnEmail_Cols = 0;
var ConfigureReport_OnEmail_Heading_Rows = 0;
var ConfigureReport_OnEmail_Records = 0;
var ConfigureReport_OnEmail_ListIndex = -1;
var ConfigureReport_OnEmail_Mode = 0;

var tblConfigureReport_OnEmailSchedule = null;
var ConfigureReport_OnEmailSchedule_Records = 0;

function ConfigureReport_OnEmail_setVars(iMode, iScreenType, iContactType) {
    var sVal, sHelpAnchor;

    ConfigureReport_OnEmail_Mode = iMode;

    tblConfigureReport_OnEmail = GetObjectByID('ConfigureReport_OnEmail_Table');
    tblConfigureReport_OnEmailSchedule = GetObjectByID('ConfigureReport_OnEmailSchedule_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|&nbsp;<span class='questext2'>Email Address</span>&nbsp;";

    // New
    if (ConfigureReport_OnEmail_Mode < 1)
    { sVal += "|&nbsp;"; }
    else {
        sHelpAnchor = "javascript:ConfigureReport_OnEmail_AddNewEmail()"
        sVal += "|<a class='AncHomePage' href=" + sHelpAnchor + ">New</a>&nbsp;"
            + "<img id='img_ConfigureReport_OnEmail_NewEmailHelpIcon' name='img_ConfigureReport_OnEmail_NewEmailHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/add.gif' alt='Add a New Email Address' onclick=" + sHelpAnchor + " />"
            + "&nbsp;";
    }

    // Add
    if (ConfigureReport_OnEmail_Mode < 1 && iContactType < 1)
    { sVal += "|&nbsp;"; }
    else {

        sHelpAnchor = "javascript:jsOpenHelp('100','hdConfigureReport_OnEmail_AddRowDs','hdConfigureReport_OnEmail_AddRowID','btnConfigureReport_OnEmail_AddRow','',-1,6)"
        sVal += "|<a class='AncHomePage' href=" + sHelpAnchor + ">Add</a>&nbsp;"
            + "<img id='img_ConfigureReport_OnEmail_AddEmailHelpIcon' name='img_ConfigureReport_OnEmail_AddEmailHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/help.gif' alt='Select Email Addresses' onclick=" + sHelpAnchor + " />"
            + "&nbsp;";
    }

    // Remove
    if (ConfigureReport_OnEmail_Mode > 1) sVal += "|&nbsp;Remove&nbsp;";
    ConfigureReport_OnEmail_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ConfigureReport_OnEmail_SetIndex(iNewIndex) {
    if (iNewIndex >= ConfigureReport_OnEmail_Records) return;
    if (iNewIndex == ConfigureReport_OnEmail_ListIndex) return;
    ConfigureReport_OnEmail_ListIndex = iNewIndex;
    jsTableSelectRow(tblConfigureReport_OnEmail, iNewIndex, ConfigureReport_OnEmail_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ConfigureReport_OnEmail_putHeading(sHeading) {
    if (tblConfigureReport_OnEmail == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblConfigureReport_OnEmail.rows[0];
    if (objRow == undefined) {
        objRow = tblConfigureReport_OnEmail.insertRow(ConfigureReport_OnEmail_Records);
        ConfigureReport_OnEmail_Records++;
    }
    ConfigureReport_OnEmail_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ConfigureReport_OnEmail_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "90%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", ((i == 1) ? "left" : "right"), "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ConfigureReport_OnEmail_addItem(sRowID, sUserEmailRef, sUserEmail, sUserType, IsRemove) {
    if (tblConfigureReport_OnEmail == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sOnChange;

    iRow = ConfigureReport_OnEmail_Records;
    objRow = tblConfigureReport_OnEmail.insertRow(iRow);
    ConfigureReport_OnEmail_Records++;

    if (IsBlank(sRowID)) sRowID = 'New' + iRow;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < ConfigureReport_OnEmail_Cols - 2; i++) {
        // if ((i == 2) || (i == 3) || (i > 3 && ConfigureReport_OnEmail_Mode < 1)) continue;
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ConfigureReport_OnEmail_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdConfigureReport_OnEmail_UserEmailRef_" + iRow + "' name='hdConfigureReport_OnEmail_UserEmailRef_" + iRow + "' value='" + sUserEmailRef + "' />"
                    + "<input type='hidden' id='hdConfigureReport_OnEmail_UserType_" + iRow + "' name='hdConfigureReport_OnEmail_UserType_" + iRow + "' value='" + sUserType + "' />"
                    + "<input type='hidden' id='hdConfigureReport_OnEmail_RowID_" + iRow + "' name='hdConfigureReport_OnEmail_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:  // Email Address
                objCell.colSpan = "3";
                sOnChange = "javascript:CheckEmailByID('txtConfigureReport_OnEmail_UserEmail_" + iRow + "', 1)";
                sHTML = "<input type=text name='txtConfigureReport_OnEmail_UserEmail_" + iRow + "' id='txtConfigureReport_OnEmail_UserEmail_" + iRow + "' "
                    + " " + (getNumeric(sUserType) > 0 ? " readonly " : "") + " value='" + strTrans(sUserEmail, "'", "&#39;") + "' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%;' "
                    + " onchange='" + strTrans(sOnChange, "'", "&#39;") + "' />";
                break;

            case 2: // Remove
                sHTML = "<input type='checkbox' id='chkConfigureReport_OnEmail_Remove_" + iRow + "' name='chkConfigureReport_OnEmail_Remove_" + iRow + "' "
                    + " value='1' " + ((IsRemove > 0) ? " checked " : "") + " " + (ConfigureReport_OnEmail_Mode > 0 ? "" : " disabled ") + " />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "90%" : "1%");
        sAlign = ((i == 1) ? "left" : ((i == 2) ? "center" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "ConfigureReport_OnEmail_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function ConfigureReport_OnEmail_Save() {
    var i, iTotal = 0, sRowID, str = '', strFldSep = "!~|";

    for (i = ConfigureReport_OnEmail_Heading_Rows; i < ConfigureReport_OnEmail_Records; i++) {
        if (! GetValueByID('chkConfigureReport_OnEmail_Remove_' + i, 'chk') && !CheckEmailByID('txtConfigureReport_OnEmail_UserEmail_' + i,1)) {
            SetAttributeByID('txtConfigureReport_OnEmail_UserEmail_' + i, '', 'select', '');
            ConfigureReport_OnEmail_SetIndex(i);
            return -1;
        }
            sRowID = GetValueByID('hdConfigureReport_OnEmail_RowID_' + i);
            str += ((str == '') ? "" : "|~!")
		    + sRowID
		    + strFldSep + GetValueByID('txtConfigureReport_OnEmail_UserEmail_' + i)
		    + strFldSep + GetValueByID('hdConfigureReport_OnEmail_UserType_' + i)
		    + strFldSep + GetValueByID('hdConfigureReport_OnEmail_UserEmailRef_' + i)
		    + strFldSep + GetValueByID('chkConfigureReport_OnEmail_Remove_' + i, 'nchk');

            if (!IsBlank(GetValueByID('txtConfigureReport_OnEmail_UserEmail_' + i)) && GetValueByID('chkConfigureReport_OnEmail_Remove_' + i, 'nchk') < 1) iTotal += 1;       
    }
    SetValueByID('hdConfigureReport_OnEmail_Save', '', str);
    return iTotal;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ConfigureReport_OnEmail_AddNewEmail() {
    ConfigureReport_OnEmail_addItem('', '', '', 0, 0);

    // --- Focus on New Row ----------------
    ConfigureReport_OnEmail_SetIndex(ConfigureReport_OnEmail_Records - 1);
    oTxt = GetObjectByID('txtConfigureReport_OnEmail_UserEmail_' + (getInteger(ConfigureReport_OnEmail_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

function ConfigureReport_OnEmail_HelpSelected() {
    var i, oTxt, aVal, sRtnVal, sDisplayName;

    sDisplayName = GetValueByID('hdConfigureReport_OnEmail_AddRowDs');
    sRtnVal = GetValueByID('hdConfigureReport_OnEmail_AddRowID');
    SetValueByID('hdConfigureReport_OnEmail_AddRowID', '', ''); SetValueByID('hdConfigureReport_OnEmail_AddRowDs', '', '');
    if (IsBlank(sRtnVal)) return;

    aVal = sRtnVal.split('|');
    if (aVal.length < 4) return;

    // --- Check If Duplicate --------------
    for (i = ConfigureReport_OnEmail_Heading_Rows; i < ConfigureReport_OnEmail_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdConfigureReport_OnEmail_UserType_' + i)) == allTrim(aVal[0]) && allTrim(GetValueByID('hdConfigureReport_OnEmail_UserEmailRef_' + i)) == allTrim(aVal[1])) {
            ConfigureReport_OnEmail_SetIndex(i);
            SetValueByID('chkConfigureReport_OnEmail_Remove_' + i, 'chk', false);
            return;
        }        
    }

    // --- Insert Row ----------------------
    ConfigureReport_OnEmail_addItem('', aVal[1], aVal[3], aVal[0], 0);

    // --- Focus on New Row ----------------
    ConfigureReport_OnEmail_SetIndex(ConfigureReport_OnEmail_Records - 1);
    //    oTxt = GetObjectByID('txtConfigureReport_OnEmail_UserEmail_' + (getInteger(ConfigureReport_OnEmail_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ============= Email Schedule ===================================================================
function ConfigureReport_OnEmailSchedule_OnScheduleTypeSelected(sSelectedValue) {
    var iScheduleType = getInteger(GetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleType'));
    SetRadioLabelByID('rdConfigureReport_OnEmailSchedule_ScheduleType', 'hdConfigureReport_OnEmailSchedule_ScheduleType', sSelectedValue);
    if (iScheduleType == getInteger(GetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleType'))) return;
    ConfigureReport_OnEmail_LoadSchedule('');
}
function ConfigureReport_OnEmailSchedule_OnScheduleTypeSelectedWithArray(jIdx) {
    var iScheduleType = getInteger(GetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleType'));
    // SetRadioLabelByID('rdConfigureReport_OnEmailSchedule_ScheduleType', 'hdConfigureReport_OnEmailSchedule_ScheduleType', jIdx);
    SetRadioLabelX('rdConfigureReport_OnEmailSchedule_ScheduleType', 'hdConfigureReport_OnEmailSchedule_ScheduleType', jIdx);
    if (iScheduleType == getInteger(GetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleType'))) return;
    ConfigureReport_OnEmail_LoadSchedule('');
}
function ConfigureReport_OnEmail_SaveSchedule() {
    var i, iTotal = 0, str = '';

    for (i = 0; i < ConfigureReport_OnEmailSchedule_Records; i++) {
        str += ((str == '') ? "" : "~") + GetValueByID('chkConfigureReport_OnEmailSchedule_Days_' + i, 'nchk');

        if (GetValueByID('chkConfigureReport_OnEmailSchedule_Days_' + i, 'nchk') > 0) iTotal += 1;
    }
    
    SetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleString', '', str);
    return iTotal;
}

function ConfigureReport_OnEmail_LoadSchedule(sString) {
    var iScheduleType = getInteger(GetValueByID('hdConfigureReport_OnEmailSchedule_ScheduleType'));
    var iCell, iRow, iRows, iCol, iCols, objRow, sHTML, aSchedule, sWeekArray, sVal;

    if (sString == null || IsBlank(sString)) sString = '0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0~0';
    aSchedule = sString.split('~');
    sWeekArray = new Array('Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun');

    // ------- Initialize Variables ------------------------------------
    switch (iScheduleType) {
        case 1:             // Daily - hours
            iRows = 3; iCols = 8;
            break;
        case 2:             // Monthly - dates
            iRows = 4; iCols = 8;
            break;
        default:             // 0 - Weekdays
            iRows = 1; iCols = 7;
            break;
    }
    // -----------------------------------------------------------------

    // ------- Put Cell ------------------------------------------------
    jsTableRemoveRows(tblConfigureReport_OnEmailSchedule); iCell = 0;
    for (iRow = 0; iRow < iRows; iRow++) {
        objRow = tblConfigureReport_OnEmailSchedule.insertRow(iRow);
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
        objRow.setAttribute("id", iRow);

        for (iCol = 0; iCol < iCols; iCol++) {
            sVal = "";
            switch (iScheduleType) {
                case 1:             // Daily - hours
                    if(iCell < 24) sVal = ((iCell < 10) ? "0" + iCell : iCell) + ":00";
                    break;
                case 2:             // Monthly - dates
                    if(iCell < 31) sVal = ((iCell < 9) ? "0" : "") + (iCell + 1);
                    break;
                default:             // 0 - Weekdays
                    if (iCell < sWeekArray.length) sVal = sWeekArray[iCell];
                    break;
            }

            if (IsBlank(sVal))
            { sHTML = "&nbsp;"; }
            else {
                sHTML = "<input type='checkbox' id='chkConfigureReport_OnEmailSchedule_Days_" + iCell + "' name='chkConfigureReport_OnEmailSchedule_Days_" + iCell + "' "
                    + ((ConfigureReport_OnEmail_Mode > 0) ? "" : " disabled ") + " " + ((aSchedule.length > iCell && getNumeric(aSchedule[iCell]) > 0) ? " checked " : "") + ") />";
                if (ConfigureReport_OnEmail_Mode > 0)
                    sHTML += "&nbsp;<a class='questext' href=javascript:SetCheckBoxByID('chkConfigureReport_OnEmailSchedule_Days_" + iCell + "')>";
                sHTML += sVal + "</a>&nbsp;"
                ConfigureReport_OnEmailSchedule_Records++;
            }
            objCell = objRow.insertCell(iCol);
            objCell.setAttribute("id", iCol);
            objCell.innerHTML = sHTML;
            jsTableSetCellFormat(objCell, "lighter", "xx-small", "left", "middle", (100 / iCols) + "%");
            jsTableSetCellBorder(objCell, ((iCol < 1) ? 1 : 0), 1, ((iRow < 1) ? 1 : 0), 1);
            iCell++;
        }
    }
    // -----------------------------------------------------------------
}

// ================================================================================================