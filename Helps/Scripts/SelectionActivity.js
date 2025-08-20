// ============= Constants ========================================================================
//------ Constants ------//
var tblActivityCriteriaList = null;
var ActivityCriteriaList_Cols = 0;
var ActivityCriteriaList_Heading_Rows = 0;
var ActivityCriteriaList_Records = 0;

var ActivityCriteriaList_ListIndex = -1;
var ActivityCriteriaList_Mode = 0;

function ActivityCriteriaList_setVars(iMode, iScreenType, sGenID, iAndOr) {
    var sVal, sHelpAnchor;

    ActivityCriteriaList_Mode = iMode;

    tblActivityCriteriaList = GetObjectByID('ActivityCriteriaList_Table');

    // ------- Put Heading ---------------------------------------------
    sHelpAnchor = "javascript:jsOpenHelp('" + ((sGenID == "047") ? "435" : "228") + "','hdActivityCriteriaList_AddRowDs','hdActivityCriteriaList_AddRowID','btnActivityCriteriaList_AddRow','',-1,1)"

    sVal = "&nbsp;&nbsp;&nbsp;";

    // Activities
    sVal += "|<a class=questext2 href=" + sHelpAnchor + ">Activity</a>&nbsp;"
            + "<img id='img_ActivityCriteriaList_AddActivityHelpIcon' name='img_ActivityCriteriaList_AddActivityHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/help.gif' alt='Select Activity' onclick=" + sHelpAnchor + " />"
            + "&nbsp;";

    // Radio List
    sVal += "|" + jsBuildRadioListString("ActivityCriteriaList_AndOR", "AND~0|ANY~1", getNumeric(iAndOr), ActivityCriteriaList_Mode, "", true, "Bold", "", true);

    // Remove
    sVal += "|&nbsp;Days&nbsp;|&nbsp;Remove&nbsp;";

    ActivityCriteriaList_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ActivityCriteriaList_SetIndex(iNewIndex) {
    if (iNewIndex == ActivityCriteriaList_ListIndex) return;
    ActivityCriteriaList_ListIndex = iNewIndex;
    jsTableSelectRow(tblActivityCriteriaList, iNewIndex, ActivityCriteriaList_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ActivityCriteriaList_putHeading(sHeading) {
    if (tblActivityCriteriaList == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblActivityCriteriaList.rows[0];
    if (objRow == undefined) {
        objRow = tblActivityCriteriaList.insertRow(ActivityCriteriaList_Records);
        ActivityCriteriaList_Records++;
    }
    ActivityCriteriaList_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ActivityCriteriaList_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 1) ? "60%" : ((i == 2) ? "30%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ActivityCriteriaList_addItem(sText) {
    if (tblActivityCriteriaList == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    ActivityCriteriaList_Cols = 5;

    // ------- Initialize Critera String -------------------------------
    var sCriteriaComboString = '', sCriteriaComboID = '0';
    if (getInteger(aCells[3]) == 2)      // Submission
        sCriteriaComboString = "Submission Pending~11|Submission Due In~12|Submission Overdue by~14"
                + "|Approval Pending~1|Approval Due In~2|Approval Overdue by~4"
                + "|Submitted~17|Submission Delayed by~18"
                + "|Approved~7|Approval Delayed by~8";
    else if (getInteger(aCells[3]) == 3)      // Production
        sCriteriaComboString = "Pending to Start~11|Start Due In~12|Start Overdue by~14"
                + "|Pending to Complete~1|Completion Due In~2|Completion Overdue by~4"
                + "|Started~17|Start Delayed by~18"
                + "|Completed~7|Completion Delayed by~8";
    else
        sCriteriaComboString = "Pending~1|Due In~2|Overdue by~4|Completed~7|Delayed by~8";

    sCriteriaComboID = getNumeric(aCells[4]);
    if (sCriteriaComboID < 1) sCriteriaComboID = 1;
    // -----------------------------------------------------------------

    iRow = ActivityCriteriaList_Records;
    objRow = tblActivityCriteriaList.insertRow(iRow);
    ActivityCriteriaList_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < ActivityCriteriaList_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ActivityCriteriaList_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdActivityCriteriaList_ActivityID_" + iRow + "' name='hdActivityCriteriaList_ActivityID_" + iRow + "' value='" + aCells[2] + "' />"
                    + "<input type='hidden' id='hdActivityCriteriaList_ActivityType_" + iRow + "' name='hdActivityCriteriaList_ActivityType_" + iRow + "' value='" + aCells[3] + "' />";
                break;

            case 1:  // Activity
                sHTML = "<input type=text name='txtActivityCriteriaList_ActivityDs_" + iRow + "' id='txtActivityCriteriaList_ActivityDs_" + iRow + "' "
                    + " readonly value='" + aCells[1] + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:100%;' />";
                break;
            case 2:  // Combo
                sHTML = jsBuildComboString("cboActivityCriteriaList_Criteria_" + iRow + "", sCriteriaComboString, sCriteriaComboID,
                    ActivityCriteriaList_Mode, '160px', true, "onchange='ActivityCriteriaList_OnCriteriaChange(" + iRow + ")'");
                break;

            case 3:  // Days
                sHTML = "<input type='text' id='txtActivityCriteriaList_Days_" + (iRow) + "' name='txtActivityCriteriaList_Days_" + (iRow) + "' "
                    + " value='" + aCells[5] + "' class='InputBorder questext2' "
                    + " style = 'visibility:" + ((sCriteriaComboID % 2 > 0) ? "hidden" : "visible") + "; BACKGROUND-COLOR: transparent; text-align: right; Width:40px;' />";
                break;

            case 4: // Remove
                sHTML = "<input type='checkbox' id='chkActivityCriteriaList_Remove_" + iRow + "' name='chkActivityCriteriaList_Remove_" + iRow + "' value='1' />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "60%" : ((i == 2) ? "30%" : "1%"));
        sAlign = ((i == 0) ? "right" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "ActivityCriteriaList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ActivityCriteriaList_HelpSelected() {
    var i, arrIDs, strIDs, jActivityID, jActivityDescr;

    jActivityDescr = GetValueByID('hdActivityCriteriaList_AddRowDs');
    strIDs = GetValueByID('hdActivityCriteriaList_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdActivityCriteriaList_AddRowID', '', ''); SetValueByID('hdActivityCriteriaList_AddRowDs', '', '');

    // --- Get Values ----------------------
    // 0 - pGenRowID - ActivityID; 1 - numVal1 - Days; 2 - numVal3 - Activity Type; 
    // 3 - chrVal1 - Role / Responsibility;
    // 4 - numVal2 - Not Required in Repeat Order; 5 - numVal4 - Retention Period [Months]; 
    // 6 - numVal5 - Asso Type / Joint Responsibility;
    // 7 - numVal6 - Activity Stage;
    arrIDs = strIDs.split("|");
    jActivityID = arrIDs[0];
    if (arrIDs.length > 2) jActivityType = getInteger(arrIDs[2]);

    // --- Get Values ----------------------
    strIDs = '|' + strTrans(jActivityDescr, "'", "&#39;") + '|' + jActivityID;
    strIDs += '|' + ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0);         // Activity Type
    strIDs += '|2|0';

    // --- Insert Row ----------------------
    ActivityCriteriaList_addItem(strIDs);

    // --- Focus on New Row ----------------
    ActivityCriteriaList_SetIndex(getInteger(ActivityCriteriaList_Records) - 1);
    var oTxt = GetObjectByID('cboActivityCriteriaList_Criteria_' + (getInteger(ActivityCriteriaList_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

function ActivityCriteriaList_OnCriteriaChange(jIndex) {
    var oTxt, iCriteria = 0;
    oTxt = GetObjectByID('txtActivityCriteriaList_Days_' + (jIndex));
    if (oTxt == null) return;

    iCriteria = GetValueByID('cboActivityCriteriaList_Criteria_' + getInteger(jIndex));
    oTxt.style.visibility = ((iCriteria % 2 > 0) ? 'hidden' : 'visible');
}


function ActivityCriteriaList_Save() {
    var i, sObj, str, sActID = '', sActKey = '', sActKeys = 'blank', sCriteriaComboID = '', sDayValue = '';

    for (i = ActivityCriteriaList_Heading_Rows; i < ActivityCriteriaList_Records; i++) {
        if (GetValueByID('chkActivityCriteriaList_Remove_' + i, 'nchk') > 0) continue;

        // Validate Duplicacy
        sActKey = '|' + GetValueByID('hdActivityCriteriaList_ActivityID_' + i) + '~' + getInteger(getInteger(GetValueByID('cboActivityCriteriaList_Criteria_' + i)) / 10) + '|';
        if (sActKeys.indexOf(sActKey) > 0) {
            ActivityCriteriaList_SetIndex(i);
            sObj = GetObjectByID('txtActivityCriteriaList_ActivityDs_' + i);
            if (sObj != null) {
                alert(sObj.value + ' is duplicate and would generate incorrect report');
                sObj.focus();
            }
            return false;
        }
        sActKeys += sActKey;

        // Save
        sActID += (IsBlank(sActID) ? '' : ',') + GetValueByID('hdActivityCriteriaList_ActivityID_' + i);
        sCriteriaComboID += (IsBlank(sCriteriaComboID) ? '' : ',') + GetValueByID('cboActivityCriteriaList_Criteria_' + i);
        sDayValue += (IsBlank(sDayValue) ? '' : ',') + GetValueByID('txtActivityCriteriaList_Days_' + i);
    }

    str = sActID + '~' + sCriteriaComboID + '~' + sDayValue 
        + '~' + GetValueByID('hdActivityCriteriaList_AndOR');
    SetValueByID('hdActivityCriteriaList_Save', '', str);

    return true;
}

function ActivityCriteriaList_AllDelete() {
    var i;
    for (i = ActivityCriteriaList_Records; i > ActivityCriteriaList_Heading_Rows; i--) {
        tblActivityCriteriaList.deleteRow(i-1);
    }
    ActivityCriteriaList_Records = 1;
}
// ================================================================================================
