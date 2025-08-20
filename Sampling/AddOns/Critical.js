// ============= Constants ========================================================================
//------ Constants ------//
var tblCritical = null;
var Critical_Cols = 0;
var Critical_Heading_Rows = 0;
var Critical_Records = 0;

var Critical_ListIndex = -1;
var Critical_Mode = 0;

function Critical_setVars(iMode, iScreenType,sHeading) {

    var sVal;

    Critical_Mode = iMode;

    tblCritical = GetObjectByID('Critical_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr"
	    + "|<input type='checkBox' name='chkCritical_Include_SelectAll' id='chkCritical_Include_SelectAll' onclick=Critical_SetArrayValueByID(this.checked,'chkCritical_Include') style='visibility:hidden' />"
        + "|Description|Inspection<br />Stage"
        + "|Critical<input type='checkBox' name='chkCritical_IsDefect0_SelectAll' id='chkCritical_IsDefect0_SelectAll' onclick=Critical_SetArrayValueByID(this.checked,'chkCritical_IsDefect0') style='visibility:hidden' />"
        + "|Major<input type='checkBox' name='chkCritical_IsDefect1_SelectAll' id='chkCritical_IsDefect1_SelectAll' onclick=Critical_SetArrayValueByID(this.checked,'chkCritical_IsDefect1') style='visibility:hidden' />"
        + "|Minor<input type='checkBox' name='chkCritical_IsDefect2_SelectAll' id='chkCritical_IsDefect2_SelectAll' onclick=Critical_SetArrayValueByID(this.checked,'chkCritical_IsDefect2') style='visibility:hidden' />";
    Critical_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Critical_SetIndex(iNewIndex) {
    if (iNewIndex >= Critical_Records) return;
    if (iNewIndex == Critical_ListIndex) return;
    Critical_ListIndex = iNewIndex;
    jsTableSelectRow(tblCritical, iNewIndex, Critical_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Critical_putHeading(sHeading) {
    if (tblCritical == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblCritical.rows[0];
    if (objRow == undefined) {
        objRow = tblCritical.insertRow(Critical_Records);
        Critical_Records++;
    }
    Critical_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Critical_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "70%" : ((i == 3) ? "20%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 6) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Critical_addItem(sRowID, sDefectDescr, sActivityID, sIsDefect, iSelected) {
    if (tblCritical == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Critical_Records;
    objRow = tblCritical.insertRow(iRow);
    Critical_Records++;

    objRow.setAttribute("id", iRow);
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) 
        sRowID = 'New ' + (iRow - Critical_Heading_Rows);
    aIsDefect = sIsDefect.split("|");

    for (i = 0; i < Critical_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:    // Sr No
                sHTML = "<span class='questext2'>" + (iRow - Critical_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdCritical_RowID_" + iRow + "' name='hdCritical_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkCritical_Include_" + iRow + "' name='chkCritical_Include_" + iRow + "' " + ((Critical_Mode < 1) ? " disabled " : "")
                    + " " + ((iSelected > 0) ? " checked " : "") + " value='1' />";
                break;
            case 2:         // Description
                sHTML = "<textarea name='txtCritical_Descr_" + iRow + "' id='txtCritical_Descr_" + iRow + "' "
                    + " " + ((Critical_Mode < 1) ? " readOnly " : " onblur='CheckTextAreaLength(this,250)' ") + " "
                    + " rows='3' class='InputNoBorder questext2' style='width:100%; background-color:transparent'>" + sDefectDescr + "</textarea>";
                break;
            case 3:         // Inspection Stage
                sHTML = BuildComboString('cboCritical_ActivityID_' + iRow, InspectionStageArray, sActivityID, Critical_Mode, '80%', true, '');
                break;

            case 4:         // Is Critical
            case 5:         // Is Major
            case 6:         // Is Minor
                iVal = ((aIsDefect.length > i - 4) ? getNumeric(aIsDefect[i - 4]) : 0);
                sHTML = "<input type='checkbox' id='chkCritical_IsDefect" + (i - 4) + "_" + iRow + "' name='chkCritical_IsDefect" + (i - 4) + "_" + iRow + "' " 
                    + " " + ((Critical_Mode < 1) ? " disabled " : "") + " " + ((iVal > 0) ? " checked " : "") + " value='1' />";
                break;
            default:
                sHTML = "&nbsp;";
                break; 
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "70%" : ((i == 3) ? "20%" : "1%"));
        sAlign = ((i < 1) ? "right" : ((i == 2) ? "left" : "center"));
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 6) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Critical_SetIndex(" + iRow + ");"); 	//-- assign listindex --//

    sVal = (Critical_Mode > 0 && Critical_Records > Critical_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkCritical_Include_SelectAll', 'chk', 'visibility', sVal);
    SetAttributeByID('chkCritical_IsDefect0_SelectAll', 'chk', 'visibility', sVal);
    SetAttributeByID('chkCritical_IsDefect1_SelectAll', 'chk', 'visibility', sVal);
    SetAttributeByID('chkCritical_IsDefect2_SelectAll', 'chk', 'visibility', sVal);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Critical_AddDetails() {
    Critical_addItem('', '', 'SYS0000003', '||', 1);

    // --- Focus on New Row ----------------
    Critical_SetIndex(getInteger(Critical_Records) - 1);
    SetAttributeByID('txtCritical_Descr_' + (getInteger(Critical_Records) - 1), '', 'focus', '');
}
function Critical_SetArrayValueByID(IsChecked, sChk) {
    SetArrayValueByID(sChk, 'chk', IsChecked, Critical_Records, false);
}
// ================================================================================================

// ============= Save Data ========================================================================
function Critical_Save() {
    var i, str = '', jFldSep = '!~|';
    for (i = Critical_Heading_Rows; i < Critical_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
            + GetValueByID('hdCritical_RowID_' + i)
            + jFldSep + GetValueByID('txtCritical_Descr_' + i)
            + jFldSep + GetValueByID('cboCritical_ActivityID_' + i)
            + jFldSep + GetValueByID('chkCritical_IsDefect0_' + i, 'nchk')
            + jFldSep + GetValueByID('chkCritical_IsDefect1_' + i, 'nchk')
            + jFldSep + GetValueByID('chkCritical_IsDefect2_' + i, 'nchk')
            + jFldSep + GetValueByID('chkCritical_Include_' + i, 'nchk');
    }

    SetValueByID('hdCritical_Save', '', str);
    return true;
}
// ================================================================================================
