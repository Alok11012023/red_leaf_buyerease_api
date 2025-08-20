// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntryComments = null;
var InspectionReportEntryComments_Cols = 0;
var InspectionReportEntryComments_Heading_Rows = 0;
var InspectionReportEntryComments_Records = 0;

var InspectionReportEntryComments_ListIndex = -1;
var InspectionReportEntryComments_Mode = 0;

function InspectionReportEntryComments_setVars(iMode) {
    var sVal;

    InspectionReportEntryComments_Mode = iMode;

    tblInspectionReportEntryComments = GetObjectByID('InspectionReportEntryComments_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.|Comments";
    if (InspectionReportEntryComments_Mode > 0) sVal += "|Remove";
    // InspectionReportEntryComments_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntryComments_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntryComments_ListIndex) return;
    InspectionReportEntryComments_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntryComments, iNewIndex, InspectionReportEntryComments_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntryComments_putHeading(sHeading) {
    if (tblInspectionReportEntryComments == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblInspectionReportEntryComments.rows[0];
	if (objRow == undefined) {
	    objRow = tblInspectionReportEntryComments.insertRow(InspectionReportEntryComments_Records);
	    InspectionReportEntryComments_Records++;
	}
	InspectionReportEntryComments_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	InspectionReportEntryComments_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 1) ? "98%" : "1%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntryComments_addItem(sText, sItemData) {
    if (tblInspectionReportEntryComments == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    InspectionReportEntryComments_Cols = 2 + ((InspectionReportEntryComments_Mode > 0) ? 1 : 0);

    iRow = InspectionReportEntryComments_Records;
    objRow = tblInspectionReportEntryComments.insertRow(iRow);
    InspectionReportEntryComments_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sItemData == undefined || sItemData == null || IsBlank(sItemData))
        sItemData = 'New_' + iRow;

    for (i = 0; i < InspectionReportEntryComments_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - InspectionReportEntryComments_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdInspectionReportEntryComments_RowID_" + iRow + "' name='hdInspectionReportEntryComments_RowID_" + iRow + "' value='" + sItemData + "' />";
                break;
            case 1: 			// Comments																																																																																							hdRowIDItem
                sHTML = "<textarea name='txtInspectionReportEntryComments_Descr_" + iRow + "'  id='txtInspectionReportEntryComments_Descr_" + iRow + "' rows='3' "
                    + " " + ((InspectionReportEntryComments_Mode == 0) ? " readOnly " : "") + " "
                    + " class='InputNoBorder questext2' onblur='CheckTextAreaLength(this,500)' style='background-color: transparent; Width:100%'>" + aCells[0] + "</textarea>"
                break;
            case 2: 			// Remove
                sHTML = "<input type='checkbox' id='chkInspectionReportEntryComments_Remove_" + iRow + "'  name='chkInspectionReportEntryComments_Remove_" + iRow + "' "
                    + " " + ((InspectionReportEntryComments_Mode == 0) ? " disabled " : "") + " "
                    + " " + ((aCells[1] == "1") ? " checked " : "") + " value='" + sItemData + "' />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "98%" : "1%");
        sAlign = ((i == 0) ? "right" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntryComments_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionReportEntryComments_AddComments(jCalledFrom) {
    InspectionReportEntryComments_addItem('||', '');
    if (jCalledFrom < 2) return;

    // --- Focus on New Row ----------------
    InspectionReportEntryComments_SetIndex(getInteger(InspectionReportEntryComments_Records) - 1);
    var oTxt = GetObjectByID('txtInspectionReportEntryComments_Descr_' + (getInteger(InspectionReportEntryComments_Records) - 1));
    if (oTxt != null) oTxt.focus();
}
function InspectionReportEntryComments_SaveComments() {
    var i, str = '', strFldSep = "!~|";

    for (i = InspectionReportEntryComments_Heading_Rows; i < InspectionReportEntryComments_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdInspectionReportEntryComments_RowID_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryComments_Descr_' + i)
		    + strFldSep + GetValueByID('chkInspectionReportEntryComments_Remove_' + i, 'nchk');
    }
    return str;
}
function InspectionReportEntryComments_HasComments() {
    var i, HasComments = false;

    for (i = InspectionReportEntryComments_Heading_Rows; i < InspectionReportEntryComments_Records; i++) {
        if (GetValueByID('chkInspectionReportEntryComments_Remove_' + i, 'nchk') < 1 && !IsBlank(GetValueByID('txtInspectionReportEntryComments_Descr_' + i)))
            return true;
    }
    return false;
}
// ================================================================================================
	