// ============= Constants ========================================================================
//------ Constants ------//
var tblQRInspectionComments = null;
var QRInspectionComments_Cols = 0;
var QRInspectionComments_Heading_Rows = 0;
var QRInspectionComments_Records = 0;

var QRInspectionComments_ListIndex = -1;
var QRInspectionComments_Mode = 0;

function QRInspectionComments_setVars(iMode) {
    var sVal;

    QRInspectionComments_Mode = iMode;

    tblQRInspectionComments = GetObjectByID('QRInspectionComments_Table');

    // ------- Put Heading ---------------------------------------------
    sVal ="Sr . No.|Comments";
    if (QRInspectionComments_Mode > 0) sVal += "|Remove";
    // QRInspectionComments_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function QRInspectionComments_SetIndex(iNewIndex) {
    if (iNewIndex == QRInspectionComments_ListIndex) return;
    QRInspectionComments_ListIndex = iNewIndex;
    jsTableSelectRow(tblQRInspectionComments, iNewIndex, QRInspectionComments_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QRInspectionComments_putHeading(sHeading) {
    if (tblQRInspectionComments == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblQRInspectionComments.rows[0];
	if (objRow == undefined) {
	    objRow = tblQRInspectionComments.insertRow(QRInspectionComments_Records);
	    QRInspectionComments_Records++;
	}
	QRInspectionComments_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	QRInspectionComments_Cols = aCells.length;
		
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

function QRInspectionComments_addItem(sText, sItemData) {
    if (tblQRInspectionComments == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    QRInspectionComments_Cols = 2 + ((QRInspectionComments_Mode > 0) ? 1 : 0);

    iRow = QRInspectionComments_Records;
    objRow = tblQRInspectionComments.insertRow(iRow);
    QRInspectionComments_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sItemData == undefined || sItemData == null || IsBlank(sItemData))
        sItemData = 'New_' + iRow;

    for (i = 0; i < QRInspectionComments_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - QRInspectionComments_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdQRInspectionComments_RowID_" + iRow + "' name='hdQRInspectionComments_RowID_" + iRow + "' value='" + sItemData + "' />";
                break;
            case 1: 			// Comments																																																																																							hdRowIDItem
                sHTML = "<textarea name='txtQRInspectionComments_Descr_" + iRow + "'  id='txtQRInspectionComments_Descr_" + iRow + "' rows='3' "
                    + " " + ((QRInspectionComments_Mode == 0) ? " readOnly " : "") + " "
                    + " class='InputNoBorder questext2' onblur='CheckTextAreaLength(this,500)' style='background-color: transparent; Width:100%'>" + aCells[0] + "</textarea>"
                break;
            case 2: 			// Remove
                sHTML = "<input type='checkbox' id='chkQRInspectionComments_Remove_" + iRow + "'  name='chkQRInspectionComments_Remove_" + iRow + "' "
                    + " " + ((QRInspectionComments_Mode == 0) ? " disabled " : "") + " "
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
    objRow.setAttribute("onclick", "QRInspectionComments_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function QRInspectionComments_AddComments(jCalledFrom) {
    QRInspectionComments_addItem('||', '');
    if (jCalledFrom < 2) return;

    // --- Focus on New Row ----------------
    QRInspectionComments_SetIndex(getInteger(QRInspectionComments_Records) - 1);
    var oTxt = GetObjectByID('txtQRInspectionComments_Descr_' + (getInteger(QRInspectionComments_Records) - 1));
    if (oTxt != null) oTxt.focus();
}
function QRInspectionComments_SaveComments() {
    var i, str = '', strFldSep = "!~|";

    for (i = QRInspectionComments_Heading_Rows; i < QRInspectionComments_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdQRInspectionComments_RowID_' + i)
		    + strFldSep + GetValueByID('txtQRInspectionComments_Descr_' + i)
		    + strFldSep + GetValueByID('chkQRInspectionComments_Remove_' + i, 'nchk');
    }
    SetValueByID('hdQRInspectionComments_Save', '', str);
    return true;
}
function QRInspectionComments_HasComments() {
    var i, HasComments = false;

    for (i = QRInspectionComments_Heading_Rows; i < QRInspectionComments_Records; i++) {
        if (GetValueByID('chkQRInspectionComments_Remove_' + i, 'nchk') < 1 && !IsBlank(GetValueByID('txtQRInspectionComments_Descr_' + i)))
            return true;
    }
    return false;
}
// ================================================================================================
	