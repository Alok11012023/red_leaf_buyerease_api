// ============= Constants ========================================================================
//------ Constants ------//
var tblSystemConfigGenericText = null;
var SystemConfigGenericText_Cols = 0;
var SystemConfigGenericText_Heading_Rows = 0;
var SystemConfigGenericText_Records = 0;

var SystemConfigGenericText_ListIndex = -1;
var SystemConfigGenericText_Mode = 0;
var SystemConfigGenericText_ComboValues = '';

function SystemConfigGenericText_setVars(iMode, sComboValue) {
    var sVal;

    SystemConfigGenericText_Mode = iMode;
    SystemConfigGenericText_ComboValues = sComboValue;

    tblSystemConfigGenericText = GetObjectByID('SystemConfigGenericText_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No."
    sVal += "|<input type='checkbox' name='SystemConfigGenericText_IncludeAll' id='SystemConfigGenericText_IncludeAll' value='1' onclick=SetArrayValueByID('SystemConfigGenericText_Include','chk',this.checked,SystemConfigGenericText_Records,true) style='visibility:hidden' />";
    sVal += "|View Area|Text";
    SystemConfigGenericText_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SystemConfigGenericText_SetIndex(iNewIndex) {
    if (iNewIndex == SystemConfigGenericText_ListIndex) return;
    SystemConfigGenericText_ListIndex = iNewIndex;
    jsTableSelectRow(tblSystemConfigGenericText, iNewIndex, SystemConfigGenericText_Heading_Rows);
    SystemConfigGenericText_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SystemConfigGenericText_putHeading(sHeading) {
    if (tblSystemConfigGenericText == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblSystemConfigGenericText.rows[0];
	if (objRow == undefined) {
	    objRow = tblSystemConfigGenericText.insertRow(SystemConfigGenericText_Records);
	    SystemConfigGenericText_Records++;
	}
	SystemConfigGenericText_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	SystemConfigGenericText_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i==0 || i == 1) ? "1%" : ((i==2) ? "30%" : "68%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function SystemConfigGenericText_addItem(sRowID, sSubID, iSeqNo, sTextValue, iSelected) {

    if (tblSystemConfigGenericText == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;
    SystemConfigGenericText_Cols = 4;

    iRow = SystemConfigGenericText_Records;
    objRow = tblSystemConfigGenericText.insertRow(iRow);
    SystemConfigGenericText_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New_' + iRow;

    for (i = 0; i < SystemConfigGenericText_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - SystemConfigGenericText_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdSystemConfigGenericText_RowID_" + iRow + "' name='hdSystemConfigGenericText_RowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' id='hdSystemConfigGenericText_SubID_" + iRow + "' name='hdSystemConfigGenericText_SubID_" + iRow + "' value='" + sSubID + "' />"
                    + "<input type='hidden' id='hdSystemConfigGenericText_SeqNo_" + iRow + "' name='hdSystemConfigGenericText_SeqNo_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkSystemConfigGenericText_Include_" + iRow + "' name='chkSystemConfigGenericText_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + (SystemConfigGenericText_Mode > 0 ? " " : " disabled ") + " />";
                break;

            case 2:  // View Area
                sHTML = jsBuildComboString("cboSystemConfigGenericText_ViewArea_" + iRow + "", SystemConfigGenericText_ComboValues, sSubID, SystemConfigGenericText_Mode, '160px', true);
                break;

            case 3: 			// Text Value																																																																																							hdRowIDItem
                sHTML = "<textarea name='txtSystemConfigGenericText_TextValue_" + iRow + "'  id='txtSystemConfigGenericText_TextValue_" + iRow + "' rows='4' "
                    + " " + ((SystemConfigGenericText_Mode == 0) ? " readOnly " : "") + " "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:99%'>" + sTextValue + "</textarea>"
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "30%" : "68%"));
        sAlign = ((i == 0) ? "right" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "SystemConfigGenericText_SetIndex(" + iRow + ");"); 	//-- assign listindex --//

    sVal = (SystemConfigGenericText_Mode > 0 && SystemConfigGenericText_Records > SystemConfigGenericText_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkSystemConfigGenericText_IncludeAll', 'chk', 'visibility', sVal);
    SystemConfigGenericText_SetIndex(iRow);

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SystemConfigGenericText_AddComments() {
    SystemConfigGenericText_addItem('', '', 0, '', 1);
    // --- Focus on New Row ----------------
    SystemConfigGenericText_SetIndex(getInteger(SystemConfigGenericText_Records) - 1);
    var oTxt = GetObjectByID('txtSystemConfigGenericText_Descr_' + (getInteger(SystemConfigGenericText_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

// ============= Shuffle Rows =====================================================================
function SystemConfigGenericText_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnSystemConfigGenericText_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = SystemConfigGenericText_ListIndex <= SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records;
    }

    oObj = GetObjectByID('btnSystemConfigGenericText_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = SystemConfigGenericText_ListIndex <= SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records;
    }

    oObj = GetObjectByID('btnSystemConfigGenericText_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = SystemConfigGenericText_ListIndex < SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records - 1;
    }

    oObj = GetObjectByID('btnSystemConfigGenericText_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = SystemConfigGenericText_ListIndex < SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records - 1;
    }

    oObj = GetObjectByID('btnSystemConfigGenericText_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = SystemConfigGenericText_ListIndex < SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records;
    }
}
function SystemConfigGenericText_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (SystemConfigGenericText_ListIndex < SystemConfigGenericText_Heading_Rows) SystemConfigGenericText_ListIndex = SystemConfigGenericText_Heading_Rows;
    if (SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records) SystemConfigGenericText_ListIndex = SystemConfigGenericText_Records - 1;
    if (SystemConfigGenericText_ListIndex < SystemConfigGenericText_Heading_Rows || SystemConfigGenericText_ListIndex >= SystemConfigGenericText_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(SystemConfigGenericText_ListIndex - SystemConfigGenericText_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + SystemConfigGenericText_Heading_Rows - 1;
        if (sNewIndex < SystemConfigGenericText_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(SystemConfigGenericText_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(SystemConfigGenericText_Records - 1); }
    else // Up or Down
    { sNewIndex = SystemConfigGenericText_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < SystemConfigGenericText_Heading_Rows) sNewIndex = SystemConfigGenericText_Heading_Rows;
    if (sNewIndex >= SystemConfigGenericText_Records) sNewIndex = SystemConfigGenericText_Records - 1;
    if (sNewIndex < SystemConfigGenericText_Heading_Rows || sNewIndex >= SystemConfigGenericText_Records || sNewIndex == SystemConfigGenericText_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < SystemConfigGenericText_ListIndex) {            // Moving Up
        for (i = SystemConfigGenericText_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            SystemConfigGenericText_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = SystemConfigGenericText_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            SystemConfigGenericText_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    SystemConfigGenericText_SetIndex(sNewIndex);
    oTxt = GetObjectByID('txtSystemConfigGenericText_CheckListDescr_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	

function SystemConfigGenericText_SwapRow(i, j) {

    SwapValueByID('hdSystemConfigGenericText_RowID', '', i, j);
    SwapValueByID('hdSystemConfigGenericText_SubID', '', i, j);
//    SwapValueByID('hdSystemConfigGenericText_SeqNo', '', i, j);
    SwapValueByID('chkSystemConfigGenericText_Include', 'chk', i, j);
    SwapValueByID('cboSystemConfigGenericText_ViewArea', 'vcbo', i, j);
    SwapValueByID('txtSystemConfigGenericText_TextValue', '', i, j);

}

function SystemConfigGenericText_SaveGenericText() {
    var i, str = '', strFldSep = "!~|";

    for (i = SystemConfigGenericText_Heading_Rows; i < SystemConfigGenericText_Records; i++) {
//        if (getInteger(GetValueByID('chkSystemConfigGenericText_Include_' + i, 'nchk')) < 1 || IsBlank(GetValueByID('txtSystemConfigGenericText_TextValue_' + i))) continue;

        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdSystemConfigGenericText_RowID_' + i)
            + strFldSep + GetValueByID('cboSystemConfigGenericText_ViewArea_' + i, 'vcbo')
            + strFldSep + GetValueByID('txtSystemConfigGenericText_TextValue_' + i)
            + strFldSep + getInteger(GetValueByID('chkSystemConfigGenericText_Include_' + i, 'nchk'));
    }
    SetValueByID('hdSystemConfigGenericText_Save', '', str);
    return true;
}
// ================================================================================================
	