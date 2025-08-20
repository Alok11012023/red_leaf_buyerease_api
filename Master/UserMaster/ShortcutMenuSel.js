// ============= Constants ========================================================================
//------ Constants ------//
var tblShortcutMenuSel = null;
var ShortcutMenuSel_Cols = 0;
var ShortcutMenuSel_Heading_Rows = 0;
var ShortcutMenuSel_Records = 0;

var ShortcutMenuSel_ListIndex = -1;
var ShortcutMenuSel_Mode = 0;

function ShortcutMenuSel_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor = '';

    ShortcutMenuSel_Mode = iMode;
    ShortcutMenuSel_Cols = 1;

    tblShortcutMenuSel = GetObjectByID('ShortcutMenuSel_Table');

    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ShortcutMenuSel_SetIndex(iNewIndex) {
    if (iNewIndex >= ShortcutMenuSel_Records) iNewIndex = ShortcutMenuSel_Records - 1;
    if (iNewIndex < ShortcutMenuSel_Heading_Rows) iNewIndex = ShortcutMenuSel_Heading_Rows;
    if (iNewIndex == ShortcutMenuSel_ListIndex) return;
    ShortcutMenuSel_ListIndex = iNewIndex;
    jsTableSelectRow(tblShortcutMenuSel, iNewIndex, ShortcutMenuSel_Heading_Rows);
    ShortcutMenuSel_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ShortcutMenuSel_addItem(sOptionName, sOptionID, jRow){
    if (tblShortcutMenuSel == null) return;

    var iRow, sHTML, objRow, objCell;

    if (jRow < 0) iRow = ShortcutMenuSel_Records;
    else iRow = jRow;
    objRow = tblShortcutMenuSel.insertRow(iRow);
    ShortcutMenuSel_Records++;

    objRow.setAttribute("id", 'trShortcutMenuSel_' + iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    objCell = objRow.insertCell(0);

    sHTML = "<span class='questext2' id='spnShortcutMenuSel_OptionName_" + iRow + "' name='spnShortcutMenuSel_OptionName_" + iRow + "'>" + sOptionName + "</span>";

    sHTML += "<input type='hidden' id='hdShortcutMenuSel_OptionName_" + iRow + "' name='hdShortcutMenuSel_OptionName_" + iRow + "' value = '" + sOptionName + "'/>"
        + "<input type='hidden' id='hdShortcutMenuSel_OptionID_" + iRow + "' name='hdShortcutMenuSel_OptionID_" + iRow + "' value = '" + sOptionID + "'/>"
        + "<input type='hidden' id='hdShortcutMenuSel_IsDeleted_" + iRow + "' name='hdShortcutMenuSel_IsDeleted_" + iRow + "' value = '0' />";

    objCell.innerHTML = sHTML;
    jsTableSetCellFormat(objCell, "lighter", "xx-small", "left", "middle", "100%");
    jsTableSetCellBorder(objCell, 0, 0, 0, 0);

    objRow.setAttribute("onclick", "ShortcutMenuSel_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    objRow.setAttribute("ondblclick", "ShortcutMenuSel_MoveOut(" + iRow + ");"); 	//-- assign listindex --//
}

function ShortcutMenuSel_AddSeperator() {
    ShortcutMenuSel_addItem("<hr />", "", ShortcutMenuSel_ListIndex + 1);
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function ShortcutMenuSel_SetShuffleButtons() {
    var oObj, IsDeleted;

    IsDeleted = (getInteger(GetValueByID('hdShortcutMenuSel_IsDeleted_' + ShortcutMenuAll_ListIndex)) > 0);

    oObj = GetObjectByID('btnShortcutMenuSel_MoveOut');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_AddSeperator');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex <= ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex <= ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records - 1;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records - 1;
    }

    oObj = GetObjectByID('btnShortcutMenuSel_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = IsDeleted || ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records;
    }
}
function ShortcutMenuSel_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows) ShortcutMenuSel_ListIndex = ShortcutMenuSel_Heading_Rows;
    if (ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records) ShortcutMenuSel_ListIndex = ShortcutMenuSel_Records - 1;
    if (ShortcutMenuSel_ListIndex < ShortcutMenuSel_Heading_Rows || ShortcutMenuSel_ListIndex >= ShortcutMenuSel_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(ShortcutMenuSel_ListIndex - ShortcutMenuSel_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + ShortcutMenuSel_Heading_Rows - 1;
        if (sNewIndex < ShortcutMenuSel_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(ShortcutMenuSel_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(ShortcutMenuSel_Records - 1); }
    else // Up or Down
    { sNewIndex = ShortcutMenuSel_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < ShortcutMenuSel_Heading_Rows) sNewIndex = ShortcutMenuSel_Heading_Rows;
    if (sNewIndex >= ShortcutMenuSel_Records) sNewIndex = ShortcutMenuSel_Records - 1;
    if (sNewIndex < ShortcutMenuSel_Heading_Rows || sNewIndex >= ShortcutMenuSel_Records || sNewIndex == ShortcutMenuSel_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < ShortcutMenuSel_ListIndex) {            // Moving Up
        for (i = ShortcutMenuSel_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            ShortcutMenuSel_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = ShortcutMenuSel_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            ShortcutMenuSel_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    ShortcutMenuSel_SetIndex(sNewIndex);
//    oTxt = GetObjectByID('txtShortcutMenuSel_CheckListDescr_' + sNewIndex);
//    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	

function ShortcutMenuSel_SwapRow(i, j) {
    SwapValueByID('spnShortcutMenuSel_OptionName', 'html', i, j);
    SwapValueByID('hdShortcutMenuSel_OptionName', '', i, j);
    SwapValueByID('hdShortcutMenuSel_OptionID', '', i, j);
    SwapValueByID('hdShortcutMenuSel_IsDeleted', '', i, j);
    SwapAttributeByID('trShortcutMenuSel', '', 'display', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function ShortcutMenuSel_Save() {
    var i, iCol, str = '', strFldSep = "!~|", IsChecked = 0;

    for (i = ShortcutMenuSel_Heading_Rows; i < ShortcutMenuSel_Records; i++) {
        if (getInteger(GetValueByID('hdShortcutMenuSel_IsDeleted_' + i)) > 0) continue;

        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdShortcutMenuSel_OptionID_' + i)
		    + strFldSep + GetValueByID('hdShortcutMenuSel_OptionName_' + i);
    }

    //str = strTrans(strTrans(str, '<', '&lt;'), '>', '&gt;');
    SetValueByID('hdSaveDtl', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ShortcutMenuSel_showRow(sOptionID) {
    for (i = ShortcutMenuSel_Heading_Rows; i < ShortcutMenuSel_Records; i++) {
        if (GetValueByID('hdShortcutMenuSel_OptionID_' + i) == sOptionID) {
            ShortcutMenuSel_deleteRow(i, 0);
            ShortcutMenuSel_SetIndex(i);
            return true;
        }
    }
    return false;
}

function ShortcutMenuSel_deleteRow(iRow, iDelete) {
    SetValueByID('hdShortcutMenuSel_IsDeleted_' + iRow, '', iDelete);
    SetAttributeByID('trShortcutMenuSel_' + iRow, '', 'display', ((iDelete > 0) ? 'none' : ''));
}

function ShortcutMenuSel_MoveOut(iRow) {
    if (iRow < ShortcutMenuSel_Heading_Rows)
        iRow = ShortcutMenuSel_ListIndex;
    if (iRow < ShortcutMenuSel_Heading_Rows) return;

    if (getInteger(GetValueByID('hdShortcutMenuSel_IsDeleted_' + iRow)) == 1) return;

    var sOptID = GetValueByID('hdShortcutMenuSel_OptionID_' + iRow);
    if (!IsBlank(sOptID))
        ShortcutMenuAll_showRow(sOptID);

    ShortcutMenuSel_deleteRow(iRow, 1);

    // - Move to Next Row
    ShortcutMenuSel_SetIndex(++iRow);
}

// ================================================================================================
