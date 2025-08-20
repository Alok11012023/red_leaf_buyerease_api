// ============= Constants ========================================================================
//------ Constants ------//
var tblShortcutMenuAll = null;
var ShortcutMenuAll_Cols = 0;
var ShortcutMenuAll_Heading_Rows = 0;
var ShortcutMenuAll_Records = 0;

var ShortcutMenuAll_ListIndex = -1;
var ShortcutMenuAll_Mode = 0;

function ShortcutMenuAll_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor = '';

    ShortcutMenuAll_Mode = iMode;
    ShortcutMenuAll_Cols = 2;

    tblShortcutMenuAll = GetObjectByID('ShortcutMenuAll_Table');

    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ShortcutMenuAll_SetIndex(iNewIndex) {
    if (iNewIndex >= ShortcutMenuAll_Records) iNewIndex = ShortcutMenuAll_Records - 1;
    if (iNewIndex < ShortcutMenuAll_Heading_Rows) iNewIndex = ShortcutMenuAll_Heading_Rows;
    if (iNewIndex == ShortcutMenuAll_ListIndex) return;
    ShortcutMenuAll_ListIndex = iNewIndex;
    jsTableSelectRow(tblShortcutMenuAll, iNewIndex, ShortcutMenuAll_Heading_Rows);
    ShortcutMenuAll_SetButtonState();
}
function ShortcutMenuAll_SetButtonState() {
    var bVal;
    bVal = (ShortcutMenuAll_ListIndex >= ShortcutMenuAll_Heading_Rows && ShortcutMenuAll_ListIndex < ShortcutMenuAll_Records);
    if (bVal) bVal = (getInteger(GetValueByID('hdShortcutMenuAll_LevelID_' + ShortcutMenuAll_ListIndex)) == 1);
    if (bVal) bVal = (getInteger(GetValueByID('hdShortcutMenuAll_IsDeleted_' + ShortcutMenuAll_ListIndex)) < 1);
    SetAttributeByID('btnShortcutMenuAll_MoveOut', '', 'disabled', !bVal);
}

// ================================================================================================

// ============= Heading & Add ====================================================================
function ShortcutMenuAll_addItem(sOptionName, sOptionID, iLevelID, sParentID, sMenuID, iDeleted) {
if (tblShortcutMenuAll == null) return;

var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = ShortcutMenuAll_Records;
    objRow = tblShortcutMenuAll.insertRow(iRow);
    ShortcutMenuAll_Records++;

    objRow.setAttribute("id", 'trShortcutMenuAll_' + iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (iDeleted > 0) objRow.style.display = "none";

    objCell = objRow.insertCell(0);

   // ------ Put Indent -------------------------------------------------
    if (iLevelID < 1) {
        objCell.colSpan = "2";
        iWidth = "100%";
    }
    else {
        objCell.innerHTML = "&nbsp;&nbsp;&nbsp;";
        sAlign = "left";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", "left", "middle", "1%");
        jsTableSetCellBorder(objCell, 0, 0, 0, 0);

        objCell = objRow.insertCell(1);
        iWidth = "99%";
    }
   // -------------------------------------------------------------------

   // ------ Put Data ---------------------------------------------------
    sHTML = "<span id='spnShortcutMenuAll_OptionName_" + iRow + "' name ='spnShortcutMenuAll_OptionName_" + iRow + "' "
        + " class='" + ((iLevelID < 1) ? 'questext2Big' : 'questext2') + "' >" + sOptionName + "</span>&nbsp;";
    sHTML += "<input type='hidden' id='hdShortcutMenuAll_OptionName_" + iRow + "' name='hdShortcutMenuAll_OptionName_" + iRow + "' value = '" + sOptionName + "'/>"
            + "<input type='hidden' id='hdShortcutMenuAll_OptionID_" + iRow + "' name='hdShortcutMenuAll_OptionID_" + iRow + "' value = '" + sOptionID + "'/>"
            + "<input type='hidden' id='hdShortcutMenuAll_LevelID_" + iRow + "' name='hdShortcutMenuAll_LevelID_" + iRow + "' value = '" + iLevelID + "'/>"
            + "<input type='hidden' id='hdShortcutMenuAll_ParentID_" + iRow + "' name='hdShortcutMenuAll_ParentID_" + iRow + "' value = '" + sParentID + "'/>"
            + "<input type='hidden' id='hdShortcutMenuAll_MenuID_" + iRow + "' name='hdShortcutMenuAll_MenuID_" + iRow + "' value = '" + sMenuID + "'/>"
            + "<input type='hidden' id='hdShortcutMenuAll_IsDeleted_" + iRow + "' name='hdShortcutMenuAll_IsDeleted_" + iRow + "' value = '" + iDeleted + "' />";

    objCell.innerHTML = sHTML;
    sAlign = "left";

    jsTableSetCellFormat(objCell, "lighter", "xx-small", "left", "middle", iWidth);
    jsTableSetCellBorder(objCell, 0, 0, 0, 0);
    // -------------------------------------------------------------------

    if (iLevelID > 0) {
        objRow.setAttribute("onclick", "ShortcutMenuAll_SetIndex(" + iRow + ");");
        objRow.setAttribute("ondblclick", "ShortcutMenuAll_MoveOut(" + iRow + ");");

        if(ShortcutMenuAll_ListIndex < ShortcutMenuAll_Heading_Rows)
            ShortcutMenuAll_SetIndex(iRow);
    }


}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ShortcutMenuAll_showRow(sOptionID) {
    for (i = ShortcutMenuAll_Heading_Rows; i < ShortcutMenuAll_Records; i++) {
        if (GetValueByID('hdShortcutMenuAll_OptionID_' + i) == sOptionID) {
            ShortcutMenuAll_deleteRow(i, 0);
            ShortcutMenuAll_SetIndex(i);
            return true;
        }
    }
    return false;
}
function ShortcutMenuAll_deleteRow(iRow, iDelete) {
    SetValueByID('hdShortcutMenuAll_IsDeleted_' + iRow, '', iDelete);
    SetAttributeByID('trShortcutMenuAll_' + iRow, '', 'display', ((iDelete > 0) ? 'none' : ''));
}

function ShortcutMenuAll_MoveOut(iRow) {
    if (iRow < ShortcutMenuAll_Heading_Rows)
        iRow = ShortcutMenuAll_ListIndex;
    if (iRow < ShortcutMenuAll_Heading_Rows)  return;

    if (getInteger(GetValueByID('hdShortcutMenuAll_LevelID_' + iRow)) != 1) return;
    if (getInteger(GetValueByID('hdShortcutMenuAll_IsDeleted_' + iRow)) == 1) return;

    var sOptID = GetValueByID('hdShortcutMenuAll_OptionID_' + iRow);
    if (IsBlank(sOptID)) return;

    if (!ShortcutMenuSel_showRow(sOptID)) {
        ShortcutMenuSel_addItem(GetValueByID('hdShortcutMenuAll_OptionName_' + iRow), sOptID, -1);
        ShortcutMenuSel_SetIndex(ShortcutMenuSel_Records - 1);
    }

    ShortcutMenuAll_deleteRow(iRow, 1);

    // - Move to Next Row
    while (IsBlank(GetValueByID('hdShortcutMenuAll_OptionID_' + (++iRow)))) { }
    ShortcutMenuAll_SetIndex(iRow);
}

// ================================================================================================
