// ============= Constants ========================================================================
//------ Constants ------//
    var tblStatDrill = null;
    var StatDrill_Cols = 0;
    var StatDrill_Heading_Rows = 0;
    var StatDrill_Records = 0;

    var StatDrill_ListIndex = -1;
    var StatDrill_Mode = 0;

    var StatDrill_ItemData = new Array();

    function StatDrill_setVars(iMode, iScreenType) {
        var sVal;

        StatDrill_Mode = iMode;
        tblStatDrill = GetObjectByID('StatDrill_Table');
        StatDrill_Cols = 2;       
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function StatDrill_SetIndex(iNewIndex) {
    if (iNewIndex == StatDrill_ListIndex) return;
    StatDrill_ListIndex = iNewIndex;
    jsTableSelectRow(tblStatDrill, iNewIndex, StatDrill_Heading_Rows);
    StatDrill_SetShuffleButtons();
}
// ================================================================================================

// ======================= Add ====================================================================
function StatDrill_addItem(sLevelDescr, sMainID) {
    if (tblStatDrill == null) return;
    var i, iRow, iVal, sVal, sHTML,  iWidth, objRow, objCell, aCells;

    iRow = StatDrill_Records;
    objRow = tblStatDrill.insertRow(iRow);
    StatDrill_Records++;

    objRow.setAttribute("id", "trStatDrill_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < StatDrill_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 			// 
                sHTML = "&nbsp;<span class='questext2'>" + (((iRow - StatDrill_Heading_Rows) == 0) ? "Column" : "Level " + (iRow - StatDrill_Heading_Rows)) + " -></span>&nbsp;";
                sHTML += "<input type='hidden' id='hdStatDrill_MainID_" + iRow + "' name='hdStatDrill_MainID_" + iRow + "' value='" + sMainID + "' />";
                break;
            case 1:             // Level Descr
                sHTML = "&nbsp;<span class='questext2' id='spnStatDrill_Descr_" + iRow + "' name='spnStatDrill_Descr_" + iRow + "'>" + sLevelDescr + "</span>";
                break;
           default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "95%" : "1%");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", "left", "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for

    objRow.setAttribute("onclick", "StatDrill_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
 
}
function StatDrill_SwapRow(i, j) {
    SwapValueByID('spnStatDrill_Descr', 'html', i, j);
    SwapValueByID('hdStatDrill_MainID', '', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function StatDrill_Save() {
    var str = '';
    for (i = StatDrill_Heading_Rows; i < StatDrill_Records; i++) {
        str = str + ((str == '') ? "" : "|") + GetValueByID('hdStatDrill_MainID_' + i);
    }
    SetValueByID('hdStatDrill_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// ================================================================================================

// ============= Shuffle Rows =====================================================================
function StatDrill_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnStatDrill_Col');
    if (oObj != null) {
        oObj.disabled = StatDrill_ListIndex <= StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records;
    } 
    
    oObj = GetObjectByID('btnStatDrill_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = StatDrill_ListIndex <= StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records;
    }

    oObj = GetObjectByID('btnStatDrill_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = StatDrill_ListIndex <= StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records;
    }

    oObj = GetObjectByID('btnStatDrill_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = StatDrill_ListIndex < StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records - 1;
    }

    oObj = GetObjectByID('btnStatDrill_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = StatDrill_ListIndex < StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records - 1;
    }

    oObj = GetObjectByID('btnStatDrill_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = StatDrill_ListIndex < StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records;
    }
}
function StatDrill_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (StatDrill_ListIndex < StatDrill_Heading_Rows) StatDrill_ListIndex = StatDrill_Heading_Rows;
    if (StatDrill_ListIndex >= StatDrill_Records) StatDrill_ListIndex = StatDrill_Records - 1;
    if (StatDrill_ListIndex < StatDrill_Heading_Rows || StatDrill_ListIndex >= StatDrill_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(StatDrill_ListIndex - StatDrill_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + StatDrill_Heading_Rows - 1;
        if (sNewIndex < StatDrill_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(StatDrill_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(StatDrill_Records - 1); }
    else // Up or Down
    { sNewIndex = StatDrill_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < StatDrill_Heading_Rows) sNewIndex = StatDrill_Heading_Rows;
    if (sNewIndex >= StatDrill_Records) sNewIndex = StatDrill_Records - 1;
    if (sNewIndex < StatDrill_Heading_Rows || sNewIndex >= StatDrill_Records || sNewIndex == StatDrill_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < StatDrill_ListIndex) {            // Moving Up
        for (i = StatDrill_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            StatDrill_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = StatDrill_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            StatDrill_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    StatDrill_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkStatDrill_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	