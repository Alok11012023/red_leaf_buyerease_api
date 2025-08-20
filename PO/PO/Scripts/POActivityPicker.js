// ============= Constants ========================================================================
//------ Constants ------//
    var tblPOActivityPicker = null;
    var POActivityPicker_Cols = 0;
    var POActivityPicker_Heading_Rows = 0;
    var POActivityPicker_Records = 0;

    var POActivityPicker_ListIndex = -1;
    var POActivityPicker_Mode = 0;

    var POActivityPicker_ItemData = new Array();

    function POActivityPicker_setVars(iMode, iScreenType) {
        var sVal;

        POActivityPicker_Mode = iMode;

        tblPOActivityPicker = GetObjectByID('POActivityPicker_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = "&nbsp;"
            + "|<input type='checkBox' name='chkPOActivityPicker_SelectAll' id='chkPOActivityPicker_SelectAll' onclick='POActivityPicker_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
            + "|Column Name";

        POActivityPicker_putHeading(sVal);
        // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function POActivityPicker_SetIndex(iNewIndex) {
    if (iNewIndex == POActivityPicker_ListIndex) return;
    POActivityPicker_ListIndex = iNewIndex;
    jsTableSelectRow(tblPOActivityPicker, iNewIndex, POActivityPicker_Heading_Rows);
    POActivityPicker_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function POActivityPicker_putHeading(sHeading) {
    if (tblPOActivityPicker == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblPOActivityPicker.rows[0];
	if (objRow == undefined) {
	    objRow = tblPOActivityPicker.insertRow(POActivityPicker_Records);
	    POActivityPicker_Records++;
	}
	POActivityPicker_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	POActivityPicker_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 2) ? "98%" : "1%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function POActivityPicker_addItem(sColumnName, sColumnNo, sIsInclude) {
    if (tblPOActivityPicker == null) return;
    //if(POActivityPicker_Mode < 1 && !sIsInclude) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    iRow = POActivityPicker_Records;
    objRow = tblPOActivityPicker.insertRow(iRow);
    POActivityPicker_Records++;

    POActivityPicker_ItemData[iRow] = sColumnNo;	

    objRow.setAttribute("id", "trPOActivityPicker_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    //if (!sIsInclude) objRow.style.display = "none";

    for (i = 0; i < POActivityPicker_Cols; i++) {
        objCell = objRow.insertCell(i);
       
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - POActivityPicker_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' id='hdPOActivityPicker_ColumnNo_" + iRow + "' name='hdPOActivityPicker_ColumnNo_" + iRow + "' value='" + sColumnNo + "' />";
                break;
            case 1:             // Include
                sHTML = "&nbsp;<input type='checkbox' id='chkPOActivityPicker_Include_" + iRow + "' name='chkPOActivityPicker_Include_" + iRow + "' "
                    + " value='1' " + (sIsInclude ? " checked " : " ") + " "
                    + " " + ((POActivityPicker_Mode > 0) ? "" : " disabled ") + " />&nbsp;";
                break;
            case 2:
                sHTML = "<a id='ancPOActivityPicker_ColumnName_" + iRow + "' name='ancPOActivityPicker_ColumnName_" + iRow + "' class='questext' "
                    + " href=javascript:POActivityPicker_SetCheckBoxByID('chkPOActivityPicker_Include_" + iRow + "') >" + sColumnName + "</a>&nbsp;"
                break;
           default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2) ? "95%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for

    objRow.setAttribute("onclick", "POActivityPicker_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkPOActivityPicker_SelectAll', 'chk', 'visibility', (POActivityPicker_Mode > 0 && POActivityPicker_Records > POActivityPicker_Heading_Rows + 1 ? "visible" : "hidden"));

     // POActivityPicker_SetIndex(iRow);
 
}
function POActivityPicker_SwapRow(i, j) {
    SwapValueByID('ancPOActivityPicker_ColumnName', 'html', i, j);
    SwapValueByID('hdPOActivityPicker_ColumnNo', '', i, j);
    SwapValueByID('chkPOActivityPicker_Include', 'chk', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function POActivityPicker_Save() {
    var str = '';
    var iCheckedCount = 0, IsChecked = false;
    if (POActivityPicker_Records < 1) return true;
    for (i = POActivityPicker_Heading_Rows; i < POActivityPicker_Records; i++) {
        IsChecked = GetValueByID('chkPOActivityPicker_Include_' + i, 'nchk', i);
        iCheckedCount += IsChecked;
        str += ((str == '') ? "" : "|~!") + i + '|';
        str += GetValueByID('hdPOActivityPicker_ColumnNo_'+i) + '|';
        str += IsChecked;
    }
    if (iCheckedCount < 1) {
        alert("Please select atleast one Activity to display.")
        return false;
    }
    SetValueByID('hdPOActivityPicker_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function POActivityPicker_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkPOActivityPicker_Include', 'chk', IsChecked, POActivityPicker_Records, false);
}

function POActivityPicker_SetCheckBoxByID(sObj) {
    var oObj = GetObjectByID(sObj);
    if (oObj == null) return;
    oObj.checked = !oObj.checked;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function POActivityPicker_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnPOActivityPicker_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = POActivityPicker_ListIndex <= POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records;
    }

    oObj = GetObjectByID('btnPOActivityPicker_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = POActivityPicker_ListIndex <= POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records;
    }

    oObj = GetObjectByID('btnPOActivityPicker_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = POActivityPicker_ListIndex < POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records - 1;
    }

    oObj = GetObjectByID('btnPOActivityPicker_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = POActivityPicker_ListIndex < POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records - 1;
    }

    oObj = GetObjectByID('btnPOActivityPicker_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = POActivityPicker_ListIndex < POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records;
    }
}
function POActivityPicker_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (POActivityPicker_ListIndex < POActivityPicker_Heading_Rows) POActivityPicker_ListIndex = POActivityPicker_Heading_Rows;
    if (POActivityPicker_ListIndex >= POActivityPicker_Records) POActivityPicker_ListIndex = POActivityPicker_Records - 1;
    if (POActivityPicker_ListIndex < POActivityPicker_Heading_Rows || POActivityPicker_ListIndex >= POActivityPicker_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(POActivityPicker_ListIndex - POActivityPicker_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + POActivityPicker_Heading_Rows - 1;
        if (sNewIndex < POActivityPicker_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(POActivityPicker_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(POActivityPicker_Records - 1); }
    else // Up or Down
    { sNewIndex = POActivityPicker_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < POActivityPicker_Heading_Rows) sNewIndex = POActivityPicker_Heading_Rows;
    if (sNewIndex >= POActivityPicker_Records) sNewIndex = POActivityPicker_Records - 1;
    if (sNewIndex < POActivityPicker_Heading_Rows || sNewIndex >= POActivityPicker_Records || sNewIndex == POActivityPicker_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < POActivityPicker_ListIndex) {            // Moving Up
        for (i = POActivityPicker_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            POActivityPicker_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = POActivityPicker_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            POActivityPicker_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    POActivityPicker_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkPOActivityPicker_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	