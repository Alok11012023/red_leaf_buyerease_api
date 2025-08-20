// ============= Constants ========================================================================
//------ Constants ------//
var tblSizeGroup = null;
var SizeGroup_Cols = 0;
var SizeGroup_Heading_Rows = 0;
var SizeGroup_Records = 0;

var SizeGroup_ListIndex = -1;
var SizeGroup_Mode = 0;

function SizeGroup_setVars(iMode, iScreenType,sHeading) {

    var sVal, sHelpAnchor;

    SizeGroup_Mode = iMode;

    tblSizeGroup = GetObjectByID('SizeGroup_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "No.|Size(s)|Default";
    if (SizeGroup_Mode > 0) {
        sVal += "|Remove";
    }
    SizeGroup_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SizeGroup_SetIndex(iNewIndex) {
    if (iNewIndex >= SizeGroup_Records) return;
    if (iNewIndex == SizeGroup_ListIndex) return;
    SizeGroup_ListIndex = iNewIndex;
    jsTableSelectRow(tblSizeGroup, iNewIndex, SizeGroup_Heading_Rows);
    SizeGroup_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SizeGroup_putHeading(sHeading) {
    if (tblSizeGroup == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblSizeGroup.rows[0];
    if (objRow == undefined) {
        objRow = tblSizeGroup.insertRow(SizeGroup_Records);
        SizeGroup_Records++;
    }
    SizeGroup_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SizeGroup_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 1) ? "70%" : "10%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function SizeGroup_addItem(sRowID, sSeqNo, sSizeGroupDescr, sDefaultID, sRemoveFlag) {
    if (tblSizeGroup == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    SizeGroup_Cols = 4;

    iRow = SizeGroup_Records;
    objRow = tblSizeGroup.insertRow(iRow);
    SizeGroup_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SizeGroup_Heading_Rows);

    for (i = 0; i < SizeGroup_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) { 
            case 1:         // Description
                sHTML = "<input type=text name=txtSizeGroup_Activity_" + iRow + " id=txtSizeGroup_Activity_" + iRow + " value='" + sSizeGroupDescr + "' maxlength=100 class='InputNoBorder' style='width:100%; background-color: transparent' />" +
    				            "<input type=hidden name=txtSizeGroup_RowID_" + iRow + " id=txtSizeGroup_RowID_" + iRow + " style=Height:0px;Width:0px value='" + sRowID + "'>" +
				                "<input type=hidden name=hdSizeGroup_SeqNo_" + iRow + " id=hdSizeGroup_SeqNo_" + iRow + " value='" + sSeqNo + "'>";
                break;
            case 2:         // Default
                sHTML = "<input type=radio id=rdSizeGroup_Default_" + iRow + " name=rdSizeGroup_Default " + ((SizeGroup_Mode == 0) ? " disabled " : "") + " value='" + SizeGroup_Records + "' style='font-size: x-small; color: #466542' " + ((sDefaultID == "1") ? " checked " : "") + " />";
                break;
            case 3:         // Remove Flag
                sHTML = "<input type=checkbox id=chkSizeGroup_Remove_" + iRow + " name=chkSizeGroup_Remove_" + iRow + " " + ((sRemoveFlag == "1") ? " checked " : "") + " value='" + sRowID + "' />";
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - SizeGroup_Heading_Rows + 1) + ".&nbsp;</span>"
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "70%" : "10%");
        sAlign = ((i == 1) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "SizeGroup_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function SizeGroup_AddRows() {
    SizeGroup_addItem('', '0', '', '1','0');

    // --- Focus on New Row ----------------
    SizeGroup_SetIndex(getInteger(SizeGroup_Records) - 1);
    var oTxt = GetObjectByID('txtSizeGroup_Activity_' + (getInteger(SizeGroup_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

// ============= Shuffle Rows =====================================================================
function SizeGroup_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnSizeGroup_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = SizeGroup_ListIndex <= SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records;
    }

    oObj = GetObjectByID('btnSizeGroup_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = SizeGroup_ListIndex <= SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records;
    }

    oObj = GetObjectByID('btnSizeGroup_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = SizeGroup_ListIndex < SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records - 1;
    }

    oObj = GetObjectByID('btnSizeGroup_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = SizeGroup_ListIndex < SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records - 1;
    }

    oObj = GetObjectByID('btnSizeGroup_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = SizeGroup_ListIndex < SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records;
    }
}
function SizeGroup_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (SizeGroup_ListIndex < SizeGroup_Heading_Rows) SizeGroup_ListIndex = SizeGroup_Heading_Rows;
    if (SizeGroup_ListIndex >= SizeGroup_Records) SizeGroup_ListIndex = SizeGroup_Records - 1;
    if (SizeGroup_ListIndex < SizeGroup_Heading_Rows || SizeGroup_ListIndex >= SizeGroup_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(SizeGroup_ListIndex - SizeGroup_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + SizeGroup_Heading_Rows - 1;
        if (sNewIndex < SizeGroup_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(SizeGroup_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(SizeGroup_Records - 1); }
    else // Up or Down
    { sNewIndex = SizeGroup_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < SizeGroup_Heading_Rows) sNewIndex = SizeGroup_Heading_Rows;
    if (sNewIndex >= SizeGroup_Records) sNewIndex = SizeGroup_Records - 1;
    if (sNewIndex < SizeGroup_Heading_Rows || sNewIndex >= SizeGroup_Records || sNewIndex == SizeGroup_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < SizeGroup_ListIndex) {            // Moving Up
        for (i = SizeGroup_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            SizeGroup_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = SizeGroup_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            SizeGroup_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    SizeGroup_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkSizeGroup_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	

function SizeGroup_SwapRow(i, j) {
    SwapValueByID('txtSizeGroup_Activity', '', i, j);
    SwapValueByID('txtSizeGroup_RowID', '', i, j);
    //SwapValueByID('hdSizeGroup_SeqNo', '', i, j);
    SwapValueByID('rdSizeGroup_Default', 'chk', i , j );
    SwapValueByID('chkSizeGroup_Remove', 'chk', i, j);
}

function SizeGroup_SaveSizeGroup() {
    var i, jTotalSizes = 0, strSizeDetail = '', allSizes = '', oneSize = '';
    var oTxtActivity, oChkRemove, oTxtRowID, oRdDefault;
    for (i = SizeGroup_Heading_Rows; i < SizeGroup_Records; i++) {

        oTxtActivity = GetObjectByID('txtSizeGroup_Activity_' + (i));
        oChkRemove = GetObjectByID('chkSizeGroup_Remove_' + (i));
        oTxtRowID = GetObjectByID('txtSizeGroup_RowID_' + (i));
        oRdDefault = GetObjectByID('rdSizeGroup_Default_' + (i));

        if (oTxtActivity != null && oChkRemove != null && oTxtRowID != null && oRdDefault != null) {

            if (!IsBlank(oTxtActivity.value) && !oChkRemove.checked) {
                oneSize = '|' + oTxtActivity.value + '|';
                if (allSizes.indexOf(oneSize) >= 0) {
                    alert("The Size " + oTxtActivity.value + " is already defined.\n\nCannot define the same size again.");
                    oTxtActivity.focus();
                    return false;
                }
                allSizes += oneSize;
                jTotalSizes += 1;
            }

            strSizeDetail += ((strSizeDetail == '') ? "" : "~")
                                        + oTxtRowID.value + '|' + i
                                        + '|' + oTxtActivity.value
                                        + '|' + ((oRdDefault.checked) ? 1 : 0)
                                        + '|' + ((oChkRemove.checked) ? 1 : 0);
        }
    }
    if (jTotalSizes < 1) {
        alert("Atleast ONE Size is MUST!!");
        return false;
    }
    SetValueByID('hdSave', '', strSizeDetail);
    return true;
}
// ================================================================================================
