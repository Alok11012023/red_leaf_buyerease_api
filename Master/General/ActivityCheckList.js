// ============= Constants ========================================================================
//------ Constants ------//
var tblActivityCheckList = null;
var ActivityCheckList_Cols = 0;
var ActivityCheckList_Heading_Rows = 0;
var ActivityCheckList_Records = 0;

var ActivityCheckList_ListIndex = -1;
var ActivityCheckList_Mode = 0;

function ActivityCheckList_setVars(iMode, iScreenType,sHeading) {

    var sVal, sHelpAnchor;

    ActivityCheckList_Mode = iMode;

    tblActivityCheckList = GetObjectByID('ActivityCheckList_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;"
        + "|<input type='checkbox' name='chkActivityCheckList_IncludeAll' id='chkActivityCheckList_IncludeAll' value='1' onclick=SetArrayValueByID('chkActivityCheckList_Include','chk',this.checked,ActivityCheckList_Records,true) style='visibility:hidden' />"
        + "|&nbsp;Particulars&nbsp;"
        + "|&nbsp;<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('495') >Group</a>&nbsp;"
        + "|&nbsp;Discussed&nbsp;|&nbsp;Discussed On&nbsp;|&nbsp;Done On&nbsp;";
    ActivityCheckList_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ActivityCheckList_SetIndex(iNewIndex) {
    if (iNewIndex >= ActivityCheckList_Records) return;
    if (iNewIndex == ActivityCheckList_ListIndex) return;
    ActivityCheckList_ListIndex = iNewIndex;
    jsTableSelectRow(tblActivityCheckList, iNewIndex, ActivityCheckList_Heading_Rows);
    ActivityCheckList_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ActivityCheckList_putHeading(sHeading) {
    if (tblActivityCheckList == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblActivityCheckList.rows[0];
    if (objRow == undefined) {
        objRow = tblActivityCheckList.insertRow(ActivityCheckList_Records);
        ActivityCheckList_Records++;
    }
    ActivityCheckList_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ActivityCheckList_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='NinePX Bold'>" + aCells[i] + "</span>";

        iWidth = ((i==2) ? "60%": ((i == 3) ? "15%" :  "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ActivityCheckList_addItem(sRowID, sCheckListDescr, iSelected, sPPMGroupID, iSeqNo, iDiscussed, iDiscussedOn, iDoneOn) {
    if (tblActivityCheckList == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    ActivityCheckList_Cols = 7;

    iRow = ActivityCheckList_Records;
    objRow = tblActivityCheckList.insertRow(iRow);
    ActivityCheckList_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ActivityCheckList_Heading_Rows);

    for (i = 0; i < ActivityCheckList_Cols; i++) {
        objCell = objRow.insertCell(i); 
        switch (i) {
            case 0:             // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ActivityCheckList_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdActivityCheckList_RowID_" + iRow + "' id='hdActivityCheckList_RowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdActivityCheckList_SeqNo_" + iRow + "' id='hdActivityCheckList_SeqNo_" + iRow + "' value='" + iSeqNo + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkActivityCheckList_Include_" + iRow + "' name='chkActivityCheckList_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + ((ActivityCheckList_Mode > 0) ? "" : " disabled ") + " />";
                break;

            case 2:         // Description
                sHTML = "<input type=text name='txtActivityCheckList_CheckListDescr_" + iRow + "' id='txtActivityCheckList_CheckListDescr_" + iRow + "' "
                    + " value='" + sCheckListDescr + "' maxlength='100' " + ((ActivityCheckList_Mode > 0) ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%; background-color: transparent' />";
                break;

            case 3:         // Group Combo
                sHTML = BuildComboString("cboActivityCheckList_PPMGroupID_" + iRow + "", ActivityCheckList_PPMGroupArray, sPPMGroupID, ActivityCheckList_Mode, "100px", true, "", "", "", "");
                break;

            case 4:         // Discussed
                sHTML = "<input type='checkbox' id='chkActivityCheckList_Discussed_" + iRow + "' name='chkActivityCheckList_Discussed_" + iRow + "' "
                    + " value='1' " + ((iDiscussed > 0) ? " checked " : "") + " " + ((ActivityCheckList_Mode > 0) ? "" : " disabled ") + " />";
                break;
            case 5:         // Discussed On
                sHTML = "<input type='checkbox' id='chkActivityCheckList_DiscussedOn_" + iRow + "' name='chkActivityCheckList_DiscussedOn_" + iRow + "' "
                    + " value='1' " + ((iDiscussedOn > 0) ? " checked " : "") + " " + ((ActivityCheckList_Mode > 0) ? "" : " disabled ") + " />";
                break;
            case 6:         // Done On
                sHTML = "<input type='checkbox' id='chkActivityCheckList_DoneOn_" + iRow + "' name='chkActivityCheckList_DoneOn_" + iRow + "' "
                    + " value='1' " + ((iDoneOn > 0) ? " checked " : "") + " " + ((ActivityCheckList_Mode > 0) ? "" : " disabled ") + " />";
                break;

            default:         // Sr No
                continue; break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "60%" : ((i == 3) ? "15%" : "1%"));
        sAlign = ((i == 0) ? "right" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "ActivityCheckList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//

    sVal = (ActivityCheckList_Records > ActivityCheckList_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkActivityCheckList_IncludeAll', 'chk', 'visibility', sVal);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ActivityCheckList_AddActivity() {
    ActivityCheckList_addItem('', '', 1, '', 0, 1, 0, 0);

    // --- Focus on New Row ----------------
    ActivityCheckList_SetIndex(getInteger(ActivityCheckList_Records) - 1);
    var oTxt = GetObjectByID('txtActivityCheckList_CheckListDescr_' + (getInteger(ActivityCheckList_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

// ============= Shuffle Rows =====================================================================
function ActivityCheckList_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnActivityCheckList_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = ActivityCheckList_ListIndex <= ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records;
    }

    oObj = GetObjectByID('btnActivityCheckList_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = ActivityCheckList_ListIndex <= ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records;
    }

    oObj = GetObjectByID('btnActivityCheckList_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = ActivityCheckList_ListIndex < ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records - 1;
    }

    oObj = GetObjectByID('btnActivityCheckList_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = ActivityCheckList_ListIndex < ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records - 1;
    }

    oObj = GetObjectByID('btnActivityCheckList_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = ActivityCheckList_ListIndex < ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records;
    }
}
function ActivityCheckList_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (ActivityCheckList_ListIndex < ActivityCheckList_Heading_Rows) ActivityCheckList_ListIndex = ActivityCheckList_Heading_Rows;
    if (ActivityCheckList_ListIndex >= ActivityCheckList_Records) ActivityCheckList_ListIndex = ActivityCheckList_Records - 1;
    if (ActivityCheckList_ListIndex < ActivityCheckList_Heading_Rows || ActivityCheckList_ListIndex >= ActivityCheckList_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(ActivityCheckList_ListIndex - ActivityCheckList_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + ActivityCheckList_Heading_Rows - 1;
        if (sNewIndex < ActivityCheckList_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(ActivityCheckList_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(ActivityCheckList_Records - 1); }
    else // Up or Down
    { sNewIndex = ActivityCheckList_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < ActivityCheckList_Heading_Rows) sNewIndex = ActivityCheckList_Heading_Rows;
    if (sNewIndex >= ActivityCheckList_Records) sNewIndex = ActivityCheckList_Records - 1;
    if (sNewIndex < ActivityCheckList_Heading_Rows || sNewIndex >= ActivityCheckList_Records || sNewIndex == ActivityCheckList_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < ActivityCheckList_ListIndex) {            // Moving Up
        for (i = ActivityCheckList_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            ActivityCheckList_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = ActivityCheckList_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            ActivityCheckList_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    ActivityCheckList_SetIndex(sNewIndex);
    oTxt = GetObjectByID('txtActivityCheckList_CheckListDescr_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	

function ActivityCheckList_SwapRow(i, j) {
    SwapValueByID('txtActivityCheckList_CheckListDescr', '', i, j);
    SwapValueByID('hdActivityCheckList_RowID', '', i, j);
    //SwapValueByID('hdActivityCheckList_SeqNo', '', i, j);
    SwapValueByID('chkActivityCheckList_Include', 'chk', i, j);
    SwapValueByID('cboActivityCheckList_PPMGroupID', '', i, j);
    SwapValueByID('chkActivityCheckList_Discussed', 'chk', i, j);
    SwapValueByID('chkActivityCheckList_DiscussedOn', 'chk', i, j);
    SwapValueByID('chkActivityCheckList_DoneOn', 'chk', i, j);
}

function ActivityCheckList_SaveActivityCheckList() {
    var i, str = '', strFldSep = "!~|", sAllKeys = '', sKey = '';

    for (i = ActivityCheckList_Heading_Rows; i < ActivityCheckList_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('chkActivityCheckList_Include_' + i, 'chk')) {
            sKey = GetValueByID('txtActivityCheckList_CheckListDescr_' + i);
            if (!IsBlank(sKey) && sAllKeys.indexOf('|' + sKey.toLowerCase() + '|') >= 0) {
                ActivityCheckList_SetIndex(i);
                alert(sKey + ' is duplicate.\n\nCheck-list cannot be saved.\nYou may also mark it to remove.');
                return false;
            }
            sAllKeys += '|' + sKey.toLowerCase() + '|';
        } // End Validation

        str += ((str == '') ? "" : "|~!")
		    + i + strFldSep + GetValueByID('hdActivityCheckList_RowID_' + i)
		    + strFldSep + GetValueByID('txtActivityCheckList_CheckListDescr_' + i)
		    + strFldSep + GetValueByID('chkActivityCheckList_Include_' + i, 'nchk')
		    + strFldSep + GetValueByID('cboActivityCheckList_PPMGroupID_' + i)
		    + strFldSep + GetValueByID('chkActivityCheckList_Discussed_' + i, 'nchk')
		    + strFldSep + GetValueByID('chkActivityCheckList_DiscussedOn_' + i, 'nchk')
		    + strFldSep + GetValueByID('chkActivityCheckList_DoneOn_' + i, 'nchk');
    }
    SetValueByID('hdSave', '', str);
    return true;
}
// ================================================================================================
