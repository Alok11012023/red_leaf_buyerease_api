// ============= Constants ========================================================================
//------ Constants ------//
var tblQuestions = null;
var Questions_Cols = 0;
var Questions_Heading_Rows = 0;
var Questions_Records = 0;

var Questions_ListIndex = -1;
var Questions_Mode = 0;

function Questions_setVars(iMode, iScreenType,sHeading) {

    var sVal;

    Questions_Mode = iMode;

    tblQuestions = GetObjectByID('Questions_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No."
            + "|" + ((Questions_Mode != 0) ? "<a class='AncHomePage XXSmall' href='javascript:Questions_AddActivity()'>Add<br />Particular(s)</a>" : "Particular(s)")
            + "|Critical|Max<br />Marks|Remove";
    Questions_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Questions_SetIndex(iNewIndex) {
    if (iNewIndex >= Questions_Records) return;
    if (iNewIndex == Questions_ListIndex) return;
    Questions_ListIndex = iNewIndex;
    jsTableSelectRow(tblQuestions, iNewIndex, Questions_Heading_Rows);
    Questions_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Questions_putHeading(sHeading) {
    if (tblQuestions == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblQuestions.rows[0];
    if (objRow == undefined) {
        objRow = tblQuestions.insertRow(Questions_Records);
        Questions_Records++;
    }
    Questions_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Questions_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i==3)? "15%": ((i == 1) ? "75%" :  "3%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Questions_addItem(sPRowID, iSeqNo, sQuesDescr, iCritical, iMaxMarks, iRemoveFlag) {
    if (tblQuestions == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Questions_Records;
    objRow = tblQuestions.insertRow(iRow);
    Questions_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) sPRowID = 'New ' + (iRow - Questions_Heading_Rows);

    for (i = 0; i < Questions_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:    // Sr No
                sHTML = "<span class='questext2'>" + (iRow - Questions_Heading_Rows + 1) + ".&nbsp;</span>"
                        + "<input type='hidden' id='hdQuestions_pRowID_" + iRow + "' name='hdQuestions_pRowID_" + iRow + "' value='" + sPRowID + "' />"
                        + "<input type='hidden' id='hdQuestions_SeqNo_" + iRow + "' name='hdQuestions_SeqNo_" + iRow + "'  value='" + iSeqNo + "' />"
                break;
            case 1:         // Questions
                sHTML = "<textarea  id='txtQuestions_QuesDescr_" + iRow + "' name='txtQuestions_QuesDescr_" + iRow + "' " + ((Questions_Mode == 0) ? " readonly " : "") + " class='InputNoBorder XXSmall' style='background-color:transparent;width:100%' onblur='CheckTextAreaLength(this,2000)'>" + strTrans(sQuesDescr, "<br>", "\n") + "</textarea>";
                break;
            case 2:         // Critical
                sHTML = "<input type='checkbox' id='chkQuestions_Critical_" + iRow + "' name='chkQuestions_Critical_" + iRow + "' " + ((iCritical == "1") ? " checked " : "") + " value='" + sPRowID + "' " + ((Questions_Mode == 0) ? " disabled " : "") + " />";
                break;
            case 3:         // Max Marks
                sHTML = "<input type='text' id='txtQuestions_MaxMarks_" + iRow + "' name='txtQuestions_MaxMarks_" + iRow + "' maxlength=4  value='" + iMaxMarks + "' " + ((Questions_Mode == 0) ? " ReadOnly " : "") + " class='InputNoBorder XXSmall' style='BACKGROUND-COLOR:transparent;Width:100%;Text-Align:Right' onblur='checkInteger(this,0)'>";
                break;
            case 4:         // Remove
                sHTML = "<input type='checkbox' id='ChkQuestions_Rem_" + iRow + "' name='ChkQuestions_Rem_" + iRow + "' style=width: 10px " + ((Questions_Mode == 0) ? " disabled " : "") + " " + ((iRemoveFlag == "1") ? " checked " : "") + " value='" + sPRowID + "')>";
                break;
            default:
                continue;
                break; 
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 3) ? "15%" : ((i == 1) ? "75%" : "3%"));
        sAlign = ((i == 1) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Questions_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function Questions_AddActivity() {
    Questions_addItem('', 0, '', 0,'', 0);

    // --- Focus on New Row ----------------
    Questions_SetIndex(getInteger(Questions_Records) - 1);
    SetAttributeByID('txtQuestions_QuesDescr_' + (getInteger(Questions_Records) - 1), '', 'focus', '');
}

// ============= Shuffle Rows =====================================================================
function Questions_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnQuestions_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = Questions_ListIndex <= Questions_Heading_Rows || Questions_ListIndex >= Questions_Records;
    }

    oObj = GetObjectByID('btnQuestions_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = Questions_ListIndex <= Questions_Heading_Rows || Questions_ListIndex >= Questions_Records;
    }

    oObj = GetObjectByID('btnQuestions_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = Questions_ListIndex < Questions_Heading_Rows || Questions_ListIndex >= Questions_Records - 1;
    }

    oObj = GetObjectByID('btnQuestions_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = Questions_ListIndex < Questions_Heading_Rows || Questions_ListIndex >= Questions_Records - 1;
    }

    oObj = GetObjectByID('btnQuestions_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = Questions_ListIndex < Questions_Heading_Rows || Questions_ListIndex >= Questions_Records;
    }
}
function Questions_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (Questions_ListIndex < Questions_Heading_Rows) Questions_ListIndex = Questions_Heading_Rows;
    if (Questions_ListIndex >= Questions_Records) Questions_ListIndex = Questions_Records - 1;
    if (Questions_ListIndex < Questions_Heading_Rows || Questions_ListIndex >= Questions_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(Questions_ListIndex - Questions_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + Questions_Heading_Rows - 1;
        if (sNewIndex < Questions_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(Questions_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(Questions_Records - 1); }
    else // Up or Down
    { sNewIndex = Questions_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < Questions_Heading_Rows) sNewIndex = Questions_Heading_Rows;
    if (sNewIndex >= Questions_Records) sNewIndex = Questions_Records - 1;
    if (sNewIndex < Questions_Heading_Rows || sNewIndex >= Questions_Records || sNewIndex == Questions_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < Questions_ListIndex) {            // Moving Up
        for (i = Questions_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            Questions_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = Questions_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            Questions_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    Questions_SetIndex(sNewIndex);
    oTxt = GetObjectByID('txtQuestions_CheckListDescr_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	

function Questions_SwapRow(i, j) {
    SwapValueByID('hdQuestions_pRowID', '', i, j);
    SwapValueByID('txtQuestions_QuesDescr', '', i, j);
    SwapValueByID('txtQuestions_MaxMarks', '', i, j);
    SwapValueByID('chkQuestions_Critical', 'chk', i, j);
    SwapValueByID('ChkQuestions_Rem', 'chk', i, j);
}

function Questions_Save() {
    var i, strQuesDetail = '';

    for (i = Questions_Heading_Rows; i < Questions_Records; i++) {
        strQuesDetail = strQuesDetail + ((strQuesDetail == '') ? "" : "~") +
			            GetValueByID('hdQuestions_pRowID_' + (i)) +
                        '|' + GetValueByID('txtQuestions_QuesDescr_' + (i)) +
			            '|' + GetValueByID('chkQuestions_Critical_' + (i), 'nchk') +
			            '|' + GetValueByID('txtQuestions_MaxMarks_' + (i)) +
			            '|' + (i) +
			            '|' + GetValueByID('ChkQuestions_Rem_' + (i), 'nchk');
    }
    SetValueByID('hdQuesDetail', '', strQuesDetail);
    return true;
}
// ================================================================================================
