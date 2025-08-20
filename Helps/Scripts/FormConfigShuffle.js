// ============= Constants ========================================================================
//------ Constants ------//
    var tblFormConfigShuffle = null;
    var FormConfigShuffle_Cols = 0;
    var FormConfigShuffle_Heading_Rows = 0;
    var FormConfigShuffle_Records = 0;

    var FormConfigShuffle_ListIndex = -1;
    var FormConfigShuffle_Mode = 0;
    var FormConfigShuffle_FormID = null;

    var FormConfigShuffle_ItemData = new Array();

    function FormConfigShuffle_setVars(iMode, iScreenType, sFormID) {
        var sVal;

        FormConfigShuffle_Mode = iMode;

        FormConfigShuffle_FormID = sFormID;

        tblFormConfigShuffle = GetObjectByID('FormConfigShuffle_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = '&nbsp;|Name|Hide|Collapse|Expand';
       
       FormConfigShuffle_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
    function FormConfigShuffle_SetIndex(iNewIndex) {
        if (iNewIndex >= FormConfigShuffle_Records) return;
        if (iNewIndex == FormConfigShuffle_ListIndex) return;
        FormConfigShuffle_ListIndex = iNewIndex;
        jsTableSelectRow(tblFormConfigShuffle, iNewIndex, FormConfigShuffle_Heading_Rows);
        FormConfigShuffle_SetShuffleButtons();
    }
// ================================================================================================

// ============= Heading & Add ====================================================================
function FormConfigShuffle_putHeading(sHeading) {
    if (tblFormConfigShuffle == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblFormConfigShuffle.rows[0];
	if (objRow == undefined) {
	    objRow = tblFormConfigShuffle.insertRow(FormConfigShuffle_Records);
	    FormConfigShuffle_Records++;
	}
	FormConfigShuffle_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	FormConfigShuffle_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 0) ? "5%" : ((i == 1) ? "50%" : "15%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, 1, ((i == 4) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function FormConfigShuffle_addItem(sContentDs, sShowNoShow, sContentID) {
    if (tblFormConfigShuffle == null) return;
    //if(FormConfigShuffle_Mode < 1 && !sIsInclude) return;
    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell;

     FormConfigShuffle_Cols = 5;

    iRow = FormConfigShuffle_Records;
    objRow = tblFormConfigShuffle.insertRow(iRow);
    FormConfigShuffle_Records++;

    objRow.setAttribute("id", "trFormConfigShuffle_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    sShowNoShow = parseInt(sShowNoShow);

    for (i = 0; i < FormConfigShuffle_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	// Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - FormConfigShuffle_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdFormConfigShuffle_ConfID_" + (iRow) + "' id='hdFormConfigShuffle_ConfID_" + (iRow) + "' value='" + sContentID + "' />";
                sHTML += "<input type='hidden' name='hdFormConfigShuffle_Status_" + (iRow) + "' id='hdFormConfigShuffle_Status_" + (iRow) + "' value='" + sShowNoShow + "'/>";
                break;
            case 1:             // Include
                sHTML = "<span class='questext2' id='spnFormConfigShuffle_Content_" + iRow + "' name='spnFormConfigShuffle_Content_" + iRow + "'>" + sContentDs + "</span>";
                break;
            case 2:
                sHTML = "<input type='radio' name='rdFormConfigShuffle_Status_" + (iRow) + "' id='rdFormConfigShuffle_Status_" + (iRow) + "_0' value='0' " + ((sShowNoShow < 1) ? "checked" : "") + " onclick='FormConfigShuffle_SetStatus(this.value," + iRow + ")'/>";
                break;
            case 3:
                sHTML = "<input type='radio' name='rdFormConfigShuffle_Status_" + (iRow) + "' id='rdFormConfigShuffle_Status_" + (iRow) + "_1' value='1' " + ((sShowNoShow == 1) ? "checked" : "") + " onclick='FormConfigShuffle_SetStatus(this.value," + iRow + ")' />";
                break;
            case 4:
                sHTML = "<input type='radio' name='rdFormConfigShuffle_Status_" + (iRow) + "' id='rdFormConfigShuffle_Status_" + (iRow) + "_2' value='2' " + ((sShowNoShow == 2) ? "checked" : "") + " onclick='FormConfigShuffle_SetStatus(this.value," + iRow + ")' />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0) ? "5%" : ((i == 1) ? "50%" : "15%"));
        sAlign = ((i == 0) ? "right" : ((i == 1) ? "left" : "center"));
        
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 1, ((i == 4) ? 1 : 0), 0, 1);

    }   // for

    FormConfigShuffle_SetStatus(sShowNoShow,iRow);
    objRow.setAttribute("onclick", "FormConfigShuffle_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
function FormConfigShuffle_SwapRow(i, j) {
    SwapValueByID('spnFormConfigShuffle_Content', 'html', i, j);
    SwapValueByID('divFormConfigShuffle_Criteria', 'html', i, j);
    SwapValueByID('hdFormConfigShuffle_ConfID', '', i, j);
    SwapValueByID('hdFormConfigShuffle_Status', '', i, j);

    FormConfigShuffle_SetStatus(getNumeric(GetValueByID('hdFormConfigShuffle_Status_' + i)), i);
    FormConfigShuffle_SetStatus(getNumeric(GetValueByID('hdFormConfigShuffle_Status_' + j)), j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function FormConfigShuffle_GetConfig() {
    var i, str = '';
    for (i = FormConfigShuffle_Heading_Rows; i < FormConfigShuffle_Records; i++) {
        str += (IsBlank(str) ? '' : '|')
            + (i) + '~' + GetValueByID('hdFormConfigShuffle_ConfID_' + (i))
            + '~' + GetValueByID('hdFormConfigShuffle_Status_' + (i));
    }
    return str;
}

function FormConfigShuffle_Save() {
    if (AjaxObj == null) return;
    var SaveString = FormConfigShuffle_GetConfig();
    // Save via AJAX
    var jSuccess = AjaxObj.SaveFormContent(FormConfigShuffle_FormID, SaveString).value;
    if (jSuccess == null || !IsBlank(jSuccess)) {
        alert('Could not save settings.');
        return;
    }
    PostAction();
}

function FormConfigShuffle_ResetConfig() {
    if (AjaxObj == null) return;
    AjaxObj.ResetFormContent(FormConfigShuffle_FormID);
    PostAction();
}
// ================================================================================================
// ============= Form Functionality ===============================================================

function FormConfigShuffle_SetStatus(jVal, jIndex) {
    SetRadioLabelByID('rdFormConfigShuffle_Status_' + jIndex + '', 'hdFormConfigShuffle_Status_' + jIndex + '', jVal);

    var sVal = ((jVal > 1) ? "#ef5518" : ((jVal < 1) ? "#4f4f4f" : "black"));
    SetAttributeByID('spnFormConfigShuffle_Content_' + jIndex + '', 'html', 'color', sVal);
}
// ================================================================================================


// ============= Shuffle Rows =====================================================================
function FormConfigShuffle_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnFormConfigShuffle_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffle_ListIndex <= FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records;
    }

    oObj = GetObjectByID('btnFormConfigShuffle_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffle_ListIndex <= FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records;
    }

    oObj = GetObjectByID('btnFormConfigShuffle_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = FormConfigShuffle_ListIndex < FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigShuffle_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffle_ListIndex < FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigShuffle_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffle_ListIndex < FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records;
    }
}
function FormConfigShuffle_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (FormConfigShuffle_ListIndex < FormConfigShuffle_Heading_Rows) FormConfigShuffle_ListIndex = FormConfigShuffle_Heading_Rows;
    if (FormConfigShuffle_ListIndex >= FormConfigShuffle_Records) FormConfigShuffle_ListIndex = FormConfigShuffle_Records - 1;
    if (FormConfigShuffle_ListIndex < FormConfigShuffle_Heading_Rows || FormConfigShuffle_ListIndex >= FormConfigShuffle_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(FormConfigShuffle_ListIndex - FormConfigShuffle_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + FormConfigShuffle_Heading_Rows - 1;
        if (sNewIndex < FormConfigShuffle_Heading_Rows) return;
    }  
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(FormConfigShuffle_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(FormConfigShuffle_Records - 1); }
    else // Up or Down
    { sNewIndex = FormConfigShuffle_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < FormConfigShuffle_Heading_Rows) sNewIndex = FormConfigShuffle_Heading_Rows;
    if (sNewIndex >= FormConfigShuffle_Records) sNewIndex = FormConfigShuffle_Records - 1;
    if (sNewIndex < FormConfigShuffle_Heading_Rows || sNewIndex >= FormConfigShuffle_Records || sNewIndex == FormConfigShuffle_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < FormConfigShuffle_ListIndex) {            // Moving Up
        for (i = FormConfigShuffle_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            FormConfigShuffle_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = FormConfigShuffle_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            FormConfigShuffle_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    FormConfigShuffle_SetIndex(sNewIndex);
    oTxt = GetObjectByID('spnFormConfigShuffle_Content_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	