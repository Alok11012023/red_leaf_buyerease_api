// ============= Constants ========================================================================
//------ Constants ------//
    var tblFormConfigAttentions = null;
    var FormConfigAttentions_Cols = 0;
    var FormConfigAttentions_Heading_Rows = 0;
    var FormConfigAttentions_Records = 0;
    var FormConfigAttentions_FormID = null;
    var FormConfigAttentions_UserID = null;

    var FormConfigAttentions_ListIndex = -1;
    var FormConfigAttentions_Mode = 0;

    var FormConfigAttentions_ItemData = new Array();

    function FormConfigAttentions_setVars(iMode, iScreenType, sFormID, sUserID) {
        var sVal;

        FormConfigAttentions_Mode = iMode;
        FormConfigAttentions_FormID = sFormID;
        FormConfigAttentions_UserID = sUserID;


        tblFormConfigAttentions = GetObjectByID('FormConfigAttentions_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = '&nbsp;|Particulars|Hide|Show<br/>(If Non-Zero)|Show<br/>Always';
       
       FormConfigAttentions_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
    function FormConfigAttentions_SetIndex(iNewIndex) {
        if (iNewIndex >= FormConfigAttentions_Records) return;
        if (iNewIndex == FormConfigAttentions_ListIndex) return;
        FormConfigAttentions_ListIndex = iNewIndex;
        jsTableSelectRow(tblFormConfigAttentions, iNewIndex, FormConfigAttentions_Heading_Rows);
        FormConfigAttentions_SetShuffleButtons();
        FormConfigAttentions_ShowContentCriteria(iNewIndex);
    }
// ================================================================================================

// ============= Heading & Add ====================================================================
function FormConfigAttentions_putHeading(sHeading) {
    if (tblFormConfigAttentions == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblFormConfigAttentions.rows[0];
	if (objRow == undefined) {
	    objRow = tblFormConfigAttentions.insertRow(FormConfigAttentions_Records);
	    FormConfigAttentions_Records++;
	}
	FormConfigAttentions_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	FormConfigAttentions_Cols = aCells.length;
		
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

function FormConfigAttentions_addItem(sContentDs, sShowNoShow, sContentID, sCriteriaHTML) {
    if (tblFormConfigAttentions == null) return;
    //if(FormConfigAttentions_Mode < 1 && !sIsInclude) return;
    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell;

     FormConfigAttentions_Cols = 5;

    iRow = FormConfigAttentions_Records;
    objRow = tblFormConfigAttentions.insertRow(iRow);
    FormConfigAttentions_Records++;

    objRow.setAttribute("id", "trFormConfigAttentions_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    sCriteriaHTML = strTrans(sCriteriaHTML, "##SNGLQUOTE##", "'");
     sShowNoShow = parseInt(sShowNoShow);

    for (i = 0; i < FormConfigAttentions_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	// Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - FormConfigAttentions_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdFormConfigAttentions_ConfID_" + (iRow) + "' id='hdFormConfigAttentions_ConfID_" + (iRow) + "' value='" + sContentID + "' />";
                sHTML += "<input type='hidden' name='hdFormConfigAttentions_ShowNoShow_" + (iRow) + "' id='hdFormConfigAttentions_ShowNoShow_" + (iRow) + "' value='" + sShowNoShow + "'/>";
                break;
            case 1:             // Include
                sHTML = "<span class='questext2' id='spnFormConfigAttentions_Content_" + iRow + "' name='spnFormConfigAttentions_Content_" + iRow + "'>" + sContentDs + "</span>";
                sHTML += "<div id='divFormConfigAttentions_Criteria_" + iRow + "' name='divFormConfigAttentions_Criteria_" + iRow + "' style='display:none'>" + sCriteriaHTML + "</div>";
                break;
            case 2:
                sHTML = "<input type='radio' name='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "' id='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "_0' value='0' " + ((sShowNoShow < 1) ? "checked" : "") + " onclick='FormConfigAttentions_SetShowNoShow(this.value," + iRow + ")'/>";
                break;
            case 3:
                sHTML = "<input type='radio' name='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "' id='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "_1' value='1' " + ((sShowNoShow == 1) ? "checked" : "") + " onclick='FormConfigAttentions_SetShowNoShow(this.value," + iRow + ")' />";
                break;
            case 4:
                sHTML = "<input type='radio' name='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "' id='rdFormConfigAttentions_ShowNoShow_" + (iRow) + "_2' value='2' " + ((sShowNoShow == 2) ? "checked" : "") + " onclick='FormConfigAttentions_SetShowNoShow(this.value," + iRow + ")' />";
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

    FormConfigAttentions_SetShowNoShow(sShowNoShow,iRow);
    objRow.setAttribute("onclick", "FormConfigAttentions_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
function FormConfigAttentions_SwapRow(i, j) {
    SwapValueByID('spnFormConfigAttentions_Content', 'html', i, j);
    SwapValueByID('divFormConfigAttentions_Criteria', 'html', i, j);
    SwapValueByID('hdFormConfigAttentions_ConfID', '', i, j);
    SwapValueByID('hdFormConfigAttentions_ShowNoShow', '', i, j);

    FormConfigAttentions_SetShowNoShow(getNumeric(GetValueByID('hdFormConfigAttentions_ShowNoShow_' + i)), i);
    FormConfigAttentions_SetShowNoShow(getNumeric(GetValueByID('hdFormConfigAttentions_ShowNoShow_' + j)), j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function FormConfigAttentions_GetConfig() {
    var i, str = '', fldSep = '|~!';
    for (i = FormConfigAttentions_Heading_Rows; i < FormConfigAttentions_Records; i++) {
        str += (IsBlank(str) ? '' : '!~|')
               + (i) + fldSep + GetValueByID('hdFormConfigAttentions_ConfID_'+ (i))
               + fldSep + GetValueByID('hdFormConfigAttentions_ShowNoShow_'+(i))
               + fldSep + GetUserConfigSettings(GetValueByID('hdFormConfigAttentions_ConfID_' + (i)));
    }
    return str;
}

//---------- Reset Configuration -------------------------------------
function FormConfigAttentions_ResetConfig() {
    if (AjaxObj == null) return;
    AjaxObj.ResetFormContent(FormConfigAttentions_FormID, FormConfigAttentions_UserID);
    PostAction();
}
//------------------------------------------------------------------

//---------- Save Configuration --------------------------------------
function FormConfigAttentions_SaveConfig() {
    if (AjaxObj == null) return;

    var SaveString = FormConfigAttentions_GetConfig();
    // Save via AJAX
    var jSuccess = AjaxObj.SaveFormContent(FormConfigAttentions_FormID, FormConfigAttentions_UserID, SaveString).value;
    if (jSuccess == null || !IsBlank(jSuccess)) {
        alert('Could not save settings.\n\n' + jSuccess);
        return;
    }
    PostAction();
}
//------------------------------------------------------------------


// ================================================================================================

// ============= Form Functionality ===============================================================

function FormConfigAttentions_SetShowNoShow(jVal, jIndex) {
    SetRadioLabelByID('rdFormConfigAttentions_ShowNoShow_' + jIndex + '', 'hdFormConfigAttentions_ShowNoShow_' + jIndex + '', jVal);

    var sVal = ((jVal > 1) ? "#ef5518" : ((jVal < 1) ? "#4f4f4f" : "black"));
    SetAttributeByID('spnFormConfigAttentions_Content_' + jIndex + '', 'html', 'color', sVal);
}

function FormConfigAttentions_ShowContentCriteria(jIndex) {
    var i;
    if (GetValueByID('hdFormConfigAttentions_ConfID_' + (jIndex)) == null) return;
    for (i = FormConfigAttentions_Heading_Rows; i < FormConfigAttentions_Records; i++) {
        SetAttributeByID('divFormConfigAttentions_Criteria_' + (i), '', 'display',((i == getInteger(jIndex)) ? '' : 'none'));
    }
}
// ================================================================================================


// ============= Shuffle Rows =====================================================================
function FormConfigAttentions_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnFormConfigAttentions_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = FormConfigAttentions_ListIndex <= FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records;
    }

    oObj = GetObjectByID('btnFormConfigAttentions_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = FormConfigAttentions_ListIndex <= FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records;
    }

    oObj = GetObjectByID('btnFormConfigAttentions_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = FormConfigAttentions_ListIndex < FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigAttentions_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = FormConfigAttentions_ListIndex < FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigAttentions_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = FormConfigAttentions_ListIndex < FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records;
    }
}
function FormConfigAttentions_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (FormConfigAttentions_ListIndex < FormConfigAttentions_Heading_Rows) FormConfigAttentions_ListIndex = FormConfigAttentions_Heading_Rows;
    if (FormConfigAttentions_ListIndex >= FormConfigAttentions_Records) FormConfigAttentions_ListIndex = FormConfigAttentions_Records - 1;
    if (FormConfigAttentions_ListIndex < FormConfigAttentions_Heading_Rows || FormConfigAttentions_ListIndex >= FormConfigAttentions_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0)  {
        sVal = window.prompt('Move column to Row No.', getNumeric(FormConfigAttentions_ListIndex - FormConfigAttentions_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + FormConfigAttentions_Heading_Rows - 1;
        if (sNewIndex < FormConfigAttentions_Heading_Rows) return;
    }  
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(FormConfigAttentions_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(FormConfigAttentions_Records - 1); }
    else // Up or Down
    { sNewIndex = FormConfigAttentions_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < FormConfigAttentions_Heading_Rows) sNewIndex = FormConfigAttentions_Heading_Rows;
    if (sNewIndex >= FormConfigAttentions_Records) sNewIndex = FormConfigAttentions_Records - 1;
    if (sNewIndex < FormConfigAttentions_Heading_Rows || sNewIndex >= FormConfigAttentions_Records || sNewIndex == FormConfigAttentions_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < FormConfigAttentions_ListIndex) {            // Moving Up
        for (i = FormConfigAttentions_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            FormConfigAttentions_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = FormConfigAttentions_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            FormConfigAttentions_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    FormConfigAttentions_SetIndex(sNewIndex);
    oTxt = GetObjectByID('spnFormConfigAttentions_Content_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	