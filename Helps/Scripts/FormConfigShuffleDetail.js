// ============= Constants ========================================================================
//------ Constants ------//
    var tblFormConfigShuffleDetail = null;
    var FormConfigShuffleDetail_Cols = 0;
    var FormConfigShuffleDetail_Heading_Rows = 0;
    var FormConfigShuffleDetail_Records = 0;

    var FormConfigShuffleDetail_ListIndex = -1;
    var FormConfigShuffleDetail_Mode = 0;
    var FormConfigShuffleDetail_FormID = null;
    var FormConfigShuffleDetail_ContentID = null;

    var FormConfigShuffleDetail_ItemData = new Array();

    function FormConfigShuffleDetail_setVars(iMode, iScreenType, sFormID, sContentID) {
        var sVal;

        FormConfigShuffleDetail_Mode = iMode;

        FormConfigShuffleDetail_FormID = sFormID;

        FormConfigShuffleDetail_ContentID = sContentID;

        tblFormConfigShuffleDetail = GetObjectByID('FormConfigShuffleDetail_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = '&nbsp;|Name|Show';
       
       FormConfigShuffleDetail_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
    function FormConfigShuffleDetail_SetIndex(iNewIndex) {
        if (iNewIndex >= FormConfigShuffleDetail_Records) return;
        if (iNewIndex == FormConfigShuffleDetail_ListIndex) return;
        FormConfigShuffleDetail_ListIndex = iNewIndex;
        jsTableSelectRow(tblFormConfigShuffleDetail, iNewIndex, FormConfigShuffleDetail_Heading_Rows);
        FormConfigShuffleDetail_SetShuffleButtons();
    }
// ================================================================================================

// ============= Heading & Add ====================================================================
function FormConfigShuffleDetail_putHeading(sHeading) {
    if (tblFormConfigShuffleDetail == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblFormConfigShuffleDetail.rows[0];
	if (objRow == undefined) {
	    objRow = tblFormConfigShuffleDetail.insertRow(FormConfigShuffleDetail_Records);
	    FormConfigShuffleDetail_Records++;
	}
	FormConfigShuffleDetail_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	FormConfigShuffleDetail_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 0) ? "5%" : ((i == 1) ? "85%" : "10%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, 1, ((i == 2) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function FormConfigShuffleDetail_addItem(sCaption, sShowNoShow, sDefaultValue, sObjID) {
    if (tblFormConfigShuffleDetail == null) return;
    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell;

     FormConfigShuffleDetail_Cols = 3;

    iRow = FormConfigShuffleDetail_Records;
    objRow = tblFormConfigShuffleDetail.insertRow(iRow);
    FormConfigShuffleDetail_Records++;


    objRow.setAttribute("id", "trFormConfigShuffleDetail_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    sShowNoShow = parseInt(sShowNoShow);

    for (i = 0; i < FormConfigShuffleDetail_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	// Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - FormConfigShuffleDetail_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdFormConfigShuffleDetail_ObjID_" + (iRow) + "' id='hdFormConfigShuffleDetail_ObjID_" + (iRow) + "' value='" + sObjID + "' />";
                sHTML += "<input type='hidden' name='hdFormConfigShuffleDetail_DefaultValue_" + (iRow) + "' id='hdFormConfigShuffleDetail_DefaultValue_" + (iRow) + "' value='" + sDefaultValue + "'/>";
                break;
            case 1:             // Caption
                sHTML = "<span class='questext2' id='spnFormConfigShuffleDetail_Caption_" + iRow + "' name='spnFormConfigShuffleDetail_Caption_" + iRow + "'>" + sCaption + "</span>";
                break;
            case 2:
                sHTML = "<input type='checkbox' id='chkFormConfigShuffleDetail_Obj_" + (iRow) + "' name='chkFormConfigShuffleDetail_Obj_" + (iRow) + "' " + ((sShowNoShow > 0) ? " checked " : "") + " value='" + sObjID + "' />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0) ? "5%" : ((i == 1) ? "85%" : "10%"));
        sAlign = ((i == 0) ? "right" : ((i == 1) ? "left" : "center"));
        
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 1, ((i == 2) ? 1 : 0), 0, 1);

    }   // for

   
    objRow.setAttribute("onclick", "FormConfigShuffleDetail_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
function FormConfigShuffleDetail_SwapRow(i, j) {
    SwapValueByID('spnFormConfigShuffleDetail_Caption', 'html', i, j);
    SwapValueByID('hdFormConfigShuffleDetail_ObjID', '', i, j);
    SwapValueByID('hdFormConfigShuffleDetail_DefaultValue', '', i, j);
    SwapValueByID('chkFormConfigShuffleDetail_Obj', 'chk', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function FormConfigShuffleDetail_GetConfig() {
    var i, str = '';
    for (i = FormConfigShuffleDetail_Heading_Rows; i < FormConfigShuffleDetail_Records; i++) {
        str += ((str == '') ? '' : '|')
            + (i) + '~' + GetValueByID('hdFormConfigShuffleDetail_ObjID_' + (i))
            + '~' + GetValueByID('chkFormConfigShuffleDetail_Obj_' + (i), 'nchk')
            + '~' + GetValue('hdFormConfigShuffleDetail_DefaultValue_' + (i));
    }
    return str;
}

function FormConfigShuffleDetail_SaveConfig() {
    if (AjaxObj == null) return;
    var SaveString = FormConfigShuffleDetail_GetConfig();
    // Save via AJAX
    var jSuccess = AjaxObj.SaveFormContent(FormConfigShuffleDetail_FormID, FormConfigShuffleDetail_ContentID, SaveString).value;
    if (jSuccess == null || !IsBlank(jSuccess)) {
        alert('Could not save settings.');
        return;
    }
    PostAction();
}

function FormConfigShuffleDetail_ResetConfig() {
    if (AjaxObj == null) return;
    AjaxObj.ResetFormContent(FormConfigShuffleDetail_FormID, FormConfigShuffleDetail_ContentID);
    PostAction();
}
// ================================================================================================
// ============= Form Functionality ===============================================================

// ================================================================================================


// ============= Shuffle Rows =====================================================================
function FormConfigShuffleDetail_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnFormConfigShuffleDetail_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffleDetail_ListIndex <= FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records;
    }

    oObj = GetObjectByID('btnFormConfigShuffleDetail_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffleDetail_ListIndex <= FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records;
    }

    oObj = GetObjectByID('btnFormConfigShuffleDetail_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = FormConfigShuffleDetail_ListIndex < FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigShuffleDetail_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffleDetail_ListIndex < FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records - 1;
    }

    oObj = GetObjectByID('btnFormConfigShuffleDetail_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = FormConfigShuffleDetail_ListIndex < FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records;
    }
}
function FormConfigShuffleDetail_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (FormConfigShuffleDetail_ListIndex < FormConfigShuffleDetail_Heading_Rows) FormConfigShuffleDetail_ListIndex = FormConfigShuffleDetail_Heading_Rows;
    if (FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records) FormConfigShuffleDetail_ListIndex = FormConfigShuffleDetail_Records - 1;
    if (FormConfigShuffleDetail_ListIndex < FormConfigShuffleDetail_Heading_Rows || FormConfigShuffleDetail_ListIndex >= FormConfigShuffleDetail_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(FormConfigShuffleDetail_ListIndex - FormConfigShuffleDetail_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + FormConfigShuffleDetail_Heading_Rows - 1;
        if (sNewIndex < FormConfigShuffleDetail_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(FormConfigShuffleDetail_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(FormConfigShuffleDetail_Records - 1); }
    else // Up or Down
    { sNewIndex = FormConfigShuffleDetail_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < FormConfigShuffleDetail_Heading_Rows) sNewIndex = FormConfigShuffleDetail_Heading_Rows;
    if (sNewIndex >= FormConfigShuffleDetail_Records) sNewIndex = FormConfigShuffleDetail_Records - 1;
    if (sNewIndex < FormConfigShuffleDetail_Heading_Rows || sNewIndex >= FormConfigShuffleDetail_Records || sNewIndex == FormConfigShuffleDetail_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < FormConfigShuffleDetail_ListIndex) {            // Moving Up
        for (i = FormConfigShuffleDetail_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            FormConfigShuffleDetail_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = FormConfigShuffleDetail_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            FormConfigShuffleDetail_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    FormConfigShuffleDetail_SetIndex(sNewIndex);
    oTxt = GetObjectByID('spnFormConfigShuffleDetail_Caption_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	