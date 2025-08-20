// ============= Constants ========================================================================
//------ Constants ------//
    var tblFieldPicker = null;
    var FieldPicker_Cols = 0;
    var FieldPicker_Heading_Rows = 0;
    var FieldPicker_Records = 0;

    var FieldPicker_ListIndex = -1;
    var FieldPicker_IsFormulaType = 0;
    var FieldPicker_Mode = 0;

    var FieldPicker_ItemData = new Array();

    function FieldPicker_setVars(iMode, iScreenType, iIsFormulaType) {
        var sVal;

        FieldPicker_Mode = iMode;
        FieldPicker_IsFormulaType = iIsFormulaType;
        tblFieldPicker = GetObjectByID('FieldPicker_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = "&nbsp;"
			+ "|" + (FieldPicker_Mode > 0 ? "<input type='checkBox' name='chkFieldPicker_All' id='chkFieldPicker_All' onclick='FieldPicker_SetArrayValueByID(this.checked)' />" : "&nbsp;")
			+ "|<span id='ancFieldPicker_LoadMsg' name='ancFieldPicker_LoadMsg' class='questext2'><span style='color: red;'>Loading... please wait</span></span>"
			+ "|<a id='ancFieldPicker_ShowAll' name='ancFieldPicker_ShowAll' class='questions' " + ((FieldPicker_Mode > 0) ? " href='javascript:FieldPicker_RowsShow()' " : " disabled ") + " style='visibility:hidden;'>Show All</a>"
			    + "<input type='hidden' name='hdFieldPicker_ShowAll' id='hdFieldPicker_ShowAll' />";

       sVal += ((FieldPicker_IsFormulaType < 1) ? "|Order by" : "|Formula Type");
       FieldPicker_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function FieldPicker_SetIndex(iNewIndex) {
    if (iNewIndex == FieldPicker_ListIndex) return;
    FieldPicker_ListIndex = iNewIndex;
    jsTableSelectRow(tblFieldPicker, iNewIndex, FieldPicker_Heading_Rows);
    FieldPicker_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function FieldPicker_putHeading(sHeading) {
    if (tblFieldPicker == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblFieldPicker.rows[0];
	if (objRow == undefined) {
	    objRow = tblFieldPicker.insertRow(FieldPicker_Records);
	    FieldPicker_Records++;
	}
	FieldPicker_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	FieldPicker_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 2) ? "95%" : "1%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i < 1 || i > 2) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function FieldPicker_addItem(sSr, sColumnName, sColumnNo, sIsInclude, iRecOrderBy, sOrderBy, sFormulaTypeDs, iFormulaType) {
    if (tblFieldPicker == null) return;
    if(FieldPicker_Mode < 1 && !sIsInclude) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    iRow = FieldPicker_Records;
    objRow = tblFieldPicker.insertRow(iRow);
    FieldPicker_Records++;

    FieldPicker_ItemData[iRow] = sColumnNo;	

    objRow.setAttribute("id", "trFieldPicker_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (!sIsInclude) objRow.style.display = "none";
    for (i = 0; i < FieldPicker_Cols - 1; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - FieldPicker_Heading_Rows + 1) + ".</span>&nbsp;"; 
                sHTML += "<input type='hidden' id='txtFieldPicker_ColumnNo_" + iRow + "' name='txtFieldPicker_ColumnNo_" + iRow + "' value='" + sColumnNo + "' />";
                break;
            case 1:             // Include
                sHTML = "&nbsp;<input type='checkbox' id='chkFieldPicker_Include_" + iRow + "' name='chkFieldPicker_Include_" + iRow + "' "
                    + " value='" + sColumnNo + "' " + (sIsInclude ? " checked " : " ") + " "
                    + " " + ((FieldPicker_Mode > 0) ? " onclick='FieldPicker_OnIncludeClicked(" + (iRow) + ", this.checked)' " : " disabled ") + " />&nbsp;";
                break;
            
            case 2:
                sHTML = "<a id='ancFieldPicker_ColumnName_" + iRow + "' name='ancFieldPicker_ColumnName_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkFieldPicker_Include_" + iRow + "') >" + sColumnName + "</a>&nbsp;";
                objCell.colSpan = '2';
                break;

            case 3:
                if (FieldPicker_IsFormulaType < 1) {
                    sHTML = "<input type='checkbox' id='chkFieldPicker_OrderBy_" + iRow + "' name='chkFieldPicker_OrderBy_" + iRow + "' "
                        + " value='" + sColumnNo + "' " + (sIsInclude && getNumeric(sOrderBy) > 0 ? " checked " : " ") + " "
                        + " " + ((sIsInclude && FieldPicker_Mode > 0) ? " onclick='FieldPicker_SetOrderByValue(" + (iRow) + ", this.checked)' " : " disabled ") + " "
                        + " style='visibility:" + ((iRecOrderBy > 0) ? "" : "hidden") + "' />";

                    sHTML += "<input type='text' id='txtFieldPicker_OrderBy_" + iRow + "' name='txtFieldPicker_OrderBy_" + iRow + "' "
                        + " readonly value='" + ((getInteger(sOrderBy) > 0) ? getInteger(sOrderBy) : '') + "' "
                        + " class='InputNoBorder questext2'  style='width:40px; text-align: right; background-color: transparent; visibility:" + ((iRecOrderBy > 0) ? "" : "hidden") + "' />";

                    sHTML += "<input type='hidden' id='hdFieldPicker_RecOrderBy_" + iRow + "' name='hdFieldPicker_RecOrderBy_" + iRow + "' value='" + getInteger(iRecOrderBy) + "' />&nbsp;";
                }
                else {
                    sVal = "onchange=SetComboBoxByID('cboFieldPicker_FormulaType_" + iRow + "','hdFieldPicker_FormulaType_" + iRow + "','')";
                    sHTML = "<span id='spnFieldPicker_FormulaType_" + iRow + "' name='spnFieldPicker_FormulaType_" + iRow + "' style='" + ((sIsInclude && FieldPicker_Mode > 0 && sFormulaTypeDs != "") ? "" : "visibility:hidden;") + "' > ";
                    sHTML += jsBuildComboString("cboFieldPicker_FormulaType_" + iRow, sFormulaTypeDs, iFormulaType, true, '80px', true, sVal, "", ((sFormulaTypeDs.split("|").length < 2) ? "visibility:hidden;" : ""));
                    sHTML += "</span>";
                    sHTML += "<input type='hidden' id='hdFieldPicker_FormulaType_" + iRow + "' name='hdFieldPicker_FormulaType_" + iRow + "' value='" + iFormulaType + "' />&nbsp;";
                    sHTML += "<input type='hidden' id='hdFieldPicker_FormulaTypeDs_" + iRow + "' name='hdFieldPicker_FormulaTypeDs_" + iRow + "' value='" + sFormulaTypeDs + "' />&nbsp;";
                }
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
  
    objRow.setAttribute("onclick", "FieldPicker_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
     // FieldPicker_SetIndex(iRow);
 
}
function FieldPicker_SwapRow(i, j) {
    SwapValueByID('ancFieldPicker_ColumnName', 'html', i, j);
    SwapValueByID('txtFieldPicker_ColumnNo', '', i, j);
    SwapValueByID('chkFieldPicker_Include', 'chk', i, j);
    if (FieldPicker_IsFormulaType < 1) {
        SwapValueByID('chkFieldPicker_OrderBy', 'chk', i, j);
        SwapValueByID('txtFieldPicker_OrderBy', '', i, j);
        SwapValueByID('hdFieldPicker_RecOrderBy', '', i, j);
        SwapAttributeByID('chkFieldPicker_OrderBy', 'chk', 'visibility', i, j);
        SwapAttributeByID('txtFieldPicker_OrderBy', 'chk', 'visibility', i, j);
        SwapAttributeByID('chkFieldPicker_OrderBy', 'chk', 'disabled', i, j);
    }
    SwapAttributeByID('trFieldPicker', 'html', 'display', i, j);

    if (FieldPicker_IsFormulaType < 1) return;
    SwapComboByID('FieldPicker_FormulaType', i, j);
    SwapValueByID('hdFieldPicker_FormulaTypeDs', '', i, j);
}

// ================================================================================================

// ============= Save Data ========================================================================
function FieldPicker_Save(jCalledFrom) {
    if (FieldPicker_Records < 1) return true;
    var i, str = '', strFldSep = "!~|", iCheckedCount = 0, IsChecked = false;

    for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {

        IsChecked = GetValueByID('chkFieldPicker_Include_' + i, 'nchk', i);
        iCheckedCount += IsChecked;
        str += ((str == '') ? "" : "|~!")
		    + i + strFldSep + GetValueByID('txtFieldPicker_ColumnNo_' + i)
		    + strFldSep + IsChecked
		    + strFldSep + ((IsChecked && FieldPicker_IsFormulaType < 1 && getInteger(GetValueByID('hdFieldPicker_RecOrderBy_' + i)) > 0) ? getInteger(GetValueByID('txtFieldPicker_OrderBy_' + i)) : 0)
            + strFldSep + ((IsChecked && FieldPicker_IsFormulaType > 0) ? GetValueByID('hdFieldPicker_FormulaType_' + i) : 0);
    }

    if (iCheckedCount < 1) {
        alert("Please select atleast one column to display.")
        return false;
    }

    SetValueByID('hdFieldPicker_SaveMode', '', jCalledFrom);
    SetValueByID('hdFieldPicker_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function FieldPicker_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkFieldPicker_Include', 'chk', IsChecked, FieldPicker_Records, false);
    if (FieldPicker_IsFormulaType < 1) {
        if (!IsChecked) {
            FieldPicker_ResetOrderBy();
        }
        else {
            SetArrayAttributeByID('chkFieldPicker_OrderBy', 'chk', 'disabled', false, FieldPicker_Records);
        }
    }
    else {FieldPicker_SetFormulaType(IsChecked);}
}

function FieldPicker_SetFormulaType(IsChecked) {
    var i, bVal;
    if (FieldPicker_IsFormulaType < 1) return;
    for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {
        bVal = IsChecked && (GetValueByID('hdFieldPicker_FormulaTypeDs_' + i) != "");
        SetAttributeByID('spnFieldPicker_FormulaType_' + i, 'html', 'visibility', ((bVal) ? '' : 'hidden'));
    }
}

function FieldPicker_OnIncludeClicked(jIndex, IsChecked) {
    var oChk, bVal;
    if (FieldPicker_IsFormulaType < 1) {
        oChk = GetObjectByID('chkFieldPicker_OrderBy_' + (jIndex));
        if (oChk != null && getInteger(GetValueByID('hdFieldPicker_RecOrderBy_' + (jIndex))) > 0) {
            oChk.disabled = !IsChecked;
            if (!IsChecked && oChk.checked) {
                oChk.checked = false;
                FieldPicker_SetOrderByValue(jIndex, false);
            }
        }
    }
    else {
        bVal = IsChecked && (GetValueByID('hdFieldPicker_FormulaTypeDs_' + jIndex) != "");
        SetAttributeByID('spnFieldPicker_FormulaType_' + jIndex, 'html', 'visibility', ((bVal) ? '' : 'hidden'));
    }
}

function FieldPicker_SetOrderByValue(jIndex, IsChecked) {
    var i, oChk, oTxt, iVal = 0, iMax = 0, total = 0, intC, arrVal, arrVal1, objCheck, obj2ValSet;
    if (FieldPicker_IsFormulaType > 0) return;  
    if (IsChecked) {
        for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {
            if (!GetValueByID('chkFieldPicker_Include_' + i, 'chk') || !GetValueByID('chkFieldPicker_OrderBy_' + i, 'chk') || getInteger(GetValueByID('hdFieldPicker_RecOrderBy_' + i)) < 1) continue;

            iVal = getNumeric(GetValueByID('txtFieldPicker_OrderBy_' + i));
            if (iVal > iMax) iMax = iVal;
        }
        SetValueByID('txtFieldPicker_OrderBy_' + jIndex, '', iMax + 1);
        return;
    }

    iMax = getNumeric(GetValueByID('txtFieldPicker_OrderBy_' + jIndex));

    for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {
        if (!GetValueByID('chkFieldPicker_Include_' + i, 'chk') || !GetValueByID('chkFieldPicker_OrderBy_' + i, 'chk') || getInteger(GetValueByID('hdFieldPicker_RecOrderBy_' + i)) < 1) continue;

        iVal = getNumeric(GetValueByID('txtFieldPicker_OrderBy_' + i));
        if (iVal > iMax)
            SetValueByID('txtFieldPicker_OrderBy_' + i, '', iVal - 1);
    }
    SetValueByID('txtFieldPicker_OrderBy_' + jIndex, '', '');
}

function FieldPicker_ResetOrderBy() {
    var i, bVal;
    if (FieldPicker_IsFormulaType > 0) return;
    for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {
        bVal = GetValueByID('chkFieldPicker_Include_' + i, 'chk');
        SetAttributeByID('chkFieldPicker_OrderBy_' + i, 'chk', 'disabled', !bVal);
        SetValueByID('chkFieldPicker_OrderBy_' + i, 'chk', false);
        SetValueByID('txtFieldPicker_OrderBy_' + i, '', '');
    }
}
// ================================================================================================

// ============= Show Rows ========================================================================
function FieldPicker_RowsShow() {
    var i, iVal, sVal;

    iVal = getNumeric(GetValueByID('hdFieldPicker_ShowAll', ''));

    for (i = FieldPicker_Heading_Rows; i < FieldPicker_Records; i++) {
        sVal = (iVal > 0 && !GetValueByID('chkFieldPicker_Include_' + i, 'chk') ? 'none' : '');
        SetAttributeByID("trFieldPicker_" + i, 'html', 'display', sVal);
    }

    SetValueByID('hdFieldPicker_ShowAll', '', (iVal > 0 ? '0' : '1'));
    SetValueByID('ancFieldPicker_ShowAll', 'html', (iVal > 0 ? 'Show ALL' : 'Hide Unselected'));
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function FieldPicker_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnFieldPicker_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = FieldPicker_ListIndex <= FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records;
    }

    oObj = GetObjectByID('btnFieldPicker_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = FieldPicker_ListIndex <= FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records;
    }

    oObj = GetObjectByID('btnFieldPicker_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = FieldPicker_ListIndex < FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records - 1;
    }

    oObj = GetObjectByID('btnFieldPicker_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = FieldPicker_ListIndex < FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records - 1;
    }

    oObj = GetObjectByID('btnFieldPicker_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = FieldPicker_ListIndex < FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records;
    }
}
function FieldPicker_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (FieldPicker_ListIndex < FieldPicker_Heading_Rows) FieldPicker_ListIndex = FieldPicker_Heading_Rows;
    if (FieldPicker_ListIndex >= FieldPicker_Records) FieldPicker_ListIndex = FieldPicker_Records - 1;
    if (FieldPicker_ListIndex < FieldPicker_Heading_Rows || FieldPicker_ListIndex >= FieldPicker_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(FieldPicker_ListIndex - FieldPicker_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + FieldPicker_Heading_Rows - 1;
        if (sNewIndex < FieldPicker_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(FieldPicker_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(FieldPicker_Records - 1); }
    else // Up or Down
    { sNewIndex = FieldPicker_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < FieldPicker_Heading_Rows) sNewIndex = FieldPicker_Heading_Rows;
    if (sNewIndex >= FieldPicker_Records) sNewIndex = FieldPicker_Records - 1;
    if (sNewIndex < FieldPicker_Heading_Rows || sNewIndex >= FieldPicker_Records || sNewIndex == FieldPicker_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < FieldPicker_ListIndex) {            // Moving Up
        for (i = FieldPicker_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            FieldPicker_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = FieldPicker_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            FieldPicker_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    FieldPicker_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkFieldPicker_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================
	