// ============= Constants ========================================================================
//------ Constants ------//
var tblProductDescription = null;
var ProductDescription_Cols = 0;
var ProductDescription_Heading_Rows = 0;
var ProductDescription_Records = 0;

var ProductDescription_ListIndex = -1;
var ProductDescription_Mode = 0;

function ProductDescription_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    ProductDescription_Mode = iMode;

    tblProductDescription = GetObjectByID('ProductDescription_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;"
        + "|<input type='checkBox' name='chkProductDescription_SelectAll' id='chkProductDescription_SelectAll' onclick='ProductDescription_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|Specification|&nbsp;Remove&nbsp;";

    ProductDescription_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ProductDescription_SetIndex(iNewIndex) {
    if (iNewIndex >= ProductDescription_Records) return;
    if (iNewIndex == ProductDescription_ListIndex) return;
    ProductDescription_ListIndex = iNewIndex;
    jsTableSelectRow(tblProductDescription, iNewIndex, ProductDescription_Heading_Rows);
    ProductDescription_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ProductDescription_putHeading(sHeading) {
    if (tblProductDescription == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblProductDescription.rows[0];
    if (objRow == undefined) {
        objRow = tblProductDescription.insertRow(ProductDescription_Records);
        ProductDescription_Records++;
    }
    ProductDescription_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ProductDescription_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "97%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ProductDescription_addItem(sRowID, sProductDescriptionDescr, iSeqNo, iIsEnable, iInUseCount, iRemoveFlag) {
    if (tblProductDescription == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    ProductDescription_Cols = 4;

    iRow = ProductDescription_Records;
    objRow = tblProductDescription.insertRow(iRow);
    ProductDescription_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ProductDescription_Heading_Rows);

    for (i = 0; i < ProductDescription_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:         // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ProductDescription_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type=hidden name='hdProductDescription_RowID_" + iRow + "' id='hdProductDescription_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1:         // Default
                sHTML = "<input type='checkbox' id='chkProductDescription_IsEnable_" + iRow + "' name='chkProductDescription_IsEnable_" + iRow + "' "
                    + " value='1' " + ((iIsEnable > 0) ? " checked " : " ") + " "
                    + " " + ((ProductDescription_Mode > 0) ? "" : " disabled ") + " />";
                break;
            case 2:         // Description
                sHTML = "<input type='text' name='txtProductDescription_Specification_" + iRow + "' id='txtProductDescription_Specification_" + iRow + "' "
                    + " value='" + sProductDescriptionDescr + "' maxlength='100' "
                    + " " + ((ProductDescription_Mode > 0 && iInUseCount < 1) ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:100%; background-color: transparent' />";
                break;
            case 3:         // Remove Flag
                sHTML = "<input type='checkbox' id='chkProductDescription_RemoveFlag_" + iRow + "' name='chkProductDescription_RemoveFlag_" + iRow + "' "
                    + " value='1' " + ((iRemoveFlag > 0) ? " checked " : " ") + " "
                    + " " + ((ProductDescription_Mode > 0 && iInUseCount < 1) ? "" : " disabled ") + " />";
                break;
            default:         // Sr No
                sHTML = i;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "97%" : "1%");
        sAlign = ((i == 1) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);


    }   // for
    objRow.setAttribute("onclick", "ProductDescription_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkProductDescription_SelectAll', 'chk', 'visibility', (ProductDescription_Mode > 0 && ProductDescription_Records > ProductDescription_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ProductDescription_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkProductDescription_IsEnable', 'chk', IsChecked, ProductDescription_Records, false);
}

function ProductDescription_AddRows() {
    ProductDescription_addItem('', '', 0, 1, 0, 0);
    
    // --- Focus on New Row ----------------
    ProductDescription_SetIndex(getInteger(ProductDescription_Records) - 1);
    var oTxt = GetObjectByID('txtProductDescription_Specification_' + (getInteger(ProductDescription_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

// ============= Shuffle Rows =====================================================================
function ProductDescription_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnProductDescription_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = ProductDescription_ListIndex <= ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records;
    }

    oObj = GetObjectByID('btnProductDescription_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = ProductDescription_ListIndex <= ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records;
    }

    oObj = GetObjectByID('btnProductDescription_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = ProductDescription_ListIndex < ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records - 1;
    }

    oObj = GetObjectByID('btnProductDescription_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = ProductDescription_ListIndex < ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records - 1;
    }

    oObj = GetObjectByID('btnProductDescription_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = ProductDescription_ListIndex < ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records;
    }
}
function ProductDescription_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (ProductDescription_ListIndex < ProductDescription_Heading_Rows) ProductDescription_ListIndex = ProductDescription_Heading_Rows;
    if (ProductDescription_ListIndex >= ProductDescription_Records) ProductDescription_ListIndex = ProductDescription_Records - 1;
    if (ProductDescription_ListIndex < ProductDescription_Heading_Rows || ProductDescription_ListIndex >= ProductDescription_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(ProductDescription_ListIndex - ProductDescription_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + ProductDescription_Heading_Rows - 1;
        if (sNewIndex < ProductDescription_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(ProductDescription_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(ProductDescription_Records - 1); }
    else // Up or Down
    { sNewIndex = ProductDescription_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < ProductDescription_Heading_Rows) sNewIndex = ProductDescription_Heading_Rows;
    if (sNewIndex >= ProductDescription_Records) sNewIndex = ProductDescription_Records - 1;
    if (sNewIndex < ProductDescription_Heading_Rows || sNewIndex >= ProductDescription_Records || sNewIndex == ProductDescription_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < ProductDescription_ListIndex) {            // Moving Up
        for (i = ProductDescription_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            ProductDescription_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = ProductDescription_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            ProductDescription_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    ProductDescription_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkProductDescription_IsEnable_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
function ProductDescription_SwapRow(i, j) {
    SwapValueByID('txtProductDescription_Specification', '', i, j);
    SwapValueByID('hdProductDescription_RowID', '', i, j);
    SwapValueByID('chkProductDescription_IsEnable', 'chk', i, j);
    SwapValueByID('chkProductDescription_RemoveFlag', 'chk', i, j);
}

function ProductDescription_Save() {
    var i, str = '', strFldSep = "!~|", sAllKey = '', sKey = '';
    for (i = ProductDescription_Heading_Rows; i < ProductDescription_Records; i++) {

        if (!GetValueByID('chkProductDescription_RemoveFlag_' + i, 'chk')) {
            sKey = GetValueByID('txtProductDescription_Specification_' + i);
            if (sAllKey.indexOf('|' + sKey + '|') >= 0) {
                ProductDescription_SetIndex(i);
                alert("The Description " + sKey + " is already defined.\n\nCannot define the same description again.");
                SetAttributeByID('txtProductDescription_Specification_' + i, '', 'focus', '');
                return false;
            }
            sAllKey += '|' + sKey + '|';
        }

        str += (IsBlank(str) ? "" : "|~!") + i
		    + strFldSep + GetValueByID('hdProductDescription_RowID_' + i)
		    + strFldSep + GetValueByID('txtProductDescription_Specification_' + i)
		    + strFldSep + GetValueByID('chkProductDescription_IsEnable_' + i, 'nchk')
		    + strFldSep + GetValueByID('chkProductDescription_RemoveFlag_' + i, 'nchk');
    }
    SetValueByID('hdSave', '', str);
    return true;
}
// ================================================================================================
