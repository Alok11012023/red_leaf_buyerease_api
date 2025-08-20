// ============= Constants ========================================================================
//------ Constants ------//
    var tblClaims_Item_DigitalHelp = null;
    var Claims_Item_DigitalHelp_Cols = 0;
    var Claims_Item_DigitalHelp_Heading_Rows = 0;
    var Claims_Item_DigitalHelp_Records = 0;

    var Claims_Item_DigitalHelp_ListIndex = -1;
    var Claims_Item_DigitalHelp_Mode = 0;
    var Claims_Item_DigitalHelp_C1Win = '';
    
    function Claims_Item_DigitalHelp_setVars(iMode, iParentIdx, sC1Win) {
        var sVal;
        Claims_Item_DigitalHelp_Mode = iMode;
        Claims_Item_DigitalHelp_ParentIdx = iParentIdx;
        Claims_Item_DigitalHelp_C1Win = sC1Win;
        tblClaims_Item_DigitalHelp = GetObjectByID('Claims_Item_DigitalHelp_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = "&nbsp;|" + (Claims_Item_DigitalHelp_Mode > 0 ? "<input type='checkBox' name='chkClaims_Item_DigitalHelp_All' id='chkClaims_Item_DigitalHelp_All' onclick='Claims_Item_DigitalHelp_SetArrayValueByID(this.checked)' />" : "&nbsp;")
           + "|" + sCap_51_304 + "|" + sCap_51_249 + "|" + sCap_51_305;
            //+"|Symbol|Title|Image";
       Claims_Item_DigitalHelp_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_Item_DigitalHelp_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_Item_DigitalHelp_ListIndex) return;
    Claims_Item_DigitalHelp_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_Item_DigitalHelp, iNewIndex, Claims_Item_DigitalHelp_Heading_Rows);
    Claims_Item_DigitalHelp_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_Item_DigitalHelp_putHeading(sHeading) {
    if (tblClaims_Item_DigitalHelp == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblClaims_Item_DigitalHelp.rows[0];
	if (objRow == undefined) {
	    objRow = tblClaims_Item_DigitalHelp.insertRow(Claims_Item_DigitalHelp_Records);
	    Claims_Item_DigitalHelp_Records++;
	}
	Claims_Item_DigitalHelp_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	Claims_Item_DigitalHelp_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 3) ? "95%" : "1%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_Item_DigitalHelp_addItem(sImageID, sImageSymbol, sImageTitle, sImageName, iIsInclude) {
    if (tblClaims_Item_DigitalHelp == null) return;
    if (Claims_Item_DigitalHelp_Mode < 1 && !iIsInclude < 1) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    iRow = Claims_Item_DigitalHelp_Records;
    objRow = tblClaims_Item_DigitalHelp.insertRow(iRow);
    Claims_Item_DigitalHelp_Records++;
    
    objRow.setAttribute("id", "trClaims_Item_DigitalHelp_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_Item_DigitalHelp_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - Claims_Item_DigitalHelp_Heading_Rows + 1) + ".</span>&nbsp;"
                    + "<input type='hidden' id='hdClaims_Item_DigitalHelp_ImageID_" + iRow + "' name='hdClaims_Item_DigitalHelp_ImageID_" + iRow + "' value='" + sImageID + "'/>"
                    + "<input type='hidden' id='hdClaims_Item_DigitalHelp_ImageName_" + iRow + "' name='hdClaims_Item_DigitalHelp_ImageName_" + iRow + "' value='" + sImageName + "'/>";
                break;

            case 1:             // Include
                sHTML = "&nbsp;<input type='checkbox' id='chkClaims_Item_DigitalHelp_Include_" + iRow + "' name='chkClaims_Item_DigitalHelp_Include_" + iRow + "' "
                    + " value='1' " + (iIsInclude > 0 ? " checked " : " ") + " " + ((Claims_Item_DigitalHelp_Mode > 0) ? "" : " disabled ") + " />&nbsp;";
                break;

            case 2:             // Image Symbol
                sHTML = "<a id='ancClaims_Item_DigitalHelp_ImageSymbol_" + iRow + "' name='ancClaims_Item_DigitalHelp_ImageSymbol_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkClaims_Item_DigitalHelp_Include_" + iRow + "') >" + sImageSymbol + "</a>&nbsp;";
                break;

            case 3:             // Image Descr
                sHTML = "<input type='text' id='txtClaims_Item_DigitalHelp_ImageTitle_" + iRow + "' name='txtClaims_Item_DigitalHelp_ImageTitle_" + iRow + "' "
                    + " readonly value='" + sImageTitle + "' "
                    + " class='InputNoBorder questext2'  style='text-align: left; background-color: transparent' />";
                break;

            case 4:            // Image
                sHTML = "&nbsp;<img id='imgClaims_Item_DigitalHelp_" + iRow + "' name='imgClaims_Item_DigitalHelp_" + iRow + "' src='" + jRootPath + "/Community/QRImages/" + sImageName + "' style='width:120px; height:120px; cursor: pointer;' />";
                break;

            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 3) ? "95%" : "1%");
        sAlign = ((i == 0) ? "right" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Claims_Item_DigitalHelp_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}

function Claims_Item_DigitalHelp_SwapRow(i, j) {
    SwapValueByID('hdClaims_Item_DigitalHelp_ImageID', '', i, j);
    SwapValueByID('hdClaims_Item_DigitalHelp_ImageName', '', i, j);
    SwapValueByID('chkClaims_Item_DigitalHelp_Include', 'chk', i, j);
    SwapValueByID('ancClaims_Item_DigitalHelp_ImageSymbol', 'html', i, j);
    SwapValueByID('txtClaims_Item_DigitalHelp_ImageTitle', '', i, j);
    SwapAttributeByID('imgClaims_Item_DigitalHelp', '', 'src', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function Claims_Item_DigitalHelp_Save(jCalledFrom) {
    if (Claims_Item_DigitalHelp_Records < 1) return true;
    var i, sIds = '', sDs = '';

    for (i = Claims_Item_DigitalHelp_Heading_Rows; i < Claims_Item_DigitalHelp_Records; i++) {
        if (!GetValueByID('chkClaims_Item_DigitalHelp_Include_' + i, 'chk') || IsBlank(GetValueByID('hdClaims_Item_DigitalHelp_ImageID_' + i))) continue;
        sIds += ((sIds == '') ? "" : ",") + GetValueByID('hdClaims_Item_DigitalHelp_ImageID_' + i);
        sDs += ((sDs == '') ? "" : ",") + "<abbr onclick=javascript:jsOpenImage('"+ GetValueByID('hdClaims_Item_DigitalHelp_ImageName_' + i) +"') title='" + GetValueByID('txtClaims_Item_DigitalHelp_ImageTitle_' + i) + "' style='cursor: pointer;'>" + GetValueByID('ancClaims_Item_DigitalHelp_ImageSymbol_' + i, 'html') + "</abbr>";
    }
    if (!IsBlank(Claims_Item_DigitalHelp_C1Win)){
        SetParentWindowValueByID('hdClaimsItemDefectPoints_DigitalIDs_' + Claims_Item_DigitalHelp_ParentIdx, '', sIds);
        SetParentWindowValueByID('spnClaimsItemDefectPoints_DigitalDs_' + Claims_Item_DigitalHelp_ParentIdx, 'html', sDs);
    }
    else{
        SetParentValueByID('hdClaimsItemDefectPoints_DigitalIDs_' + Claims_Item_DigitalHelp_ParentIdx, '', sIds);
        SetParentValueByID('spnClaimsItemDefectPoints_DigitalDs_' + Claims_Item_DigitalHelp_ParentIdx, 'html', sDs);
    }
    jsC1Window_Hide(Claims_Item_DigitalHelp_C1Win);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function Claims_Item_DigitalHelp_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnClaims_Item_DigitalHelp_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = Claims_Item_DigitalHelp_ListIndex <= Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records;
    }

    oObj = GetObjectByID('btnClaims_Item_DigitalHelp_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = Claims_Item_DigitalHelp_ListIndex <= Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records;
    }

    oObj = GetObjectByID('btnClaims_Item_DigitalHelp_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = Claims_Item_DigitalHelp_ListIndex < Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records - 1;
    }

    oObj = GetObjectByID('btnClaims_Item_DigitalHelp_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = Claims_Item_DigitalHelp_ListIndex < Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records - 1;
    }

    oObj = GetObjectByID('btnClaims_Item_DigitalHelp_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = Claims_Item_DigitalHelp_ListIndex < Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records;
    }
}

function Claims_Item_DigitalHelp_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (Claims_Item_DigitalHelp_ListIndex < Claims_Item_DigitalHelp_Heading_Rows) Claims_Item_DigitalHelp_ListIndex = Claims_Item_DigitalHelp_Heading_Rows;
    if (Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records) Claims_Item_DigitalHelp_ListIndex = Claims_Item_DigitalHelp_Records - 1;
    if (Claims_Item_DigitalHelp_ListIndex < Claims_Item_DigitalHelp_Heading_Rows || Claims_Item_DigitalHelp_ListIndex >= Claims_Item_DigitalHelp_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(Claims_Item_DigitalHelp_ListIndex - Claims_Item_DigitalHelp_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + Claims_Item_DigitalHelp_Heading_Rows - 1;
        if (sNewIndex < Claims_Item_DigitalHelp_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(Claims_Item_DigitalHelp_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(Claims_Item_DigitalHelp_Records - 1); }
    else // Up or Down
    { sNewIndex = Claims_Item_DigitalHelp_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < Claims_Item_DigitalHelp_Heading_Rows) sNewIndex = Claims_Item_DigitalHelp_Heading_Rows;
    if (sNewIndex >= Claims_Item_DigitalHelp_Records) sNewIndex = Claims_Item_DigitalHelp_Records - 1;
    if (sNewIndex < Claims_Item_DigitalHelp_Heading_Rows || sNewIndex >= Claims_Item_DigitalHelp_Records || sNewIndex == Claims_Item_DigitalHelp_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < Claims_Item_DigitalHelp_ListIndex) {            // Moving Up
        for (i = Claims_Item_DigitalHelp_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            Claims_Item_DigitalHelp_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = Claims_Item_DigitalHelp_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            Claims_Item_DigitalHelp_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    Claims_Item_DigitalHelp_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkClaims_Item_DigitalHelp_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------
}
//-----------------------------------------------------------------------	
// ================================================================================================
	