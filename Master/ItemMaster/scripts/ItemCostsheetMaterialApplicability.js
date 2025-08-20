// ============= Constants ========================================================================
//------ Constants ------//
var tblItemCostsheetMaterialApplicability = null;
var ItemCostsheetMaterialApplicability_Cols = 0;
var ItemCostsheetMaterialApplicability_Heading_Rows = 0;
var ItemCostsheetMaterialApplicability_Records = 0;
var ItemCostsheetMaterialApplicability_ScreenType = 0;
var ItemCostsheetMaterialApplicability_CSRowID = '';
var ItemCostsheetMaterialApplicability_RowIndex = 0;

var ItemCostsheetMaterialApplicability_ListIndex = -1;
var ItemCostsheetMaterialApplicability_C1Win = '';
var ItemCostsheetMaterialApplicability_Mode = 0;

var ItemCostsheetMaterialApplicability_ColorSizeApplicability = 0;
var ItemCostsheetMaterialApplicability_StyleColorList = '';
var ItemCostsheetMaterialApplicability_MaterialHasColor = 0;
var ItemCostsheetMaterialApplicability_StyleSizeList = '';

function ItemCostsheetMaterialApplicability_setVars(iMode, iScreenType, strC1Win, strCSRowID, iRowIndex, iColorSizeApplicability, iMaterialHasColor) {
    var sVal = '', iVal=0;
    tblItemCostsheetMaterialApplicability = GetObjectByID('ItemCostsheetMaterialApplicability_Table');

    ItemCostsheetMaterialApplicability_Mode = iMode;
    ItemCostsheetMaterialApplicability_ScreenType = iScreenType;
    ItemCostsheetMaterialApplicability_C1Win = strC1Win;
    ItemCostsheetMaterialApplicability_ColorSizeApplicability = iColorSizeApplicability;
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) ItemCostsheetMaterialApplicability_MaterialHasColor = iMaterialHasColor;
    ItemCostsheetMaterialApplicability_CSRowID = strCSRowID;
    ItemCostsheetMaterialApplicability_RowIndex = iRowIndex;

    sVal = '';
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) sVal = ItemCostsheetMaterialApplicability_GetValueByID('hdStyleColorList');
    ItemCostsheetMaterialApplicability_StyleColorList = sVal.split("|");
    if (ItemCostsheetMaterialApplicability_StyleColorList.length > 0 && !IsBlank(ItemCostsheetMaterialApplicability_StyleColorList[0])) iVal |= 1;

    sVal = '';
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) sVal = ItemCostsheetMaterialApplicability_GetValueByID('hdStyleSizeList');
    ItemCostsheetMaterialApplicability_StyleSizeList = sVal.split("|");
    if (ItemCostsheetMaterialApplicability_StyleSizeList.length > 0 && !IsBlank(ItemCostsheetMaterialApplicability_StyleSizeList[0])) iVal |= 2;
    ItemCostsheetMaterialApplicability_ColorSizeApplicability = iVal;

    // ------- Set Form Header -----------------------------------------
    DisplayFormHeader();
    // -----------------------------------------------------------------

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.";
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) {
        sVal += "|Style Color";
        if (ItemCostsheetMaterialApplicability_MaterialHasColor > 0)
            sVal += "&nbsp;<img style='cursor: pointer' onclick='javascript:ItemCostsheetMaterialApplicability_CopyStyleColor()' alt='Copy Style Color' src='" + jRootPath + "/sysImages/redo.gif' name='imgStyleColorCopy' />";
    }

    if (ItemCostsheetMaterialApplicability_MaterialHasColor > 0) sVal += "|Material Color";

    if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) || (ItemCostsheetMaterialApplicability_MaterialHasColor < 1)) {
        sVal += "|<input type='checkBox' name='chkItemCostsheetMaterialApplicability_ApplicabilityAll' id='chkItemCostsheetMaterialApplicability_ApplicabilityAll' onclick=ItemCostsheetMaterialApplicability_CheckAllRow() style='visibility:hidden' />";
    }
    
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) sVal += "|Sizes";

    ItemCostsheetMaterialApplicability_putHeading(sVal);
    // -----------------------------------------------------------------
}
function DisplayFormHeader() {
    var sVal = '';

    // Item Code
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('txtItemNo');
    SetValueByID('tdItemCode', 'html', sVal);

    // Item Description
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('txtStyleDescr');
    SetValueByID('tdItemDescription', 'html', sVal);

    // Item Intro Code
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('txtIntroCode');
    SetValueByID('tdItemIntroCode', 'html', sVal);

    // Material Code
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('hdItemNo_1_' + ItemCostsheetMaterialApplicability_RowIndex);
    SetValueByID('tdMaterialCode', 'html', sVal);

    // Material Description
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('hdComponentDescr_1_' + ItemCostsheetMaterialApplicability_RowIndex);
    SetValueByID('tdMaterialDescription', 'html', sVal);

}

function ItemCostsheetMaterialApplicability_GetValueByID(sObj, sType) {
    var sVal = '';
    if (!IsBlank(ItemCostsheetMaterialApplicability_C1Win))
        sVal = GetParentWindowValueByID(sObj, sType);
    else
        sVal = GetParentValueByID(sObj, sType);
    return sVal;
}

function ItemCostsheetMaterialApplicability_SetValueByID(sObj, sType, sVal) {
    if (!IsBlank(ItemCostsheetMaterialApplicability_C1Win))
        SetParentWindowValueByID(sObj, sType, sVal);
    else
        SetParentValueByID(sObj, sType, sVal);
}

function ItemCostsheetMaterialApplicability_SetAttributeByID(sObj, sType, sAttribute, sValue) {
    if (!IsBlank(ItemCostsheetMaterialApplicability_C1Win))
        SetParentWindowAttributeByID(sObj, sType, sAttribute, sValue)
    else
        SetParentAttributeByID(sObj, sType, sAttribute, sValue);
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ItemCostsheetMaterialApplicability_SetIndex(iNewIndex) {
    if (iNewIndex >= ItemCostsheetMaterialApplicability_Records) return;
    if (iNewIndex == ItemCostsheetMaterialApplicability_ListIndex) return;
    ItemCostsheetMaterialApplicability_ListIndex = iNewIndex;
    jsTableSelectRow(tblItemCostsheetMaterialApplicability, iNewIndex, ItemCostsheetMaterialApplicability_Heading_Rows);
}
// ================================================================================================


// ============= Heading & Add ====================================================================
function ItemCostsheetMaterialApplicability_putHeading(sHeading) {
    if (tblItemCostsheetMaterialApplicability == null) return;

    var i, iWidth, objRow, objCell, aCells, sHtml;

    // ------- Row 1 ---------------------------------------------------
    objRow = tblItemCostsheetMaterialApplicability.rows[0];
    if (objRow == undefined) {
        objRow = tblItemCostsheetMaterialApplicability.insertRow(ItemCostsheetMaterialApplicability_Records);
        ItemCostsheetMaterialApplicability_Records++;
    }
    ItemCostsheetMaterialApplicability_Heading_Rows++;

    aCells = sHeading.split("|");
    ItemCostsheetMaterialApplicability_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {

        objCell = objRow.insertCell(i);

        sHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2 && ItemCostsheetMaterialApplicability_MaterialHasColor > 0 && ItemCostsheetMaterialApplicability_Mode > 0) {
            sHelpAnchor = "javascript:jsOpenHelp('252','txtItemCostsheetMaterialApplicability_MatColor','hdItemCostsheetMaterialApplicability_MatColorID','btnItemCostsheetMaterialApplicability_MatColorID','',-1,1)";

            sHTML += "&nbsp;<img name='imgItemCostsheetMaterialApplicabilityColorHelp' id='imgItemCostsheetMaterialApplicabilityColorHelp' "
                + " style='cursor:pointer; visibility:" + (ItemCostsheetMaterialApplicability_ScreenType > 0 ? "visible" : "hidden") + ";' "
                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";
            sHTML += "<input type='hidden' name='txtItemCostsheetMaterialApplicability_MatColor' id='txtItemCostsheetMaterialApplicability_MatColor' value='' />"
            sHTML += "<input type='hidden' name='hdItemCostsheetMaterialApplicability_MatColorID' id='hdItemCostsheetMaterialApplicability_MatColorID' value='' />"
            sHTML += "<input type='button' name='btnItemCostsheetMaterialApplicability_MatColorID' id='btnItemCostsheetMaterialApplicability_MatColorID' "
                + " onclick='ItemCostsheetMaterialApplicability_MatColor_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />";

            sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', true, 'imgItemCostsheetMaterialApplicabilityColorHelp', 'imgItemCostsheetMaterialApplicabilityColorHelp', ##SHOW##)";
            objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
            objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
        }
        objCell.innerHTML = sHTML;

        if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
            if (i < aCells.length - 1) objCell.rowSpan = "2";
            else {
                objCell.colSpan = ItemCostsheetMaterialApplicability_StyleSizeList.length;
                sVal = ItemCostsheetMaterialApplicability_GetValueByID('cboSizeGroup', 'cbo');
                if (IsBlank(sVal)) sVal = ItemCostsheetMaterialApplicability_GetValueByID('spnSizeGroupText', 'html');
                if (!IsBlank(sVal)) objCell.innerHTML = "<span class='questext2'>" + sVal + "</span>";
            }
        }

        objCell.noWrap = "nowrap";
        iWidth = "2%";   // iWidth = ((i == 0 || ((ItemCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

    // ------- Row 2 ---------------------------------------------------
    if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
        objRow = tblItemCostsheetMaterialApplicability.rows[ItemCostsheetMaterialApplicability_Heading_Rows];
        if (objRow == undefined) {
            objRow = tblItemCostsheetMaterialApplicability.insertRow(ItemCostsheetMaterialApplicability_Records);
            ItemCostsheetMaterialApplicability_Records++;
        }
        ItemCostsheetMaterialApplicability_Heading_Rows++;

        for (i = 0; i < ItemCostsheetMaterialApplicability_StyleSizeList.length; i++) {
            objCell = objRow.insertCell(i);

            aCells = ItemCostsheetMaterialApplicability_StyleSizeList[i].split("~");

            if (aCells.length < 2 || IsBlank(aCells[0]) || IsBlank(aCells[1])) continue;

            sHtml = "<input type='hidden' id='hdStyleSizeID' name='hdStyleSizeID' value=" + aCells[1] + " />";
            sHtml += "<span class='NinePX Bold'>&nbsp;" + aCells[0] + "&nbsp;</span>";
            if (ItemCostsheetMaterialApplicability_Mode > 0 && (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1)) {
                sHtml += "<br/><input type='checkbox' id='chkSizeAll_" + aCells[1] + "' name='chkSizeAll_" + aCells[1] + "' "
                        + " value='1' onclick=ItemCostsheetMaterialApplicability_SizeCheckAllRow('" + aCells[1] + "',this.checked) />";
            }
            objCell.innerHTML = sHtml;
            iWidth = "2%";
            jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            //            ItemCostsheetMaterialApplicability_Cols++;
        }
        objRow.style.backgroundColor = TABLE_HEADING_COLOR;
        objRow.style.color = TABLE_HEADING_FORECOLOR;
    }
    // -----------------------------------------------------------------
}

function ItemCostsheetMaterialApplicability_addItem() {
    if (tblItemCostsheetMaterialApplicability == null) return;

    var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor, str, sVal1, sVal2, aColor, aSize, sColorID, sColorDs,
        sParentMatColorID, sParentMatColorDs, bIsRowChecked, sMatColorID, sMatColorDs, sApplicableSizeString, bAllSize, aColorSizeRow;

    sParentMatColorDs = ItemCostsheetMaterialApplicability_GetValueByID('txtColor_1_' + ItemCostsheetMaterialApplicability_RowIndex, '');
    sParentMatColorID = ItemCostsheetMaterialApplicability_GetValueByID('hdColorID_1_' + ItemCostsheetMaterialApplicability_RowIndex, '');
    sVal = ItemCostsheetMaterialApplicability_GetValueByID('hdColorSizeDetails_1_' + ItemCostsheetMaterialApplicability_RowIndex, '');
    aColorSizeRow = sVal.split(")MAT(");

    for (iLoop = 0; iLoop < ItemCostsheetMaterialApplicability_StyleColorList.length; iLoop++) {

        iRow = ItemCostsheetMaterialApplicability_Records;
        objRow = tblItemCostsheetMaterialApplicability.insertRow(iRow);
        ItemCostsheetMaterialApplicability_Records++;

        objRow.setAttribute("id", iRow); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        sColorID = ''; sColorDs = '';
        aColor = ItemCostsheetMaterialApplicability_StyleColorList[iLoop].split("~");
        sColorDs = aColor[0];
        if (aColor.length > 1) sColorID = aColor[1];

        // Fetch Style Color Row
        sMatColorID = ''; sMatColorDs = '', sApplicableSizeString = ''; bIsRowChecked = false; bAllSize = false;
        if (aColorSizeRow.length < 1 || IsBlank(aColorSizeRow[0])) {
            sMatColorID = sParentMatColorID;
            sMatColorDs = sParentMatColorDs;
            bAllSize = true;
        }
        else {
            sVal = FetchStyleColorRow(sColorID, aColorSizeRow);
            aStyleColorRow = sVal.split(")COL(");
            if (aStyleColorRow.length > 2) {
                sMatColorID = aStyleColorRow[1];
                sMatColorDs = aStyleColorRow[2];
                sApplicableSizeString = aStyleColorRow[3];
                if (ItemCostsheetMaterialApplicability_ColorSizeApplicability == 1 && ItemCostsheetMaterialApplicability_MaterialHasColor < 1) bIsRowChecked = true;
            }
        }

        for (i = 0, iCol = 0; i < 4; i++) {
            if (i == 1 && (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) != 1) continue;
            if (i == 2 && ItemCostsheetMaterialApplicability_MaterialHasColor < 1) continue;
            if (i == 3 && (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2 && (ItemCostsheetMaterialApplicability_MaterialHasColor > 0)) continue;

            objCell = objRow.insertCell(iCol++);
            sAlign = "left";
            switch (i) {
                case 0: // Sr. No.
                    sHTML = "<span class='questext2'>" + (iRow - ItemCostsheetMaterialApplicability_Heading_Rows + 1) + ".&nbsp;</span>";
                    sHTML += "<input type='hidden' id='hdItemCostsheetMaterialApplicability_ColorID_" + iRow + "' name='hdItemCostsheetMaterialApplicability_ColorID_" + iRow + "' value='" + sColorID + "' />";
                    sHTML += "<input type='hidden' name='hdItemCostsheetMaterialApplicability_MatColorID_" + iRow + "' id='hdItemCostsheetMaterialApplicability_MatColorID_" + iRow + "' value='" + sMatColorID + "' />"
                    sAlign = "right";
                    break;
                case 1: // Color
                    sHTML = "<input type='text' id='txtItemCostsheetMaterialApplicability_Color_" + iRow + "' name='txtItemCostsheetMaterialApplicability_Color_" + iRow + "' class='InputNoBorder questext2' readonly "
                        + " value='" + sColorDs + "' style='width:120px;background-color:transparent' />";
                    break;
                case 2: // Material Color
                    sHelpAnchor = "javascript:jsOpenHelp('252','txtItemCostsheetMaterialApplicability_MatColor_" + iRow + "','hdItemCostsheetMaterialApplicability_MatColorID_" + iRow + "','','',-1,1)";

                    sHTML = "<div id='divItemCostsheetMaterialApplicability_MatColor_" + iRow + "' >";
                    sHTML += "<input type='text' id='txtItemCostsheetMaterialApplicability_MatColor_" + iRow + "' name='txtItemCostsheetMaterialApplicability_MatColor_" + iRow + "' class='InputBorder questext2' "
                                    + " readonly " + ((ItemCostsheetMaterialApplicability_Mode == 0) ? " readonly " : " ") + " "
                                    + " value='" + sMatColorDs + "' style='width:100px; background-color: transparent' />";
                    if (ItemCostsheetMaterialApplicability_Mode > 0) {
                        sHTML += "&nbsp;<img name='imgItemCostsheetMaterialApplicabilityColorHelp_" + iRow + "' id='imgItemCostsheetMaterialApplicabilityColorHelp_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (ItemCostsheetMaterialApplicability_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + "onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                        sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', " + ((ItemCostsheetMaterialApplicability_Mode > 0) ? 'true' : 'false') + ", "
                            + " 'imgItemCostsheetMaterialApplicabilityColorHelp_" + iRow + "', 'imgItemCostsheetMaterialApplicabilityColorHelp_" + iRow + "', ##SHOW##)";

                        objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                        objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                    }
                    sHTML += "</div>";
                    sAlign = "center";
                    break;
                case 3: // Applicability
                    sHTML = "<input type='checkbox' id='chkItemCostsheetMaterialApplicability_Applicability_" + iRow + "' name='chkItemCostsheetMaterialApplicability_Applicability_" + iRow + "' "
                        + " " + ((ItemCostsheetMaterialApplicability_Mode < 1) ? " disabled " : "") + " "
                        + " " + (bIsRowChecked ? " checked " : "") + " "
                        + " onclick='ItemCostsheetMaterialApplicability_CheckRow(" + iRow + ")' value='1' />";
                    sAlign = "center";
                    break;
                default:         // 
                    continue;
                    break;
            } //Switch
            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";
            iWidth = "2%";   // iWidth = ((i == 0 || ((ItemCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");
            // sAlign = ((i == 0 || ((ItemCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "center" : "left");

            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

        } //For 

        // Size
        if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
            for (iSizeLoop = 0; iSizeLoop < ItemCostsheetMaterialApplicability_StyleSizeList.length; iSizeLoop++) {
                objCell = objRow.insertCell(iCol++);
                aSize = ItemCostsheetMaterialApplicability_StyleSizeList[iSizeLoop].split("~");

                objCell.innerHTML = "<input type='checkbox' id='chkSize_" + aSize[1] + "_" + iRow + "' name='chkSize_" + aSize[1] + "_" + iRow + "' "
                    + " " + ((ItemCostsheetMaterialApplicability_Mode < 1) ? " disabled " : "") + " "
                    + " " + ((bAllSize || sApplicableSizeString.indexOf(aSize[1]) >= 0) ? " checked " : "") + " value='1' />";
                iWidth = "2%";
                jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", "top", iWidth);
                jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
            }

        } // Size
    }
    objRow.setAttribute("onclick", "ItemCostsheetMaterialApplicability_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkItemCostsheetMaterialApplicability_ApplicabilityAll', 'chk', 'visibility', (ItemCostsheetMaterialApplicability_Mode > 0 && ItemCostsheetMaterialApplicability_Records > ItemCostsheetMaterialApplicability_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ItemCostsheetMaterialApplicability_CheckRow(jIdx) {

    var IsRowChecked, iCol, aSize;

    IsRowChecked = GetValueByID('chkItemCostsheetMaterialApplicability_Applicability_' + jIdx, 'chk');

    if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) return;

    for (iCol = 0; iCol < ItemCostsheetMaterialApplicability_StyleSizeList.length; iCol++) {
        aSize = ItemCostsheetMaterialApplicability_StyleSizeList[iCol].split("~");
        if (aSize.length < 2 || IsBlank(aSize[1])) continue;

        SetValueByID('chkSize_' + aSize[1] + '_' + jIdx, 'chk', IsRowChecked);
    }
}

function ItemCostsheetMaterialApplicability_CheckAllRow() {
    var IsChecked = GetValueByID('chkItemCostsheetMaterialApplicability_ApplicabilityAll', 'chk');
    for (i = ItemCostsheetMaterialApplicability_Heading_Rows; i < ItemCostsheetMaterialApplicability_Records; i++) {
        SetValueByID('chkItemCostsheetMaterialApplicability_Applicability_' + i, 'chk', IsChecked);
        ItemCostsheetMaterialApplicability_CheckRow(i);
    }
}

function ItemCostsheetMaterialApplicability_SizeCheckAllRow(sSizeID, IsChecked) {
    if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) return;
    SetArrayValueByID('chkSize_' + sSizeID, 'chk', IsChecked, ItemCostsheetMaterialApplicability_Records, true);
}
// ================================================================================================

// ================== Automate Material Colors ====================================================
function ItemCostsheetMaterialApplicability_CopyStyleColor() {
    var sColorID, sColorDs;

    for (i = ItemCostsheetMaterialApplicability_Heading_Rows; i < ItemCostsheetMaterialApplicability_Records; i++) {
        // if (!GetValueByID('chkItemCostsheetMaterialApplicability_Applicability_' + i, 'chk')) continue;
        sColorID = GetValueByID('hdItemCostsheetMaterialApplicability_ColorID_' + i);
        sColorDs = GetValueByID('txtItemCostsheetMaterialApplicability_Color_' + i);

        SetValueByID('hdItemCostsheetMaterialApplicability_MatColorID_' + i, '', sColorID);
        SetValueByID('txtItemCostsheetMaterialApplicability_MatColor_' + i, '', sColorDs);
    }
}

function ItemCostsheetMaterialApplicability_MatColor_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('txtItemCostsheetMaterialApplicability_MatColor');
    sID = GetValueByID('hdItemCostsheetMaterialApplicability_MatColorID');
    SetValueByID('hdItemCostsheetMaterialApplicability_MatColorID', '', ''); SetValueByID('txtItemCostsheetMaterialApplicability_MatColor', '', '');
    if (IsBlank(sID)) return;

    // --- Check If Duplicate --------------
    for (i = ItemCostsheetMaterialApplicability_Heading_Rows; i < ItemCostsheetMaterialApplicability_Records; i++) {
        SetValueByID('hdItemCostsheetMaterialApplicability_MatColorID_' + i, '', sID);
        SetValueByID('txtItemCostsheetMaterialApplicability_MatColor_' + i, '', sDs);
    }
}
// ================================================================================================

// ========================== Save ================================================================
function FetchStyleColorRow(sColorID, aColorSizeRow) {
    var aColorSizeCols = '', strReturn = '';
    for (i = 0; i < aColorSizeRow.length; i++) {
        aColorSizeCols = aColorSizeRow[i].split(")COL(");
        if (aColorSizeCols.length < 3) continue;

        if (allTrim(aColorSizeCols[0]) == allTrim(sColorID)) {
            strReturn += ")COL(" + allTrim(aColorSizeCols[1]);
            strReturn += ")COL(" + allTrim(aColorSizeCols[2]);
            strReturn += ")COL(" + allTrim(aColorSizeCols[3]);
            return strReturn;
        }
    }
    return strReturn;
}
// ================================================================================================

// ========================== Save ================================================================
function ItemCostsheetMaterialApplicability_Submit() {
    var iRow, iCol, IsRowChecked, IsSizeChecked, sMsg = '', str = '', sSzStr, sStyleColorID, sMaterialColorID, sMaterialColorDs, aSize;
    var sStyleColorString = '', sStyleSizeString = '';
    for (iRow = ItemCostsheetMaterialApplicability_Heading_Rows; iRow < ItemCostsheetMaterialApplicability_Records; iRow++) {

        sMsg = ''; sStyleColorID = ''; sMaterialColorID = ''; sMaterialColorDs = '', sSzStr = '';

        // Initialize Row Variables
        IsRowChecked = GetValueByID('chkItemCostsheetMaterialApplicability_Applicability_' + iRow, 'chk');
        if (ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) {
            sStyleColorID = GetValueByID('hdItemCostsheetMaterialApplicability_ColorID_' + iRow);
        }
        if (ItemCostsheetMaterialApplicability_MaterialHasColor > 0) {
            sMaterialColorID = GetValueByID('hdItemCostsheetMaterialApplicability_MatColorID_' + iRow);
            sMaterialColorDs = GetValueByID('txtItemCostsheetMaterialApplicability_MatColor_' + iRow);
        }

        // Check If Selected and Validate
        if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) {
            if (ItemCostsheetMaterialApplicability_MaterialHasColor > 0 && IsBlank(sMaterialColorID)) continue;
            if (ItemCostsheetMaterialApplicability_MaterialHasColor < 1 && !IsRowChecked) continue;
        }
        else {      // If Style Has Sizes
            for (iCol = 0, sSzStr = ''; iCol < ItemCostsheetMaterialApplicability_StyleSizeList.length; iCol++) {
                aSize = ItemCostsheetMaterialApplicability_StyleSizeList[iCol].split("~");
                if (aSize.length < 2 || IsBlank(aSize[1])) continue;

                IsSizeChecked = GetValueByID('chkSize_' + aSize[1] + '_' + iRow, 'chk');
                if (IsSizeChecked) {
                    sSzStr += (!IsBlank(sSzStr) ? ")SZ(" : "") + aSize[1];
                    if (sStyleSizeString.indexOf(aSize[1]) < 0)
                        sStyleSizeString += (!IsBlank(sStyleSizeString) ? "|" : "") + aSize[1];
                }

            }//For

            if (IsBlank(sSzStr)) {      // If No Size Selected
                if (ItemCostsheetMaterialApplicability_MaterialHasColor < 1) continue;
                else if (IsBlank(sMaterialColorID)) continue;
            }

            // Validation
            sMsg = "";
            if (ItemCostsheetMaterialApplicability_MaterialHasColor > 0) {
                if (IsBlank(sSzStr) && !IsBlank(sMaterialColorID)) {
                    sMsg = "Please select Applicable Size(s)";
                }
                else if (!IsBlank(sSzStr) && IsBlank(sMaterialColorID)) {
                    sMsg = "Please select Material Color";
                }

                if (!IsBlank(sMsg)) {
                    ItemCostsheetMaterialApplicability_SetIndex(iRow); 	//-- assign listindex --//
                    alert(sMsg);
                    return;
                }
            }
        }

        // Build String
        str += (!IsBlank(str) ? ")MAT(" : "")
                + sStyleColorID + ")COL(" + sMaterialColorID + ")COL(" + sMaterialColorDs + ")COL(" + sSzStr;

        if (!IsBlank(sStyleColorID) && sStyleColorString.indexOf(sStyleColorID) < 0)
            sStyleColorString += (!IsBlank(sStyleColorString) ? "|" : "") + sStyleColorID;
    }

    // Append Color & Size Count
    iRow = 0; if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 1) && !IsBlank(sStyleColorString)) iRow = sStyleColorString.split('|').length;
    iCol = 0; if ((ItemCostsheetMaterialApplicability_ColorSizeApplicability & 2) && !IsBlank(sStyleSizeString)) iCol = sStyleSizeString.split('|').length;

    ItemCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_ColorCount_1_' + ItemCostsheetMaterialApplicability_RowIndex, '', iRow);
    ItemCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_SizeCount_1_' + ItemCostsheetMaterialApplicability_RowIndex, '', iCol);
    ItemCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_1_' + ItemCostsheetMaterialApplicability_RowIndex, '', str);

    ItemCostsheetMaterialApplicability_SetAttributeByID('btnColorSizeDtl_1_' + ItemCostsheetMaterialApplicability_RowIndex, '', 'click', '');
    jsC1Window_Hide(ItemCostsheetMaterialApplicability_C1Win);
}
// ================================================================================================
