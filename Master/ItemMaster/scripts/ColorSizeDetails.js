// ============= Constants ========================================================================
//------ Constants ------//
var tblColorSizeDetails = null;
var ColorSizeDetails_Cols = 0;
var ColorSizeDetails_Heading_Rows = 0;
var ColorSizeDetails_Records = 0;
var ColorSizeDetails_ScreenType = 0;
var ColorSizeDetails_CSRowID = '';
var ColorSizeDetails_RowIndex = 0;

var ColorSizeDetails_ListIndex = -1;
var ColorSizeDetails_C1Win = '';
var ColorSizeDetails_Mode = 0;

var ColorSizeDetails_StyleHasColor = 0;
var ColorSizeDetails_StyleColorList = '';
var ColorSizeDetails_MaterialHasColor = 0;

var ColorSizeDetails_StyleHasSize = 0;
var ColorSizeDetails_StyleSizeList = '';

function ColorSizeDetails_setVars(iMode, iScreenType, strC1Win, strCSRowID, iRowIndex, iStyleHasColor, iStyleHasSize, iMaterialHasColor) {
    var sVal = '';
    tblColorSizeDetails = GetObjectByID('ColorSizeDetails_Table');

    ColorSizeDetails_Mode = iMode;
    ColorSizeDetails_ScreenType = iScreenType;
    ColorSizeDetails_C1Win = strC1Win;
    ColorSizeDetails_StyleHasColor = iStyleHasColor;
    ColorSizeDetails_StyleHasSize = iStyleHasSize;
    ColorSizeDetails_MaterialHasColor = iMaterialHasColor;
    ColorSizeDetails_CSRowID = strCSRowID;
    ColorSizeDetails_RowIndex = iRowIndex;

    if (ColorSizeDetails_StyleHasColor > 0) sVal = ColorSizeDetails_GetValueByID('hdStyleColorList');
    ColorSizeDetails_StyleColorList = sVal.split("|");
    if (ColorSizeDetails_StyleColorList.length < 1 || IsBlank(ColorSizeDetails_StyleColorList[0])) ColorSizeDetails_StyleHasColor = 0;

    if (ColorSizeDetails_StyleHasSize > 0) sVal = ColorSizeDetails_GetValueByID('hdStyleSizeList');
    ColorSizeDetails_StyleSizeList = sVal.split("|");
    if (ColorSizeDetails_StyleSizeList.length < 1 || IsBlank(ColorSizeDetails_StyleSizeList[0])) ColorSizeDetails_StyleHasSize = 0;

    // ------- Set Form Header -----------------------------------------
    DisplayFormHeader();
    // -----------------------------------------------------------------

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.";
    if (ColorSizeDetails_StyleHasColor > 0) {
        sVal += "|Style Color";
        if (ColorSizeDetails_MaterialHasColor > 0)
            sVal += "&nbsp;<img style='cursor: pointer' onclick='javascript:ColorSizeDetails_CopyStyleColor()' alt='Copy Style Color' src='" + jRootPath + "/sysImages/redo.gif' name='imgStyleColorCopy' />";
    }
    if (ColorSizeDetails_MaterialHasColor > 0) sVal += "|Material Color";
    if (ColorSizeDetails_MaterialHasColor < 1 || ColorSizeDetails_StyleHasSize > 0) {
        sVal += "|<input type='checkBox' name='chkColorSizeDetails_ApplicabilityAll' id='chkColorSizeDetails_ApplicabilityAll' onclick=ColorSizeDetails_CheckAllRow() style='visibility:hidden' />";
    }
    if (ColorSizeDetails_StyleHasSize > 0) sVal += "|Sizes";

    ColorSizeDetails_putHeading(sVal);
    // -----------------------------------------------------------------
}
function DisplayFormHeader() {
    var sVal = '';

    // Item Code
    sVal = ColorSizeDetails_GetValueByID('txtItemNo');
    SetValueByID('tdItemCode', 'html', sVal);

    // Item Description
    sVal = ColorSizeDetails_GetValueByID('txtStyleDescr');
    SetValueByID('tdItemDescription', 'html', sVal);

    // Item Intro Code
    sVal = ColorSizeDetails_GetValueByID('txtIntroCode');
    SetValueByID('tdItemIntroCode', 'html', sVal);

    // Material Code
    sVal = ColorSizeDetails_GetValueByID('hdItemNo_1_' + ColorSizeDetails_RowIndex);
    SetValueByID('tdMaterialCode', 'html', sVal);

    // Material Description
    sVal = ColorSizeDetails_GetValueByID('hdComponentDescr_1_' + ColorSizeDetails_RowIndex);
    SetValueByID('tdMaterialDescription', 'html', sVal);

}

function ColorSizeDetails_GetValueByID(sObj, sType) {
    var sVal = '';
    if (!IsBlank(ColorSizeDetails_C1Win))
        sVal = GetParentWindowValueByID(sObj, sType);
    else
        sVal = GetParentValueByID(sObj, sType);
    return sVal;
}

function ColorSizeDetails_SetValueByID(sObj, sType, sVal) {
    if (!IsBlank(ColorSizeDetails_C1Win))
        SetParentWindowValueByID(sObj, sType, sVal);
    else
        SetParentValueByID(sObj, sType, sVal);
}

function ColorSizeDetails_SetAttributeByID(sObj, sType, sAttribute, sValue) {
    if (!IsBlank(ColorSizeDetails_C1Win))
        SetParentWindowAttributeByID(sObj, sType, sAttribute, sValue)
    else
        SetParentAttributeByID(sObj, sType, sAttribute, sValue);
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ColorSizeDetails_SetIndex(iNewIndex) {
    if (iNewIndex >= ColorSizeDetails_Records) return;
    if (iNewIndex == ColorSizeDetails_ListIndex) return;
    ColorSizeDetails_ListIndex = iNewIndex;
    jsTableSelectRow(tblColorSizeDetails, iNewIndex, ColorSizeDetails_Heading_Rows);
}
// ================================================================================================


// ============= Heading & Add ====================================================================
function ColorSizeDetails_putHeading(sHeading) {
    if (tblColorSizeDetails == null) return;

    var i, iWidth, objRow, objCell, aCells, sHtml;

    // ------- Row 1 ---------------------------------------------------
    objRow = tblColorSizeDetails.rows[0];
    if (objRow == undefined) {
        objRow = tblColorSizeDetails.insertRow(ColorSizeDetails_Records);
        ColorSizeDetails_Records++;
    }
    ColorSizeDetails_Heading_Rows++;

    aCells = sHeading.split("|");
    ColorSizeDetails_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {

        objCell = objRow.insertCell(i);

        sHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2 && ColorSizeDetails_StyleHasColor > 0 && ColorSizeDetails_MaterialHasColor > 0 && ColorSizeDetails_Mode > 0) {
            sHelpAnchor = "javascript:jsOpenHelp('252','txtColorSizeDetails_MatColor','hdColorSizeDetails_MatColorID','btnColorSizeDetails_MatColorID','',-1,1)";

            sHTML += "&nbsp;<img name='imgColorSizeDetailsColorHelp' id='imgColorSizeDetailsColorHelp' "
                + " style='cursor:pointer; visibility:" + (ColorSizeDetails_ScreenType > 0 ? "visible" : "hidden") + ";' "
                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";
            sHTML += "<input type='hidden' name='txtColorSizeDetails_MatColor' id='txtColorSizeDetails_MatColor' value='' />"
            sHTML += "<input type='hidden' name='hdColorSizeDetails_MatColorID' id='hdColorSizeDetails_MatColorID' value='' />"
            sHTML += "<input type='button' name='btnColorSizeDetails_MatColorID' id='btnColorSizeDetails_MatColorID' "
                + " onclick='ColorSizeDetails_MatColor_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />";

            sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', true, 'imgColorSizeDetailsColorHelp', 'imgColorSizeDetailsColorHelp', ##SHOW##)";
            objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
            objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
        }
        objCell.innerHTML = sHTML;

        if (ColorSizeDetails_StyleHasSize > 0) {
            if (i < aCells.length - 1) objCell.rowSpan = "2";
            else {
                objCell.colSpan = ColorSizeDetails_StyleSizeList.length;
                sVal = ColorSizeDetails_GetValueByID('cboSizeGroup', 'cbo');
                if (!IsBlank(sVal)) objCell.innerHTML = "<span class='questext2'>" + sVal + "</span>";
            }
        }

        objCell.noWrap = "nowrap";
        iWidth = "2%";   // iWidth = ((i == 0 || ((ColorSizeDetails_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

    // ------- Row 2 ---------------------------------------------------
    if (ColorSizeDetails_StyleHasSize > 0) {
        objRow = tblColorSizeDetails.rows[ColorSizeDetails_Heading_Rows];
        if (objRow == undefined) {
            objRow = tblColorSizeDetails.insertRow(ColorSizeDetails_Records);
            ColorSizeDetails_Records++;
        }
        ColorSizeDetails_Heading_Rows++;

        for (i = 0; i < ColorSizeDetails_StyleSizeList.length; i++) {
            objCell = objRow.insertCell(i);

            aCells = ColorSizeDetails_StyleSizeList[i].split("~");

            if (aCells.length < 2 || IsBlank(aCells[0]) || IsBlank(aCells[1])) continue;

            sHtml = "<input type='hidden' id='hdStyleSizeID' name='hdStyleSizeID' value=" + aCells[1] + " />";
            sHtml += "<span class='NinePX Bold'>&nbsp;" + aCells[0] + "&nbsp;</span>";
            if (ColorSizeDetails_Mode > 0 && ColorSizeDetails_StyleHasColor > 0) {
                sHtml += "<br/><input type='checkbox' id='chkSizeAll_" + aCells[1] + "' name='chkSizeAll_" + aCells[1] + "' "
                        + " value='1' onclick=ColorSizeDetails_SizeCheckAllRow('" + aCells[1] + "',this.checked) />";
            }
            objCell.innerHTML = sHtml;
            iWidth = "2%";
            jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            //            ColorSizeDetails_Cols++;
        }
        objRow.style.backgroundColor = TABLE_HEADING_COLOR;
        objRow.style.color = TABLE_HEADING_FORECOLOR;
    }
    // -----------------------------------------------------------------
}

function ColorSizeDetails_addItem() {
    if (tblColorSizeDetails == null) return;

    var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor, str, sVal1, sVal2, aColor, aSize, sColorID, sColorDs,
        sParentMatColorID, sParentMatColorDs, bIsRowChecked, sMatColorID, sMatColorDs, sApplicableSizeString, bAllSize, aColorSizeRow;

    sParentMatColorDs = ColorSizeDetails_GetValueByID('txtColor_1_' + ColorSizeDetails_RowIndex, '');
    sParentMatColorID = ColorSizeDetails_GetValueByID('hdColorID_1_' + ColorSizeDetails_RowIndex, '');
    sVal = ColorSizeDetails_GetValueByID('hdColorSizeDetails_1_' + ColorSizeDetails_RowIndex, '');
    aColorSizeRow = sVal.split(")MAT(");

    for (iLoop = 0; iLoop < ColorSizeDetails_StyleColorList.length; iLoop++) {

        iRow = ColorSizeDetails_Records;
        objRow = tblColorSizeDetails.insertRow(iRow);
        ColorSizeDetails_Records++;

        objRow.setAttribute("id", iRow); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        sColorID = ''; sColorDs = '';
        aColor = ColorSizeDetails_StyleColorList[iLoop].split("~");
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
                if (ColorSizeDetails_StyleHasColor > 0 && ColorSizeDetails_StyleHasSize < 1 && ColorSizeDetails_MaterialHasColor < 1) bIsRowChecked = true;
            }
        }

        for (i = 0, iCol = 0; i < 4; i++) {
            if (i == 1 && ColorSizeDetails_StyleHasColor <= 0) continue;
            if (i == 2 && ColorSizeDetails_MaterialHasColor <= 0) continue;
            if (i == 3 && (ColorSizeDetails_StyleHasSize < 1 && ColorSizeDetails_MaterialHasColor > 0)) continue;

            objCell = objRow.insertCell(iCol++);
            sAlign = "left";
            switch (i) {
                case 0: // Sr. No.
                    sHTML = "<span class='questext2'>" + (iRow - ColorSizeDetails_Heading_Rows + 1) + ".&nbsp;</span>";
                    sHTML += "<input type='hidden' id='hdColorSizeDetails_ColorID_" + iRow + "' name='hdColorSizeDetails_ColorID_" + iRow + "' value='" + sColorID + "' />";
                    sHTML += "<input type='hidden' name='hdColorSizeDetails_MatColorID_" + iRow + "' id='hdColorSizeDetails_MatColorID_" + iRow + "' value='" + sMatColorID + "' />"
                    sAlign = "right";
                    break;
                case 1: // Color
                    sHTML = "<input type='text' id='txtColorSizeDetails_Color_" + iRow + "' name='txtColorSizeDetails_Color_" + iRow + "' class='InputNoBorder questext2' readonly "
                        + " value='" + sColorDs + "' style='width:120px;background-color:transparent' />";
                    break;
                case 2: // Material Color
                    sHelpAnchor = "javascript:jsOpenHelp('252','txtColorSizeDetails_MatColor_" + iRow + "','hdColorSizeDetails_MatColorID_" + iRow + "','','',-1,1)";

                    sHTML = "<div id='divColorSizeDetails_MatColor_" + iRow + "' >";
                    sHTML += "<input type='text' id='txtColorSizeDetails_MatColor_" + iRow + "' name='txtColorSizeDetails_MatColor_" + iRow + "' class='InputBorder questext2' "
                                    + " readonly " + ((ColorSizeDetails_Mode == 0) ? " readonly " : " ") + " "
                                    + " value='" + sMatColorDs + "' style='width:100px; background-color: transparent' />";
                    if (ColorSizeDetails_Mode > 0) {
                        sHTML += "&nbsp;<img name='imgColorSizeDetailsColorHelp_" + iRow + "' id='imgColorSizeDetailsColorHelp_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (ColorSizeDetails_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + "onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                        sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', " + ((ColorSizeDetails_Mode > 0) ? 'true' : 'false') + ", "
                            + " 'imgColorSizeDetailsColorHelp_" + iRow + "', 'imgColorSizeDetailsColorHelp_" + iRow + "', ##SHOW##)";

                        objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                        objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                    }
                    sHTML += "</div>";
                    sAlign = "center";
                    break;
                case 3: // Applicability
                    sHTML = "<input type='checkbox' id='chkColorSizeDetails_Applicability_" + iRow + "' name='chkColorSizeDetails_Applicability_" + iRow + "' "
                        + " " + ((ColorSizeDetails_Mode < 1) ? " disabled " : "") + " "
                        + " " + (bIsRowChecked ? " checked " : "") + " "
                        + " onclick='ColorSizeDetails_CheckRow(" + iRow + ")' value='1' />";
                    sAlign = "center";
                    break;
                default:         // 
                    continue;
                    break;
            } //Switch
            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";
            iWidth = "2%";   // iWidth = ((i == 0 || ((ColorSizeDetails_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");
            // sAlign = ((i == 0 || ((ColorSizeDetails_StyleHasColor > 0) ? i == 2 : i == 1)) ? "center" : "left");

            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

        } //For 

        // Size
        if (ColorSizeDetails_StyleHasSize > 0) {
            for (iSizeLoop = 0; iSizeLoop < ColorSizeDetails_StyleSizeList.length; iSizeLoop++) {
                objCell = objRow.insertCell(iCol++);
                aSize = ColorSizeDetails_StyleSizeList[iSizeLoop].split("~");

                objCell.innerHTML = "<input type='checkbox' id='chkSize_" + aSize[1] + "_" + iRow + "' name='chkSize_" + aSize[1] + "_" + iRow + "' "
                    + " " + ((ColorSizeDetails_Mode < 1) ? " disabled " : "") + " "
                    + " " + ((bAllSize || sApplicableSizeString.indexOf(aSize[1]) >= 0) ? " checked " : "") + " value='1' />";
                iWidth = "2%";
                jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", "top", iWidth);
                jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
            }

        } // Size
    }
    objRow.setAttribute("onclick", "ColorSizeDetails_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkColorSizeDetails_ApplicabilityAll', 'chk', 'visibility', (ColorSizeDetails_Mode > 0 && ColorSizeDetails_Records > ColorSizeDetails_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ColorSizeDetails_CheckRow(jIdx) {

    var IsRowChecked, iCol, aSize;

    IsRowChecked = GetValueByID('chkColorSizeDetails_Applicability_' + jIdx, 'chk');

    if (ColorSizeDetails_StyleHasSize < 1) return;

    for (iCol = 0; iCol < ColorSizeDetails_StyleSizeList.length; iCol++) {
        aSize = ColorSizeDetails_StyleSizeList[iCol].split("~");
        if (aSize.length < 2 || IsBlank(aSize[1])) continue;

        SetValueByID('chkSize_' + aSize[1] + '_' + jIdx, 'chk', IsRowChecked);
    }
}

function ColorSizeDetails_CheckAllRow() {
    var IsChecked = GetValueByID('chkColorSizeDetails_ApplicabilityAll', 'chk');
    for (i = ColorSizeDetails_Heading_Rows; i < ColorSizeDetails_Records; i++) {
        SetValueByID('chkColorSizeDetails_Applicability_' + i, 'chk', IsChecked);
        ColorSizeDetails_CheckRow(i);
    }
}

function ColorSizeDetails_SizeCheckAllRow(sSizeID, IsChecked) {
    if (ColorSizeDetails_StyleHasSize <= 0) return;
    SetArrayValueByID('chkSize_' + sSizeID, 'chk', IsChecked, ColorSizeDetails_Records, true);
}
// ================================================================================================

// ================== Automate Material Colors ====================================================
function ColorSizeDetails_CopyStyleColor() {
    var sColorID, sColorDs;

    for (i = ColorSizeDetails_Heading_Rows; i < ColorSizeDetails_Records; i++) {
        // if (!GetValueByID('chkColorSizeDetails_Applicability_' + i, 'chk')) continue;
        sColorID = GetValueByID('hdColorSizeDetails_ColorID_' + i);
        sColorDs = GetValueByID('txtColorSizeDetails_Color_' + i);

        SetValueByID('hdColorSizeDetails_MatColorID_' + i, '', sColorID);
        SetValueByID('txtColorSizeDetails_MatColor_' + i, '', sColorDs);
    }
}

function ColorSizeDetails_MatColor_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('txtColorSizeDetails_MatColor');
    sID = GetValueByID('hdColorSizeDetails_MatColorID');
    SetValueByID('hdColorSizeDetails_MatColorID', '', ''); SetValueByID('txtColorSizeDetails_MatColor', '', '');
    if (IsBlank(sID)) return;

    // --- Check If Duplicate --------------
    for (i = ColorSizeDetails_Heading_Rows; i < ColorSizeDetails_Records; i++) {
        SetValueByID('hdColorSizeDetails_MatColorID_' + i, '', sID);
        SetValueByID('txtColorSizeDetails_MatColor_' + i, '', sDs);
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
function ColorSizeDetails_Submit() {
    var iRow, iCol, IsRowChecked, IsSizeChecked, sMsg = '', str = '', sSzStr, sStyleColorID, sMaterialColorID, sMaterialColorDs, aSize;
    var sStyleColorString = '', sStyleSizeString = '';
    for (iRow = ColorSizeDetails_Heading_Rows; iRow < ColorSizeDetails_Records; iRow++) {

        sMsg = ''; sStyleColorID = ''; sMaterialColorID = ''; sMaterialColorDs = '', sSzStr = '';

        // Initialize Row Variables
        IsRowChecked = GetValueByID('chkColorSizeDetails_Applicability_' + iRow, 'chk');
        if (ColorSizeDetails_StyleHasColor > 0)
            sStyleColorID = GetValueByID('hdColorSizeDetails_ColorID_' + iRow);
        if (ColorSizeDetails_MaterialHasColor > 0) {
            sMaterialColorID = GetValueByID('hdColorSizeDetails_MatColorID_' + iRow);
            sMaterialColorDs = GetValueByID('txtColorSizeDetails_MatColor_' + iRow);
        }

        // Check If Selected and Validate
        if (ColorSizeDetails_StyleHasSize < 1) {
            if (ColorSizeDetails_MaterialHasColor > 0 && IsBlank(sMaterialColorID)) continue;
            if (ColorSizeDetails_MaterialHasColor < 1 && !IsRowChecked) continue;
        }
        else {      // If Style Has Sizes
            for (iCol = 0, sSzStr = ''; iCol < ColorSizeDetails_StyleSizeList.length; iCol++) {
                aSize = ColorSizeDetails_StyleSizeList[iCol].split("~");
                if (aSize.length < 2 || IsBlank(aSize[1])) continue;

                IsSizeChecked = GetValueByID('chkSize_' + aSize[1] + '_' + iRow, 'chk');
                if (IsSizeChecked) {
                    sSzStr += (!IsBlank(sSzStr) ? ")SZ(" : "") + aSize[1];
                    if (sStyleSizeString.indexOf(aSize[1]) < 0)
                        sStyleSizeString += (!IsBlank(sStyleSizeString) ? "|" : "") + aSize[1];
                }

            }//For
            
            if (IsBlank(sSzStr) && ColorSizeDetails_MaterialHasColor < 1) continue;
            if (IsBlank(sSzStr) && ColorSizeDetails_MaterialHasColor > 0 && IsBlank(sMaterialColorID)) continue;
            
            // Validation
            sMsg = "";
            if (IsBlank(sSzStr) && ColorSizeDetails_MaterialHasColor > 0 && !IsBlank(sMaterialColorID)) {
                sMsg = "Please select Applicable Size(s)";
            }
            else if (!IsBlank(sSzStr) && ColorSizeDetails_MaterialHasColor > 0 && IsBlank(sMaterialColorID)) {
                sMsg = "Please select Material Color";
            }

            if (!IsBlank(sMsg)) {
                ColorSizeDetails_SetIndex(iRow); 	//-- assign listindex --//
                alert(sMsg);
                return;
            }
        }

        // Build String
        str += (!IsBlank(str) ? ")MAT(" : "")
                + sStyleColorID + ")COL(" + sMaterialColorID + ")COL(" + sMaterialColorDs + ")COL(" + sSzStr;

        if (!IsBlank(sStyleColorID) && sStyleColorString.indexOf(sStyleColorID) < 0)
            sStyleColorString += (!IsBlank(sStyleColorString) ? "|" : "") + sStyleColorID;
    }

    // Append Color & Size Count
    iRow = 0; if (ColorSizeDetails_StyleHasColor > 0 && !IsBlank(sStyleColorString)) iRow = sStyleColorString.split('|').length;
    iCol = 0; if (ColorSizeDetails_StyleHasSize > 0 && !IsBlank(sStyleSizeString)) iCol = sStyleSizeString.split('|').length;
    str += ')FLD(' + iRow + ')FLD(' + iCol

    ColorSizeDetails_SetValueByID('hdColorSizeDetails_1_' + ColorSizeDetails_RowIndex, '', str);
    ColorSizeDetails_SetAttributeByID('btnColorSizeDtl_1_' + ColorSizeDetails_RowIndex, '', 'click', '');
    jsC1Window_Hide(ColorSizeDetails_C1Win);
}
// ================================================================================================
