// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleCostsheetMaterialApplicability = null;
var SampleCostsheetMaterialApplicability_Cols = 0;
var SampleCostsheetMaterialApplicability_Heading_Rows = 0;
var SampleCostsheetMaterialApplicability_Records = 0;
var SampleCostsheetMaterialApplicability_ScreenType = 0;
var SampleCostsheetMaterialApplicability_CSRowID = '';
var SampleCostsheetMaterialApplicability_RowIndex = 0;

var SampleCostsheetMaterialApplicability_ListIndex = -1;
var SampleCostsheetMaterialApplicability_C1Win = '';
var SampleCostsheetMaterialApplicability_Mode = 0;

var SampleCostsheetMaterialApplicability_ColorSizeApplicability = 0;
var SampleCostsheetMaterialApplicability_StyleColorList = '';
var SampleCostsheetMaterialApplicability_MaterialHasColor = 0;
var SampleCostsheetMaterialApplicability_StyleSizeList = '';

function SampleCostsheetMaterialApplicability_setVars(iMode, iScreenType, strC1Win, strCSRowID, iRowIndex, iColorSizeApplicability, iMaterialHasColor) {
    var sVal = '', iVal=0;
    tblSampleCostsheetMaterialApplicability = GetObjectByID('SampleCostsheetMaterialApplicability_Table');

    SampleCostsheetMaterialApplicability_Mode = iMode;
    SampleCostsheetMaterialApplicability_ScreenType = iScreenType;
    SampleCostsheetMaterialApplicability_C1Win = strC1Win;
    SampleCostsheetMaterialApplicability_ColorSizeApplicability = iColorSizeApplicability;
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) SampleCostsheetMaterialApplicability_MaterialHasColor = iMaterialHasColor;
    SampleCostsheetMaterialApplicability_CSRowID = strCSRowID;
    SampleCostsheetMaterialApplicability_RowIndex = iRowIndex;

    sVal = '';
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdSampleColorList');
    SampleCostsheetMaterialApplicability_StyleColorList = sVal.split("|");
    if (SampleCostsheetMaterialApplicability_StyleColorList.length > 0 && !IsBlank(SampleCostsheetMaterialApplicability_StyleColorList[0])) iVal |= 1;

    sVal = '';
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdSampleSizeList');
    SampleCostsheetMaterialApplicability_StyleSizeList = sVal.split("|");
    if (SampleCostsheetMaterialApplicability_StyleSizeList.length > 0 && !IsBlank(SampleCostsheetMaterialApplicability_StyleSizeList[0])) iVal |= 2;
    SampleCostsheetMaterialApplicability_ColorSizeApplicability = iVal;

    // ------- Set Form Header -----------------------------------------
    DisplayFormHeader();
    // -----------------------------------------------------------------

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.";
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) {
        sVal += "|Style Color";
        if (SampleCostsheetMaterialApplicability_MaterialHasColor > 0)
            sVal += "&nbsp;<img style='cursor: pointer' onclick='javascript:SampleCostsheetMaterialApplicability_CopyStyleColor()' alt='Copy Style Color' src='" + jRootPath + "/sysImages/redo.gif' name='imgStyleColorCopy' />";
    }

    if (SampleCostsheetMaterialApplicability_MaterialHasColor > 0) sVal += "|Material Color";

    if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) || (SampleCostsheetMaterialApplicability_MaterialHasColor < 1)) {
        sVal += "|<input type='checkBox' name='chkSampleCostsheetMaterialApplicability_ApplicabilityAll' id='chkSampleCostsheetMaterialApplicability_ApplicabilityAll' onclick=SampleCostsheetMaterialApplicability_CheckAllRow() style='visibility:hidden' />";
    }
    
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) sVal += "|Sizes";

    SampleCostsheetMaterialApplicability_putHeading(sVal);
    // -----------------------------------------------------------------
}
function DisplayFormHeader() {
    var sVal = '';

    // Item Code
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('txtItemNo');
    SetValueByID('tdItemCode', 'html', sVal);

    // Item Description
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('txtStyleDescr');
    SetValueByID('tdItemDescription', 'html', sVal);

    // Item Intro Code
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('txtIntroCode');
    SetValueByID('tdItemIntroCode', 'html', sVal);

    // Material Code
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdItemNo_1_' + SampleCostsheetMaterialApplicability_RowIndex);
    SetValueByID('tdMaterialCode', 'html', sVal);

    // Material Description
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdComponentDescr_1_' + SampleCostsheetMaterialApplicability_RowIndex);
    SetValueByID('tdMaterialDescription', 'html', sVal);

}

function SampleCostsheetMaterialApplicability_GetValueByID(sObj, sType) {
    var sVal = '';
    if (!IsBlank(SampleCostsheetMaterialApplicability_C1Win))
        sVal = GetParentWindowValueByID(sObj, sType);
    else
        sVal = GetParentValueByID(sObj, sType);
    return sVal;
}

function SampleCostsheetMaterialApplicability_SetValueByID(sObj, sType, sVal) {
    if (!IsBlank(SampleCostsheetMaterialApplicability_C1Win))
        SetParentWindowValueByID(sObj, sType, sVal);
    else
        SetParentValueByID(sObj, sType, sVal);
}

function SampleCostsheetMaterialApplicability_SetAttributeByID(sObj, sType, sAttribute, sValue) {
    if (!IsBlank(SampleCostsheetMaterialApplicability_C1Win))
        SetParentWindowAttributeByID(sObj, sType, sAttribute, sValue)
    else
        SetParentAttributeByID(sObj, sType, sAttribute, sValue);
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SampleCostsheetMaterialApplicability_SetIndex(iNewIndex) {
    if (iNewIndex >= SampleCostsheetMaterialApplicability_Records) return;
    if (iNewIndex == SampleCostsheetMaterialApplicability_ListIndex) return;
    SampleCostsheetMaterialApplicability_ListIndex = iNewIndex;
    jsTableSelectRow(tblSampleCostsheetMaterialApplicability, iNewIndex, SampleCostsheetMaterialApplicability_Heading_Rows);
}
// ================================================================================================


// ============= Heading & Add ====================================================================
function SampleCostsheetMaterialApplicability_putHeading(sHeading) {
    if (tblSampleCostsheetMaterialApplicability == null) return;

    var i, iWidth, objRow, objCell, aCells, sHtml;

    // ------- Row 1 ---------------------------------------------------
    objRow = tblSampleCostsheetMaterialApplicability.rows[0];
    if (objRow == undefined) {
        objRow = tblSampleCostsheetMaterialApplicability.insertRow(SampleCostsheetMaterialApplicability_Records);
        SampleCostsheetMaterialApplicability_Records++;
    }
    SampleCostsheetMaterialApplicability_Heading_Rows++;

    aCells = sHeading.split("|");
    SampleCostsheetMaterialApplicability_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {

        objCell = objRow.insertCell(i);

        sHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2 && SampleCostsheetMaterialApplicability_MaterialHasColor > 0 && SampleCostsheetMaterialApplicability_Mode > 0) {
            sHelpAnchor = "javascript:jsOpenHelp('252','txtSampleCostsheetMaterialApplicability_MatColor','hdSampleCostsheetMaterialApplicability_MatColorID','btnSampleCostsheetMaterialApplicability_MatColorID','',-1,1)";

            sHTML += "&nbsp;<img name='imgSampleCostsheetMaterialApplicabilityColorHelp' id='imgSampleCostsheetMaterialApplicabilityColorHelp' "
                + " style='cursor:pointer; visibility:" + (SampleCostsheetMaterialApplicability_ScreenType > 0 ? "visible" : "hidden") + ";' "
                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";
            sHTML += "<input type='hidden' name='txtSampleCostsheetMaterialApplicability_MatColor' id='txtSampleCostsheetMaterialApplicability_MatColor' value='' />"
            sHTML += "<input type='hidden' name='hdSampleCostsheetMaterialApplicability_MatColorID' id='hdSampleCostsheetMaterialApplicability_MatColorID' value='' />"
            sHTML += "<input type='button' name='btnSampleCostsheetMaterialApplicability_MatColorID' id='btnSampleCostsheetMaterialApplicability_MatColorID' "
                + " onclick='SampleCostsheetMaterialApplicability_MatColor_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />";

            sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', true, 'imgSampleCostsheetMaterialApplicabilityColorHelp', 'imgSampleCostsheetMaterialApplicabilityColorHelp', ##SHOW##)";
            objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
            objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
        }
        objCell.innerHTML = sHTML;

        if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
            if (i < aCells.length - 1) objCell.rowSpan = "2";
            else {
                objCell.colSpan = SampleCostsheetMaterialApplicability_StyleSizeList.length;
                sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdSizeGroupDescr', '');
                if (!IsBlank(sVal)) objCell.innerHTML = "<span class='questext2'>" + sVal + "</span>";
            }
        }

        objCell.noWrap = "nowrap";
        iWidth = "2%";   // iWidth = ((i == 0 || ((SampleCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

    // ------- Row 2 ---------------------------------------------------
    if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
        objRow = tblSampleCostsheetMaterialApplicability.rows[SampleCostsheetMaterialApplicability_Heading_Rows];
        if (objRow == undefined) {
            objRow = tblSampleCostsheetMaterialApplicability.insertRow(SampleCostsheetMaterialApplicability_Records);
            SampleCostsheetMaterialApplicability_Records++;
        }
        SampleCostsheetMaterialApplicability_Heading_Rows++;

        for (i = 0; i < SampleCostsheetMaterialApplicability_StyleSizeList.length; i++) {
            objCell = objRow.insertCell(i);

            aCells = SampleCostsheetMaterialApplicability_StyleSizeList[i].split("~");

            if (aCells.length < 2 || IsBlank(aCells[0]) || IsBlank(aCells[1])) continue;

            sHtml = "<input type='hidden' id='hdStyleSizeID' name='hdStyleSizeID' value=" + aCells[1] + " />";
            sHtml += "<span class='NinePX Bold'>&nbsp;" + aCells[0] + "&nbsp;</span>";
            if (SampleCostsheetMaterialApplicability_Mode > 0 && (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1)) {
                sHtml += "<br/><input type='checkbox' id='chkSizeAll_" + aCells[1] + "' name='chkSizeAll_" + aCells[1] + "' "
                        + " value='1' onclick=SampleCostsheetMaterialApplicability_SizeCheckAllRow('" + aCells[1] + "',this.checked) />";
            }
            objCell.innerHTML = sHtml;
            iWidth = "2%";
            jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            //            SampleCostsheetMaterialApplicability_Cols++;
        }
        objRow.style.backgroundColor = TABLE_HEADING_COLOR;
        objRow.style.color = TABLE_HEADING_FORECOLOR;
    }
    // -----------------------------------------------------------------
}

function SampleCostsheetMaterialApplicability_addItem() {
    if (tblSampleCostsheetMaterialApplicability == null) return;

    var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor, str, sVal1, sVal2, aColor, aSize, sColorID, sColorDs,
        sParentMatColorID, sParentMatColorDs, bIsRowChecked, sMatColorID, sMatColorDs, sApplicableSizeString, bAllSize, aColorSizeRow;

    sParentMatColorDs = SampleCostsheetMaterialApplicability_GetValueByID('txtColor_1_' + SampleCostsheetMaterialApplicability_RowIndex, '');
    sParentMatColorID = SampleCostsheetMaterialApplicability_GetValueByID('hdColorID_1_' + SampleCostsheetMaterialApplicability_RowIndex, '');
    sVal = SampleCostsheetMaterialApplicability_GetValueByID('hdColorSizeDetails_1_' + SampleCostsheetMaterialApplicability_RowIndex, '');
    aColorSizeRow = sVal.split(")MAT(");

    for (iLoop = 0; iLoop < SampleCostsheetMaterialApplicability_StyleColorList.length; iLoop++) {

        iRow = SampleCostsheetMaterialApplicability_Records;
        objRow = tblSampleCostsheetMaterialApplicability.insertRow(iRow);
        SampleCostsheetMaterialApplicability_Records++;

        objRow.setAttribute("id", iRow); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        sColorID = ''; sColorDs = '';
        aColor = SampleCostsheetMaterialApplicability_StyleColorList[iLoop].split("~");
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
                if (SampleCostsheetMaterialApplicability_ColorSizeApplicability == 1 && SampleCostsheetMaterialApplicability_MaterialHasColor < 1) bIsRowChecked = true;
            }
        }

        for (i = 0, iCol = 0; i < 4; i++) {
            if (i == 1 && (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) != 1) continue;
            if (i == 2 && SampleCostsheetMaterialApplicability_MaterialHasColor < 1) continue;
            if (i == 3 && (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2 && (SampleCostsheetMaterialApplicability_MaterialHasColor > 0)) continue;

            objCell = objRow.insertCell(iCol++);
            sAlign = "left";
            switch (i) {
                case 0: // Sr. No.
                    sHTML = "<span class='questext2'>" + (iRow - SampleCostsheetMaterialApplicability_Heading_Rows + 1) + ".&nbsp;</span>";
                    sHTML += "<input type='hidden' id='hdSampleCostsheetMaterialApplicability_ColorID_" + iRow + "' name='hdSampleCostsheetMaterialApplicability_ColorID_" + iRow + "' value='" + sColorID + "' />";
                    sHTML += "<input type='hidden' name='hdSampleCostsheetMaterialApplicability_MatColorID_" + iRow + "' id='hdSampleCostsheetMaterialApplicability_MatColorID_" + iRow + "' value='" + sMatColorID + "' />"
                    sAlign = "right";
                    break;
                case 1: // Color
                    sHTML = "<input type='text' id='txtSampleCostsheetMaterialApplicability_Color_" + iRow + "' name='txtSampleCostsheetMaterialApplicability_Color_" + iRow + "' class='InputNoBorder questext2' readonly "
                        + " value='" + sColorDs + "' style='width:120px;background-color:transparent' />";
                    break;
                case 2: // Material Color
                    sHelpAnchor = "javascript:jsOpenHelp('252','txtSampleCostsheetMaterialApplicability_MatColor_" + iRow + "','hdSampleCostsheetMaterialApplicability_MatColorID_" + iRow + "','','',-1,1)";

                    sHTML = "<div id='divSampleCostsheetMaterialApplicability_MatColor_" + iRow + "' >";
                    sHTML += "<input type='text' id='txtSampleCostsheetMaterialApplicability_MatColor_" + iRow + "' name='txtSampleCostsheetMaterialApplicability_MatColor_" + iRow + "' class='InputBorder questext2' "
                                    + " readonly " + ((SampleCostsheetMaterialApplicability_Mode == 0) ? " readonly " : " ") + " "
                                    + " value='" + sMatColorDs + "' style='width:100px; background-color: transparent' />";
                    if (SampleCostsheetMaterialApplicability_Mode > 0) {
                        sHTML += "&nbsp;<img name='imgSampleCostsheetMaterialApplicabilityColorHelp_" + iRow + "' id='imgSampleCostsheetMaterialApplicabilityColorHelp_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (SampleCostsheetMaterialApplicability_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + "onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                        sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', " + ((SampleCostsheetMaterialApplicability_Mode > 0) ? 'true' : 'false') + ", "
                            + " 'imgSampleCostsheetMaterialApplicabilityColorHelp_" + iRow + "', 'imgSampleCostsheetMaterialApplicabilityColorHelp_" + iRow + "', ##SHOW##)";

                        objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                        objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                    }
                    sHTML += "</div>";
                    sAlign = "center";
                    break;
                case 3: // Applicability
                    sHTML = "<input type='checkbox' id='chkSampleCostsheetMaterialApplicability_Applicability_" + iRow + "' name='chkSampleCostsheetMaterialApplicability_Applicability_" + iRow + "' "
                        + " " + ((SampleCostsheetMaterialApplicability_Mode < 1) ? " disabled " : "") + " "
                        + " " + (bIsRowChecked ? " checked " : "") + " "
                        + " onclick='SampleCostsheetMaterialApplicability_CheckRow(" + iRow + ")' value='1' />";
                    sAlign = "center";
                    break;
                default:         // 
                    continue;
                    break;
            } //Switch
            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";
            iWidth = "2%";   // iWidth = ((i == 0 || ((SampleCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "2%" : "24%");
            // sAlign = ((i == 0 || ((SampleCostsheetMaterialApplicability_StyleHasColor > 0) ? i == 2 : i == 1)) ? "center" : "left");

            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

        } //For 

        // Size
        if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) {
            for (iSizeLoop = 0; iSizeLoop < SampleCostsheetMaterialApplicability_StyleSizeList.length; iSizeLoop++) {
                objCell = objRow.insertCell(iCol++);
                aSize = SampleCostsheetMaterialApplicability_StyleSizeList[iSizeLoop].split("~");

                objCell.innerHTML = "<input type='checkbox' id='chkSize_" + aSize[1] + "_" + iRow + "' name='chkSize_" + aSize[1] + "_" + iRow + "' "
                    + " " + ((SampleCostsheetMaterialApplicability_Mode < 1) ? " disabled " : "") + " "
                    + " " + ((bAllSize || sApplicableSizeString.indexOf(aSize[1]) >= 0) ? " checked " : "") + " value='1' />";
                iWidth = "2%";
                jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", "top", iWidth);
                jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
            }

        } // Size
    }
    objRow.setAttribute("onclick", "SampleCostsheetMaterialApplicability_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSampleCostsheetMaterialApplicability_ApplicabilityAll', 'chk', 'visibility', (SampleCostsheetMaterialApplicability_Mode > 0 && SampleCostsheetMaterialApplicability_Records > SampleCostsheetMaterialApplicability_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SampleCostsheetMaterialApplicability_CheckRow(jIdx) {

    var IsRowChecked, iCol, aSize;

    IsRowChecked = GetValueByID('chkSampleCostsheetMaterialApplicability_Applicability_' + jIdx, 'chk');

    if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) return;

    for (iCol = 0; iCol < SampleCostsheetMaterialApplicability_StyleSizeList.length; iCol++) {
        aSize = SampleCostsheetMaterialApplicability_StyleSizeList[iCol].split("~");
        if (aSize.length < 2 || IsBlank(aSize[1])) continue;

        SetValueByID('chkSize_' + aSize[1] + '_' + jIdx, 'chk', IsRowChecked);
    }
}

function SampleCostsheetMaterialApplicability_CheckAllRow() {
    var IsChecked = GetValueByID('chkSampleCostsheetMaterialApplicability_ApplicabilityAll', 'chk');
    for (i = SampleCostsheetMaterialApplicability_Heading_Rows; i < SampleCostsheetMaterialApplicability_Records; i++) {
        SetValueByID('chkSampleCostsheetMaterialApplicability_Applicability_' + i, 'chk', IsChecked);
        SampleCostsheetMaterialApplicability_CheckRow(i);
    }
}

function SampleCostsheetMaterialApplicability_SizeCheckAllRow(sSizeID, IsChecked) {
    if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) return;
    SetArrayValueByID('chkSize_' + sSizeID, 'chk', IsChecked, SampleCostsheetMaterialApplicability_Records, true);
}
// ================================================================================================

// ================== Automate Material Colors ====================================================
function SampleCostsheetMaterialApplicability_CopyStyleColor() {
    var sColorID, sColorDs;

    for (i = SampleCostsheetMaterialApplicability_Heading_Rows; i < SampleCostsheetMaterialApplicability_Records; i++) {
        // if (!GetValueByID('chkSampleCostsheetMaterialApplicability_Applicability_' + i, 'chk')) continue;
        sColorID = GetValueByID('hdSampleCostsheetMaterialApplicability_ColorID_' + i);
        sColorDs = GetValueByID('txtSampleCostsheetMaterialApplicability_Color_' + i);

        SetValueByID('hdSampleCostsheetMaterialApplicability_MatColorID_' + i, '', sColorID);
        SetValueByID('txtSampleCostsheetMaterialApplicability_MatColor_' + i, '', sColorDs);
    }
}

function SampleCostsheetMaterialApplicability_MatColor_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('txtSampleCostsheetMaterialApplicability_MatColor');
    sID = GetValueByID('hdSampleCostsheetMaterialApplicability_MatColorID');
    SetValueByID('hdSampleCostsheetMaterialApplicability_MatColorID', '', ''); SetValueByID('txtSampleCostsheetMaterialApplicability_MatColor', '', '');
    if (IsBlank(sID)) return;

    // --- Check If Duplicate --------------
    for (i = SampleCostsheetMaterialApplicability_Heading_Rows; i < SampleCostsheetMaterialApplicability_Records; i++) {
        SetValueByID('hdSampleCostsheetMaterialApplicability_MatColorID_' + i, '', sID);
        SetValueByID('txtSampleCostsheetMaterialApplicability_MatColor_' + i, '', sDs);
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
function SampleCostsheetMaterialApplicability_Submit() {
    var iRow, iCol, IsRowChecked, IsSizeChecked, sMsg = '', str = '', sSzStr, sStyleColorID, sMaterialColorID, sMaterialColorDs, aSize;
    var sStyleColorString = '', sStyleSizeString = '';
    for (iRow = SampleCostsheetMaterialApplicability_Heading_Rows; iRow < SampleCostsheetMaterialApplicability_Records; iRow++) {

        sMsg = ''; sStyleColorID = ''; sMaterialColorID = ''; sMaterialColorDs = '', sSzStr = '';

        // Initialize Row Variables
        IsRowChecked = GetValueByID('chkSampleCostsheetMaterialApplicability_Applicability_' + iRow, 'chk');
        if (SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) {
            sStyleColorID = GetValueByID('hdSampleCostsheetMaterialApplicability_ColorID_' + iRow);
        }
        if (SampleCostsheetMaterialApplicability_MaterialHasColor > 0) {
            sMaterialColorID = GetValueByID('hdSampleCostsheetMaterialApplicability_MatColorID_' + iRow);
            sMaterialColorDs = GetValueByID('txtSampleCostsheetMaterialApplicability_MatColor_' + iRow);
        }

        // Check If Selected and Validate
        if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) != 2) {
            if (SampleCostsheetMaterialApplicability_MaterialHasColor > 0 && IsBlank(sMaterialColorID)) continue;
            if (SampleCostsheetMaterialApplicability_MaterialHasColor < 1 && !IsRowChecked) continue;
        }
        else {      // If Style Has Sizes
            for (iCol = 0, sSzStr = ''; iCol < SampleCostsheetMaterialApplicability_StyleSizeList.length; iCol++) {
                aSize = SampleCostsheetMaterialApplicability_StyleSizeList[iCol].split("~");
                if (aSize.length < 2 || IsBlank(aSize[1])) continue;

                IsSizeChecked = GetValueByID('chkSize_' + aSize[1] + '_' + iRow, 'chk');
                if (IsSizeChecked) {
                    sSzStr += (!IsBlank(sSzStr) ? ")SZ(" : "") + aSize[1];
                    if (sStyleSizeString.indexOf(aSize[1]) < 0)
                        sStyleSizeString += (!IsBlank(sStyleSizeString) ? "|" : "") + aSize[1];
                }

            }//For

            if (IsBlank(sSzStr)) {      // If No Size Selected
                if (SampleCostsheetMaterialApplicability_MaterialHasColor < 1) continue;
                else if (IsBlank(sMaterialColorID)) continue;
            }

            // Validation
            sMsg = "";
            if (SampleCostsheetMaterialApplicability_MaterialHasColor > 0) {
                if (IsBlank(sSzStr) && !IsBlank(sMaterialColorID)) {
                    sMsg = "Please select Applicable Size(s)";
                }
                else if (!IsBlank(sSzStr) && IsBlank(sMaterialColorID)) {
                    sMsg = "Please select Material Color";
                }

                if (!IsBlank(sMsg)) {
                    SampleCostsheetMaterialApplicability_SetIndex(iRow); 	//-- assign listindex --//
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
    iRow = 0; if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 1) && !IsBlank(sStyleColorString)) iRow = sStyleColorString.split('|').length;
    iCol = 0; if ((SampleCostsheetMaterialApplicability_ColorSizeApplicability & 2) && !IsBlank(sStyleSizeString)) iCol = sStyleSizeString.split('|').length;

    SampleCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_ColorCount_1_' + SampleCostsheetMaterialApplicability_RowIndex, '', iRow);
    SampleCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_SizeCount_1_' + SampleCostsheetMaterialApplicability_RowIndex, '', iCol);
    SampleCostsheetMaterialApplicability_SetValueByID('hdColorSizeDetails_1_' + SampleCostsheetMaterialApplicability_RowIndex, '', str);

    SampleCostsheetMaterialApplicability_SetAttributeByID('btnColorSizeDtl_1_' + SampleCostsheetMaterialApplicability_RowIndex, '', 'click', '');
    jsC1Window_Hide(SampleCostsheetMaterialApplicability_C1Win);
}
// ================================================================================================
