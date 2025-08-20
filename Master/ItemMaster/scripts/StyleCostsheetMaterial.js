// ============= Constants ========================================================================
//------ Constants ------//
var tblStyleCostsheetMaterial = null;
var StyleCostsheetMaterial_Cols = 0;
var StyleCostsheetMaterial_Heading_Rows = 0;
var StyleCostsheetMaterial_Records = 0;
var StyleCostsheetMaterial_CSType = 0;
var StyleCostsheetMaterial_ScreenType = 0;

var StyleCostsheetMaterial_ListIndex = -1;
var StyleCostsheetMaterial_OptionID = '';
var StyleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var StyleCostsheetMaterial_Mode = 0;
var StyleCostsheetMaterial_CalFormulaCount = 0;
var StyleCostsheetMaterial_StyleHasColor = 0;
var StyleCostsheetMaterial_StyleHasSize = 0;
var StyleCostsheetMaterial_PackMatCount = 3;
var StyleCostsheetMaterial_BaseMatID = '';

function StyleCostsheetMaterial_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, sBaseMatID) {

    var sVal;

    StyleCostsheetMaterial_Mode = iMode;
    StyleCostsheetMaterial_ScreenType = iScreenType;
    StyleCostsheetMaterial_CSType = iCsType;
    StyleCostsheetMaterial_OptionID = sOptionID;
    StyleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    StyleCostsheetMaterial_StyleHasColor = getInteger(GetValueByID('hdHasColor'));
    StyleCostsheetMaterial_StyleHasSize = getInteger(GetValueByID('hdHasSize'));

    tblStyleCostsheetMaterial = GetObjectByID('StyleCostsheetMaterial_Table');

    StyleCostsheetMaterial_BaseMatID = sBaseMatID;

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr.|<input type='checkBox' name='chkStyleCostsheetMaterial_SelectAll' id='chkStyleCostsheetMaterial_SelectAll' onclick='StyleCostsheetMaterial_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Code|Particulars|Rate|Calculation|Weight(Kg.)|Consumption|Value";

    StyleCostsheetMaterial_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function StyleCostsheetMaterial_SetIndex(iNewIndex) {
    if (iNewIndex >= StyleCostsheetMaterial_Records) return;
    if (iNewIndex == StyleCostsheetMaterial_ListIndex) return;
    StyleCostsheetMaterial_ListIndex = iNewIndex;
    jsTableSelectRow(tblStyleCostsheetMaterial, iNewIndex, StyleCostsheetMaterial_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StyleCostsheetMaterial_putHeading(sHeading) {
    if (tblStyleCostsheetMaterial == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblStyleCostsheetMaterial.rows[0];
    if (objRow == undefined) {
        objRow = tblStyleCostsheetMaterial.insertRow(StyleCostsheetMaterial_Records);
        StyleCostsheetMaterial_Records++;
    }
    StyleCostsheetMaterial_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    StyleCostsheetMaterial_Cols = aCells.length;

    for (i = 0; i < StyleCostsheetMaterial_Cols; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        if (i == 5)
            objCell.setAttribute("id", "tdCalFormula_" + StyleCostsheetMaterial_CSType + "_" + 0);

        iWidth = ((i == 3) ? "70%" : "5%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function StyleCostsheetMaterial_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblStyleCostsheetMaterial == null) return;

    var i, iRow, iVal, sVal, bVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, sVal1, sVal2, sDspStyle, aRow, iColorCount = 0, iSizeCount = 0;

    iRow = StyleCostsheetMaterial_Records;
    objRow = tblStyleCostsheetMaterial.insertRow(iRow);
    StyleCostsheetMaterial_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - StyleCostsheetMaterial_Heading_Rows);
    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    if (getInteger(sCalFormulaID) > 0) StyleCostsheetMaterial_CalFormulaCount += 1;

    aRow = sColorSizeDetails.split(')FLD(');
    sColorSizeDetails = allTrim(aRow[0]);
    if (StyleCostsheetMaterial_StyleHasColor > 0 && aRow.length > 2) iColorCount = getInteger(aRow[1]);
    if (StyleCostsheetMaterial_StyleHasSize > 0 && aRow.length > 2) iSizeCount = getInteger(aRow[2]);
    if (getInteger(sItemTypeID) == 71 && StyleCostsheetMaterial_PackMatCount > 0) { StyleCostsheetMaterial_PackMatCount--; }

    for (i = 0; i < StyleCostsheetMaterial_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - StyleCostsheetMaterial_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentDescr_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                    + "<input type='hidden' name='hdComponentID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                    + "<input type='hidden' name='hdRowID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdRowID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdComponentFormula_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentFormula_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                    + "<input type='hidden' name='hdComponentValueModified_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentValueModified_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                    + "<input type='hidden' name='hdIsColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdIsColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iIsColor + "' />"
                    + "<input type='hidden' name='hdIsSize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdIsSize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iIsSize + "' />"
                    + "<input type='hidden' name='hdColorID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sColorID + "' />"
                    + "<input type='hidden' name='hdItemTypeID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdItemTypeID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sItemTypeID + "' />"
                    + "<input type='hidden' name='hdItemNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdItemNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sItemNo + "' />"
                    + "<input type='hidden' name='hdCategoryID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCategoryID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCategoryID + "' />"
                    + "<input type='hidden' name='hdCategoryDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCategoryDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCategoryDs + "' />"
                    + "<input type='hidden' name='hdUnitID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdUnitID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sUnitID + "' />"
                    + "<input type='hidden' name='hdUnitDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdUnitDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sUnitDs + "' />"
                    + "<input type='hidden' name='hdCalFormulaID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCalFormulaID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCalFormulaID + "' />"
                    + "<input type='hidden' name='hdCalFormulaDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCalFormulaDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCalFormulaDs + "' />"
                    + "<input type='hidden' name='hdSeqNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdSeqNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iSeqNo + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_ColorCount_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_ColorCount_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iColorCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_SizeCount_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_SizeCount_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iSizeCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sColorSizeDetails + "' />";
                break;

            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='chkInclude_" + StyleCostsheetMaterial_CSType + "_" + iRow + "'" + ((StyleCostsheetMaterial_Mode < 1 || StyleCostsheetMaterial_BaseMatID == sCompID) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='StyleCostsheetMaterial_CalcCSMaterialCost()') />";
                break;

            case 2: 			// Code & Pack Type
                sHTML = "<a id='ancItemNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='ancItemNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + StyleCostsheetMaterial_CSType + "_" + iRow + "','',true) class='questext'>" + sItemNo + "</a>&nbsp;";
                break;

            case 3: 			     // Particulars
                str = "<a id='ancComponentDescr_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' href=javascript:jsCallMasterForm('MATERIALENT','" + sItemTypeID + "','" + sCategoryID + "','" + sCompID + "') "
			                        + " class='questions'>" + sCompDescr + "</a>&nbsp;";

                sHelpAnchor = "javascript:jsOpenHelp('252','txtColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "','hdColorID_" + StyleCostsheetMaterial_CSType + "_" + iRow + "','','',-1,6)";

                // AddOnInfo
                str += "<div id='divAddOnInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "'>";
                str += "<input type='text' id='txtAddOnInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtAddOnInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((StyleCostsheetMaterial_Mode == 0) ? " readonly " : "") + " "
                                    + " value='" + sAddOnInfo + "' style='width:99%; background-color: transparent' />";
                str += "</div>";

                // Applicability
                bVal = (StyleCostsheetMaterial_IsBOMColorSizeApplicability > 0 && StyleCostsheetMaterial_StyleHasColor + StyleCostsheetMaterial_StyleHasSize > 0);

                str += "<div id='divMaterialApplicability_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' style='" + (bVal ? "" : "display:none;") + "' >";
                if (false) {
                    str += "<input type='checkbox' id='chkIsApplicabilityPort_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilityPort_" + StyleCostsheetMaterial_CSType + "_" + iRow + "'" + ((StyleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 4) ? " checked " : "") + " value='1'  />";
                    str += "&nbsp;<a id='ancIsApplicabilityPort_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilityPort_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " href=javascript:SetCheckBoxByID('chkIsApplicabilityPort_" + StyleCostsheetMaterial_CSType + "_" + iRow + "','',true) class='questext'>Port wise</a>&nbsp;&nbsp;&nbsp;";
                }

                if (StyleCostsheetMaterial_StyleHasColor > 0) {
                    str += "<input type='checkbox' id='chkIsApplicabilityColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilityColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "'" + ((StyleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 1) ? " checked " : "") + " value='1' onchange=javascript:StyleCostsheetMaterial_SetHelpImage(" + iRow + ",'') />";
                    str += "&nbsp;<a id='ancIsApplicabilityColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilityColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " href=javascript:StyleCostsheetMaterial_SetHelpImage(" + iRow + ",'chkIsApplicabilityColor') class='questext'>Color wise</a>";

                    bVal = (iColorCount > 0 && ((iNumVal3 & 1) != 1)) || (iColorCount < 1 && ((iNumVal3 & 1) == 1));
                    str += "&nbsp;<span id='spnIsApplicabilityColorInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='spnIsApplicabilityColorInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " style='display:" + ((bVal || iColorCount > 0) ? "" : "none") + ";' class='questext2'>"
                        + "<span class='" + (bVal ? "red" : "") + " " + ((iColorCount > 0) ? "Bold" : "") + "'>(" + iColorCount + ")</span></span>";
                    str += "&nbsp;&nbsp;";
                }

                if (StyleCostsheetMaterial_StyleHasSize > 0) {
                    str += "<input type='checkbox' id='chkIsApplicabilitySize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilitySize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "'" + ((StyleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 2) ? " checked " : "") + " value='1' onchange=javascript:StyleCostsheetMaterial_SetHelpImage(" + iRow + ",'')  />";
                    str += "&nbsp;<a id='ancIsApplicabilitySize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilitySize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " href=javascript:StyleCostsheetMaterial_SetHelpImage(" + iRow + ",'chkIsApplicabilitySize') class='questext'>Size wise</a>";

                    bVal = (iSizeCount > 0 && ((iNumVal3 & 2) != 2)) || (iSizeCount < 1 && ((iNumVal3 & 2) == 2));
                    str += "&nbsp;<span id='spnIsApplicabilitySizeInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='spnIsApplicabilitySizeInfo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " style='display:" + ((bVal || iSizeCount > 0) ? "" : "none") + ";' class='questext2'>"
                        + "<span class='" + (bVal ? "red" : "") + " " + ((iSizeCount > 0) ? "Bold" : "") + "'>(" + iSizeCount + ")</span></span>";
                    str += "&nbsp;&nbsp;";
                }

                if (StyleCostsheetMaterial_StyleHasColor + StyleCostsheetMaterial_StyleHasSize > 0) {
                    str += "&nbsp;<img name='imgIsApplicabilityBreakUp_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='imgIsApplicabilityBreakUp_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + "style='cursor:pointer;  display:" + ((iNumVal3 & 1) || (iNumVal3 & 2) ? "" : "none") + "'"
                        + " onclick=javascript:StyleCostsheetMaterial_OpenColorApplicablity(" + iRow + ",'" + sRowID + "'," + getInteger(iIsColor) + ") src='" + jRootPath + "/sysImages/icon_toolbox.gif' />";
                }
                str += "<input type='button' name='btnColorSizeDtl_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='btnColorSizeDtl_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " onclick='StyleCostsheetMaterial_ShowColorApplicablityLabel(" + iRow + ")' style='width:0px;height:0px;visibility:hidden' />";
                str += "</div>";

                // Color
                bVal = (getInteger(iIsColor) > 0);
                if ((StyleCostsheetMaterial_IsBOMColorSizeApplicability > 0) && (iNumVal3 & 1)) bVal = false;
                 str += "<div id='divColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' " + (bVal ? "" : "style='display: none;'") + ">";
                str += "<span class='questext2'>Color:&nbsp;</span>";
                str += "<input type='text' id='txtColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtColor_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((StyleCostsheetMaterial_Mode == 0) ? " readonly " : " onchange='StyleCostsheetMaterial_StyleCostsheetColorFed(" + (iRow) + ")' ") + " "
                                    + " value='" + sColorDs + "' style='width:80px; background-color: transparent' />";
                if (StyleCostsheetMaterial_Mode > 0) {
                    str += "&nbsp;<img name='imgStyleCostsheetColorHelp_" + iRow + "' id='imgStyleCostsheetColorHelp_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (StyleCostsheetMaterial_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                        + " " + ((StyleCostsheetMaterial_Mode > 0) ? true : false) + ", 'imgStyleCostsheetColorHelp_" + iRow + "', 'imgStyleCostsheetColorHelp_" + iRow + "', ##SHOW##)";

                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                }
                str += "</div>";

                // Size
                str += "<div id='divSize_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' " + ((getInteger(iIsSize) > 0) ? "" : "style='display: none;'") + ">";
                str += "<span class='questext2'>Width:&nbsp;</span>";
                str += "<input type='text' name='txtMaterialWidth_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtMaterialWidth_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                        		+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onblur='checkNumeric(this,0)' " : " readonly ") + " "
                        		+ " value='" + sMaterialWidth + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:50px; background-color: transparent; text-align: right' />";
                str += "</div>";

                if (getInteger(sItemTypeID) == 71) {
                    str += "<div>"
                    str += jsBuildComboString("cboPackType_" + StyleCostsheetMaterial_CSType + "_" + iRow, "Add On~0|Inner~1|Master~2",
                                ((iPackType < 0) ? StyleCostsheetMaterial_PackMatCount : iPackType), StyleCostsheetMaterial_Mode, '100px', true, "background-color: transparent");
                    str += "</div>"
                }
                sHTML = str;
                break;

            case 4: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtRate_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + sRate + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;

            case 5: 			// Calculation
                objCell.setAttribute("id", "tdCalFormula_" + StyleCostsheetMaterial_CSType + "_" + iRow);
                sHTML = ""; sVal1 = ""; sVal2 = "";
                sHTML += "<table>";
                sVal = ((getInteger(sCalFormulaID) % 2) > 0 ? "''&nbsp;&nbsp;&nbsp;" : "cm");

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>L:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaL + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitL_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 10) ? "" : "none");
                sHTML += "<tr id='trCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>W:</td>"
                    + "<td width='98%'>"
                    + " <input type='text' id='txtCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaW + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitW_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 20) ? "" : "none");
                sHTML += "<tr id='trCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>H:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaH + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitH_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>No:</td>"
                    + "<td width='1%'>"
                    + " <input type='text' id='txtCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaNo + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align:right' />"
                    + "</td>"
                    + "<td width='1%' align='left'>&nbsp;</td></tr>";
                sHTML += "</table>";
                break;

            case 6:             // Weight
                sHTML = "<input type='text' name='txtWeight_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtWeight_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_OnChangeWeight(" + (iRow) + ")' " : " readonly ") + " "
        			+ " value='" + sWeight + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;

            case 7: 			// Consumption
                sHTML = "<span id='ancUnitDs_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' class='questext2'>" + ((getInteger(sCalFormulaID) > 0) ? sCalFormulaDs : sUnitDs) + "&nbsp;</span>";
                sHTML += "<input type='text' name='txtBaseConsumption_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtBaseConsumption_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + dBaseConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
                sHTML += "<br /><span class='questext2'>&nbsp;Wastage:&nbsp;</span>";
                sHTML += "<input type='text' name='txtWastePage_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtWastePage_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + dWastePage + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:54px; background-Color: transparent; text-align: right' />&nbsp;%&nbsp;";

                sHTML += "<br /><span class='questext2'>&nbsp;Net:&nbsp;</span>";
                sHTML += "<input type='text' name='txtConsumption_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtConsumption_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " readonly value='" + sConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
                // + " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " 
                break;

            case 8: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtComponentValue_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((StyleCostsheetMaterial_Mode > 0) ? " onchange='StyleCostsheetMaterial_CalcMaterialComponentValue(" + iRow + ",false)' " : " readonly ") + " "
        			+ " value='" + sComponentValue + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-color: transparent; text-align: right' />"
                    + "<br/><input type='text' name='txtComponentPer_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' id='txtComponentPer_" + StyleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " readonly value='" + sComponentPer + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:30px; background-color: transparent; text-align: right' />%";
                break;

            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 3) ? "70%" : "5%");
        sAlign = ((i == 0 || i == 5) ? "center" : ((i >= 6) ? "right" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "StyleCostsheetMaterial_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkStyleCostsheetMaterial_SelectAll', 'chk', 'visibility', (StyleCostsheetMaterial_Mode > 0 && StyleCostsheetMaterial_Records > StyleCostsheetMaterial_Heading_Rows + 1 ? "visible" : "hidden"));
    SetArrayAttributeByID('tdCalFormula_' + StyleCostsheetMaterial_CSType, 'html', 'display', (StyleCostsheetMaterial_CalFormulaCount > 0 ? "" : "none"), StyleCostsheetMaterial_Records);
    StyleCostsheetMaterial_CalcCSMaterialCost();
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function StyleCostsheetMaterial_UpdateStyleCostsheetMaterial() {
    var jRow = -1, str, arrIDs, strIDs, jBaseMaterialIdx = -1, sComponentValue, iCalFormula, sVal, sUnit;
    jComponentID = allTrim(GetValueByID('hdBMatID'));
    if (IsBlank(jComponentID)) return;

    // --- Get First Base Material Index -----------------------------
    for (i = StyleCostsheetMaterial_Heading_Rows; i < StyleCostsheetMaterial_Records; i++) {
        if (getNumeric(GetValueByID('hdItemTypeID_' + StyleCostsheetMaterial_CSType + '_' + i)) == 2)
        { jRow = i; break; }
    }
    // ---------------------------------------------------------------

    // --- If No Base Material ---------------------------------------
    if (jRow < StyleCostsheetMaterial_Heading_Rows) {
        jRow = StyleCostsheetMaterial_Records;
        StyleCostsheetMaterial_addItem('', jRow, '', 0, 0, '', '', 0, 0, '', '', '02', '', '', '', '', '', '', '', '', '', '', -1, '', '', 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0.000);
    }
    //---------------------------------------------------------------

    // --- If Already Loaded ----------------------------------------
    if (allTrim(GetValueByID('hdComponentID_' + StyleCostsheetMaterial_CSType + '_' + jRow)) == allTrim(jComponentID))
        return;
    //---------------------------------------------------------------

    // --- Get First Base Material Index -----------------------------
    if (AjaxObj == null) return;
    str = AjaxObj.GetSelectedMaterialString(jComponentID).value;
    if (str == null) return;
    arrIDs = str.split("|");
    if (arrIDs.length < 26) return;
    //StyleCostsheetMaterial_SetIndex(jRow);
    //SetValueByID('chkInclude_' + StyleCostsheetMaterial_CSType + '_' + jRow, 'chk', true);
    SetValueByID('txtRate_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[1]);
    SetValueByID('ancComponentDescr_' + StyleCostsheetMaterial_CSType + '_' + jRow, 'html', arrIDs[7]);
    SetValueByID('hdComponentDescr_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[7]);
    SetValueByID('hdComponentID_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[6]);
    SetValueByID('hdIsColor_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[12]);
    SetValueByID('hdIsSize_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[13]);
    SetValueByID('hdItemTypeID_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[8]);
    SetValueByID('ancItemNo_' + StyleCostsheetMaterial_CSType + '_' + jRow, 'html', arrIDs[9]);
    SetValueByID('hdItemNo_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[9]);
    SetValueByID('hdCategoryID_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[10]);
    SetValueByID('hdCategoryDs_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[11]);
    SetValueByID('hdUnitID_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[17]);
    SetValueByID('hdUnitDs_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[18]);

    iCalFormula = getInteger(arrIDs[19]);
    SetValueByID('hdCalFormulaID_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', iCalFormula);
    SetValueByID('hdCalFormulaDs_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[20]);

    sUnit = "";
    if (iCalFormula > 0) sUnit = ((iCalFormula % 2) > 0 ? "''&nbsp;&nbsp;&nbsp;" : "cm");

    SetAttributeByID("trCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 0) ? "" : "none"));
    SetAttributeByID("trCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 10) ? "" : "none"));
    SetAttributeByID("trCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 20) ? "" : "none"));
    SetAttributeByID("trCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 0) ? "" : "none"));


    SetValueByID("txtCalFormulaL_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaW_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaH_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaNo_" + StyleCostsheetMaterial_CSType + "_" + jRow, "", 0);

    SetValueByID("tdCalFormulaUnitL_" + StyleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);
    SetValueByID("tdCalFormulaUnitW_" + StyleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);
    SetValueByID("tdCalFormulaUnitH_" + StyleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);

    if (iCalFormula > 0) { StyleCostsheetMaterial_CalFormulaCount += 1; }
    else { StyleCostsheetMaterial_CalFormulaCount -= 1; }


    SetValueByID('ancUnitDs_' + StyleCostsheetMaterial_CSType + '_' + jRow, 'html', ((iCalFormula > 0) ? arrIDs[20] : arrIDs[18]));
    SetAttributeByID('divColor_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', 'display', ((getInteger(arrIDs[12]) > 0) ? "" : "none"));
    SetAttributeByID('divSize_' + StyleCostsheetMaterial_CSType + '_' + jRow, '', 'display', ((getInteger(arrIDs[13]) > 0) ? "" : "none"));
    StyleCostsheetMaterial_CalcMaterialComponentValue(jRow, 1);
    // ---------------------------------------------------------------
    // StyleCostsheetMaterial_CalcCSMaterialCost();
    SetArrayAttributeByID('tdCalFormula_' + StyleCostsheetMaterial_CSType, 'html', 'display', (StyleCostsheetMaterial_CalFormulaCount > 0 ? "" : "none"), StyleCostsheetMaterial_Records);

}

function StyleCostsheetMaterial_HelpSelected(jCSID) {
    var i, oTxt, sKeyRow, sOneRow, jComponentID, jComponentDs, arrIDs, strIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdStyleCostSheet_AddRowDs_0');
    strIDs = GetValueByID('hdStyleCostSheet_AddRowID');
    SetValueByID('hdStyleCostSheet_AddRowDs_0', '', ''); SetValueByID('hdStyleCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    if (AjaxObj == null) return;
    str = AjaxObj.GetSelectedMaterialString(jComponentID).value;
    arrIDs = str.split("|");
    if (arrIDs.length < 26) return;

    sKeyRow = jComponentID;
    sKeyRow += "|" + arrIDs[14];
    sKeyRow += "|";
    sKeyRow += "|" + getNumeric(arrIDs[21]);
    sKeyRow += "|" + getNumeric(arrIDs[22]);
    sKeyRow += "|" + getNumeric(arrIDs[23]);

    // --- Check If Duplicate --------------
    for (i = StyleCostsheetMaterial_Heading_Rows; i < StyleCostsheetMaterial_Records; i++) {
        // Validate Duplicacy
        sOneRow = GetValueByID('hdComponentID_' + StyleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + GetValueByID('hdColorID_' + StyleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + GetValueByID('txtAddOnInfo_' + StyleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaL_' + StyleCostsheetMaterial_CSType + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaW_' + StyleCostsheetMaterial_CSType + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaH_' + StyleCostsheetMaterial_CSType + '_' + i));

        // Validate Duplicacy
        if (allTrim(sKeyRow) == allTrim(sOneRow)) {
            StyleCostsheetMaterial_SetIndex(i);
            SetValueByID('chkInclude_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk', true);
            return;
        }

        // Validate Duplicacy
        //        if (GetValueByID('hdComponentID_' + StyleCostsheetMaterial_CSType + '_' + i) == jComponentID) {
        //            StyleCostsheetMaterial_SetIndex(i);
        //            SetValueByID('chkInclude_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk', true);
        //            return;
        //        }
    }
    // --- Insert Row ----------------------
    StyleCostsheetMaterial_addItem('', StyleCostsheetMaterial_Records - 1, arrIDs[1], arrIDs[2], 0, arrIDs[2], arrIDs[3], arrIDs[4], arrIDs[5], arrIDs[6], arrIDs[7], arrIDs[8],
        arrIDs[9], arrIDs[10], arrIDs[11], arrIDs[12], arrIDs[13], arrIDs[14], arrIDs[15], arrIDs[16], arrIDs[17], arrIDs[18], 
        -1, arrIDs[19], arrIDs[20], arrIDs[21], arrIDs[22], arrIDs[23], arrIDs[24], arrIDs[25], '', 0, 0, 0, '', '0.000');

    SetAttributeByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + (StyleCostsheetMaterial_Records - 1), '', 'select', '');

    // --- Set Base Mateiral ---------------
    // alert(arrIDs[8] + '\n' + arrIDs[7] + '\n' + arrIDs[10] + '\n' + jComponentID);
    if (IsBlank(GetValueByID('hdBMatID')) && getNumeric(arrIDs[8]) == 2) {
        SetValueByID('hdBMat', '', allTrim(arrIDs[7]));
        SetValueByID('hdBMatID', '', allTrim(jComponentID));
        SetValueByID('hdTnaTemp', '', allTrim(arrIDs[10]));
    }

    // --- Focus on New Row ----------------
    StyleCostsheetMaterial_SetIndex(StyleCostsheetMaterial_Records - 1);
    if (windHelp != null) windHelp.focus();

}

function StyleCostsheetMaterial_OnChangeWeight(iIndex) {
    var sWeight = getNumeric(GetValueByID('txtWeight_' + StyleCostsheetMaterial_CSType + '_' + iIndex));
    SetValueByID('txtWeight_' + StyleCostsheetMaterial_CSType + '_' + iIndex, '', roundfloat(sWeight, 3));    
}

function StyleCostsheetMaterial_ShowColorApplicablityLabel(jIdx) {
    var sVal, sCaption = '', iApplicability = 0, iColorCount = 0, iSizeCount = 0, iTotalSizes = 0;

    if (StyleCostsheetMaterial_StyleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 1;
    if (StyleCostsheetMaterial_StyleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 2;

    
    if (StyleCostsheetMaterial_StyleHasColor > 0) iColorCount = getInteger(GetValueByID('hdColorSizeDetails_ColorCount_' + StyleCostsheetMaterial_CSType + '_' + jIdx));
    if (StyleCostsheetMaterial_StyleHasSize > 0) iSizeCount = getInteger(GetValueByID('hdColorSizeDetails_SizeCount_' + StyleCostsheetMaterial_CSType + '_' + jIdx));

    // Color
    bVal = (iColorCount > 0 && ((iApplicability & 1) != 1)) || (iColorCount < 1 && ((iApplicability & 1) == 1));
    sVal = "<span class='" + (bVal ? "red" : "") + " " + ((iColorCount > 0) ? "Bold" : "") + "'>(" + iColorCount + ")</span>";
    SetValueByID('spnIsApplicabilityColorInfo_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'html', sVal);
    SetAttributeByID('spnIsApplicabilityColorInfo_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((bVal || iColorCount > 0) ? '' : 'none'));

    // Size
    bVal = (iSizeCount > 0 && ((iApplicability & 2) != 2)) || (iSizeCount < 1 && ((iApplicability & 2) == 2));
    sVal = "<span class='" + (bVal ? "red" : "") + " " + ((iSizeCount > 0) ? "Bold" : "") + "'>(" + iSizeCount + ")</span>";
    SetValueByID('spnIsApplicabilitySizeInfo_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'html', sVal);
    SetAttributeByID('spnIsApplicabilitySizeInfo_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((bVal || iSizeCount > 0) ? '' : 'none'));

 
//    if (StyleCostsheetMaterial_StyleHasSize > 0) {
//        sVal = GetValueByID('hdStyleSizeList');
//        aRow = sVal.split('|');
//        iTotalSizes = aRow.length;
//    }

}

function StyleCostsheetMaterial_SetHelpImage(jIdx, sChk) {
    if (StyleCostsheetMaterial_IsBOMColorSizeApplicability < 1 || (StyleCostsheetMaterial_StyleHasColor + StyleCostsheetMaterial_StyleHasSize) < 1) return;
    if (!IsBlank(sChk)) SetCheckBoxByID(sChk + "_" + StyleCostsheetMaterial_CSType + '_' + jIdx, "", true);

    var iVal = 0, iIsColor = 0;
    iIsColor = getInteger(GetValueByID('hdIsColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx));

    iVal = 0;
    if (StyleCostsheetMaterial_StyleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iVal |= 1;
    if (StyleCostsheetMaterial_StyleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iVal |= 2;

    SetAttributeByID('imgIsApplicabilityBreakUp_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((iVal == 0) ? 'none' : ''));
    SetAttributeByID('divColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', (((iVal & 1) || (iIsColor < 1)) ? 'none' : ''));

    StyleCostsheetMaterial_ShowColorApplicablityLabel(jIdx);
}

function StyleCostsheetMaterial_OpenColorApplicablity(jIdx, sCSRowID, iMaterialHasColor) {
    if (StyleCostsheetMaterial_IsBOMColorSizeApplicability < 1 || (StyleCostsheetMaterial_StyleHasColor + StyleCostsheetMaterial_StyleHasSize) < 1) return;
    var sVal = '', sCaption = '', iApplicability = 0;

    if (StyleCostsheetMaterial_StyleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 1;
    if (StyleCostsheetMaterial_StyleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + StyleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 2;

    if (iApplicability & 1) 
        if(ColorMatrix_BuildListOfSelectedColors) ColorMatrix_BuildListOfSelectedColors();

    sVal = '' + jRootPath + '/Master/ItemMaster/ItemCostsheetMaterialApplicability.aspx?OptionID=' + StyleCostsheetMaterial_OptionID + '&CSRowID=' + sCSRowID + ''
        + '&rowIndex=' + jIdx + '&ColorSizeApplicability=' + iApplicability + ''
        + '&MaterialHasColor=' + iMaterialHasColor + '&intMode=' + StyleCostsheetMaterial_Mode;
    sCaption = "Material Applicability for" + ((iApplicability & 1) ? " Color(s)" : "")
        + ((iApplicability & 3) == 3 ? " and" : "") + ((iApplicability & 2) ? " Size(s)" : "");
    jsC1Window_Show(sVal, sCaption, 1, false, false, 500, 400);
}

function StyleCostsheetMaterial_StyleCostsheetColorFed(jIdx) {

    objID = GetObjectByID('hdColorID_' + StyleCostsheetMaterial_CSType + '_' + jIdx);
    objDs = GetObjectByID('txtColor_' + StyleCostsheetMaterial_CSType + '_' + jIdx);

    var jColorString = '';
    if (AjaxObj == null) return;

    jColorString = AjaxObj.GetColorID(objDs.value, "").value;
    arrColor = jColorString.split('|!|');
    if (arrColor.length > 1) {
        if (!IsBlank(arrColor[1])) objDs.value = arrColor[0];
        objID.value = arrColor[1];
        objDs.style.color = (IsBlank(arrColor[1]) ? 'red' : '');
    }
}
function StyleCostsheetMaterial_CalcCSMaterialCost() {
    var iCS, jTotalCost = 0;
    for (i = StyleCostsheetMaterial_Heading_Rows; i < StyleCostsheetMaterial_Records; i++) {
        if (GetValueByID('chkInclude_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk')) {
            jTotalCost += getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + i));
        }

        SetValueByID('txtCSCost1', '', jTotalCost);
        SetAttributeByID('txtCSCost1', '', 'readOnly', jTotalCost > 0);

    }
    CalcStyleCSCost(1);
}

function StyleCostsheetMaterial_CalFormulaChange(jIdx) {
    var iCalFormulaID, iTotal, iDivBy, iCalBase, iCalL, iCalW, iCalH, iCalNo, sBaseConsumption, sCalID, sCalL, sCalW, sCalH, sCalNo;

    sBaseConsumption = 'txtBaseConsumption_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sCalID = 'hdCalFormulaID_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sCalL = 'txtCalFormulaL_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sCalW = 'txtCalFormulaW_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sCalH = 'txtCalFormulaH_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sCalNo = 'txtCalFormulaNo_' + StyleCostsheetMaterial_CSType + '_' + jIdx;

    iCalFormulaID = getInteger(GetValueByID(sCalID));
    if (iCalFormulaID < 1) return;

    iCalL = getNumeric(GetValueByID(sCalL));
    iCalW = getNumeric(GetValueByID(sCalW));
    iCalH = getNumeric(GetValueByID(sCalH));
    iCalNo = getNumeric(GetValueByID(sCalNo));
    if (iCalNo < 1) { iCalNo = 1; }

    SetValueByID(sCalL, '', iCalL);
    SetValueByID(sCalW, '', iCalW);
    SetValueByID(sCalH, '', iCalH);
    SetValueByID(sCalNo, '', iCalNo);

    iCalBase = ((iCalFormulaID % 2) > 0 ? 12 : 100);
    iDivBy = 1;
    if (iCalFormulaID > 40) {
        iCalBase = ((iCalFormulaID > 45) ? 2.54 : 1);
        iTotal = ((((iCalL / iCalBase) + (iCalW / iCalBase)) * 2) + 1.5) * ((iCalH / iCalBase) + (iCalW / iCalBase));
        iDivBy = 2400;
    }
    else if (iCalFormulaID > 30) {
        iTotal = 2 * ((iCalL * iCalW) + (iCalW * iCalH) + (iCalH * iCalL));
        iDivBy = iCalBase * iCalBase;
    }
    else {
        iTotal = iCalL; iDivBy = iCalBase;
        if (iCalFormulaID > 10) {
            iTotal *= iCalW;
            iDivBy *= iCalBase;

            if (iCalFormulaID > 20) {
                iTotal *= iCalH;
                iDivBy *= iCalBase;
            }
        }
    }

    iTotal *= iCalNo;
    iTotal = roundfloat(iTotal / iDivBy, 4);

    SetValueByID(sBaseConsumption, '', iTotal);
    StyleCostsheetMaterial_CalcMaterialComponentValue(jIdx, true);
}

function StyleCostsheetMaterial_CalcMaterialComponentValue(jIdx, jForce) {
    var jComponentValue = 0, dRate, dBaseConsumption, dWastePage, dConsumption;
    var sRate, sBaseConsumption, sWastePage, sConsumption;

    sRate = 'txtRate_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sBaseConsumption = 'txtBaseConsumption_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sWastePage = 'txtWastePage_' + StyleCostsheetMaterial_CSType + '_' + jIdx;
    sConsumption = 'txtConsumption_' + StyleCostsheetMaterial_CSType + '_' + jIdx;

    dRate = getNumeric(GetValueByID(sRate));
    SetValueByID(sRate, '', dRate);

    dBaseConsumption = getNumeric(GetValueByID(sBaseConsumption));
    SetValueByID(sBaseConsumption, '', dBaseConsumption);

    dWastePage = getPercentage(GetValueByID(sWastePage))
    SetValueByID(sWastePage, '', dWastePage);

    // SetValueByID(sConsumption, '', getNumeric(GetValueByID(sConsumption)));
    dConsumption = roundfloat(dBaseConsumption * (100 + dWastePage) / 100, 4);
    SetValueByID(sConsumption, '', dConsumption);

    jComponentValue = roundfloat(dConsumption * dRate, 2);

    if (jForce) {
        SetValueByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', jComponentValue);
        SetValueByID('hdComponentValueModified_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 0);
    }
    else {
        SetValueByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + jIdx)));
        SetValueByID('hdComponentValueModified_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '',
                    ((getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + jIdx)) == jComponentValue) ? 0 : 1));
    }

    SetAttributeByID('txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + jIdx, '', 'fontWeight',
            (getNumeric(GetValueByID('hdComponentValueModified_' + StyleCostsheetMaterial_CSType + '_' + jIdx)) > 0 ? "Bold" : ""));

    StyleCostsheetMaterial_CalcCSMaterialCost();
}

function StyleCostsheetMaterial_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + StyleCostsheetMaterial_CSType, 'chk', IsChecked, StyleCostsheetMaterial_Records, true);
    StyleCostsheetMaterial_CalcCSMaterialCost();
}


// ================================================================================================

// ========================== Save ================================================================
function StyleCostsheetMaterial_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|', sMsg = '', iNumVal3 = 0, sVal, iColorCount = 0, iSizeCount = 0;
    var sSel, sComponentID, sComponentDescr, sAddOnInfo, sCSRowID, sRate, sBaseConsumption, sWastePage, sConsumption, sComponentValue, sComponentValueModified, sComponentFormula, sWeight;
    var sItemTypeID, sItemNo, sCategoryID, sCategoryDs, sIsColor, sIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, sIsIncluded, sNumVal1, 
        sCalFormulaID, sCalFormulaL, sCalFormulaW, sCalFormulaH, sCalFormulaNo, sColorSizeDetails, sPackType;

    for (i = StyleCostsheetMaterial_Heading_Rows; i < StyleCostsheetMaterial_Records; i++) {

        sComponentID = 'hdComponentID_' + StyleCostsheetMaterial_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sRate = 'txtRate_' + StyleCostsheetMaterial_CSType + '_' + i;
        sBaseConsumption = 'txtBaseConsumption_' + StyleCostsheetMaterial_CSType + '_' + i;
        sWastePage = 'txtWastePage_' + StyleCostsheetMaterial_CSType + '_' + i;
        sConsumption = 'txtConsumption_' + StyleCostsheetMaterial_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + StyleCostsheetMaterial_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + StyleCostsheetMaterial_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + StyleCostsheetMaterial_CSType + '_' + i;
        sItemTypeID = 'hdItemTypeID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sItemNo = 'hdItemNo_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCategoryID = 'hdCategoryID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCategoryDs = 'hdCategoryDs_' + StyleCostsheetMaterial_CSType + '_' + i;
        sIsColor = 'hdIsColor_' + StyleCostsheetMaterial_CSType + '_' + i;
        sIsSize = 'hdIsSize_' + StyleCostsheetMaterial_CSType + '_' + i;
        sColorID = 'hdColorID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sColorDs = 'txtColor_' + StyleCostsheetMaterial_CSType + '_' + i;
        sMaterialWidth = 'txtMaterialWidth_' + StyleCostsheetMaterial_CSType + '_' + i;
        sAddOnInfo = 'txtAddOnInfo_' + StyleCostsheetMaterial_CSType + '_' + i;
        sUnitID = 'hdUnitID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sUnitDs = 'hdUnitDs_' + StyleCostsheetMaterial_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + StyleCostsheetMaterial_CSType + '_' + i;
        sNumVal1 = 'txtNumVal1_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaID = 'hdCalFormulaID_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaDs = 'hdCalFormulaDs_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaL = 'txtCalFormulaL_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaW = 'txtCalFormulaW_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaH = 'txtCalFormulaH_' + StyleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaNo = 'txtCalFormulaNo_' + StyleCostsheetMaterial_CSType + '_' + i;
        sColorSizeDetails = 'hdColorSizeDetails_' + StyleCostsheetMaterial_CSType + '_' + i;
        sPackType = 'cboPackType_' + StyleCostsheetMaterial_CSType + '_' + i;
        sWeight = 'txtWeight_' + StyleCostsheetMaterial_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + GetValueByID(sColorID);
            oneRowStr += "|" + GetValueByID(sAddOnInfo);
            oneRowStr += "|" + getNumeric(GetValueByID(sCalFormulaL));
            oneRowStr += "|" + getNumeric(GetValueByID(sCalFormulaW));
            oneRowStr += "|" + getNumeric(GetValueByID(sCalFormulaH));
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                StyleCostsheetMaterial_SetIndex(i); 
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return '';
            }
            allRowStr += oneRowStr;
        }
        
        iNumVal3 = 0;
        if (GetValueByID('chkIsApplicabilityColor_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 1;
        if (GetValueByID('chkIsApplicabilitySize_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 2;
        if (GetValueByID('chkIsApplicabilityPort_' + StyleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 4;

        if (StyleCostsheetMaterial_StyleHasColor > 0) iColorCount = getInteger(GetValueByID('hdColorSizeDetails_ColorCount_' + StyleCostsheetMaterial_CSType + '_' + i));
        if (StyleCostsheetMaterial_StyleHasSize > 0) iSizeCount = getInteger(GetValueByID('hdColorSizeDetails_SizeCount_' + StyleCostsheetMaterial_CSType + '_' + i));

        sMsg = '';
        if (iColorCount > 0 && ((iNumVal3 & 1) != 1))
            sMsg += (!IsBlank(sMsg) ? '\n' : '') + 'Color(s) are selected, whereas the Material is NOT Color wise.';
        else if (iColorCount < 1 && ((iNumVal3 & 1) == 1))
            sMsg += (!IsBlank(sMsg) ? '\n' : '') + 'Color(s) are NOT selected, whereas the Material is Color wise.';

        if (iSizeCount > 0 && ((iNumVal3 & 2) != 2))
            sMsg += (!IsBlank(sMsg) ? '\n' : '') + 'Size(s) are selected, whereas the Material is NOT Size wise.';
        else if (iSizeCount < 1 && ((iNumVal3 & 2) == 2))
            sMsg += (!IsBlank(sMsg) ? '\n' : '') + 'Size(s) are NOT selected, whereas the Material is Size wise.';

        if (!IsBlank(sMsg))
        { StyleCostsheetMaterial_SetIndex(i);  alert(sMsg); _gsSomeError++;  return ''; }


        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + StyleCostsheetMaterial_CSType;  // Component Type
        str += jFldSep + (i + 1);    // SeqNo

        str += jFldSep;            // Rate
        str += GetValueByID(sRate);

        str += jFldSep;            // Consumption
        str += GetValueByID(sConsumption);

        str += jFldSep;            // ComponentValue
        str += GetValueByID(sComponentValue);

        str += jFldSep;            // ComponentValueModified
        str += GetValueByID(sComponentValueModified);

        str += jFldSep;            // ComponentFormula
        str += GetValueByID(sComponentFormula);

        str += jFldSep;            // ComponentID
        str += GetValueByID(sComponentID);

        str += jFldSep;            // ComponentDescr
        str += GetValueByID(sComponentDescr);

        str += jFldSep;            // ItemTypeID
        str += GetValueByID(sItemTypeID);

        str += jFldSep;            // ItemNo
        str += GetValueByID(sItemNo);

        str += jFldSep;            // CategoryID
        str += GetValueByID(sCategoryID);

        str += jFldSep;            // CategoryDs
        str += GetValueByID(sCategoryDs);

        str += jFldSep;            // IsColor
        str += GetValueByID(sIsColor);

        str += jFldSep;            // IsSize
        str += GetValueByID(sIsSize);

        str += jFldSep;            // ColorID
        str += GetValueByID(sColorID);

        str += jFldSep;            // ColorDs
        str += GetValueByID(sColorDs);

        str += jFldSep;            // MaterialWidth
        str += GetValueByID(sMaterialWidth);

        str += jFldSep;            // UnitID
        str += GetValueByID(sUnitID);

        str += jFldSep;            // UnitDs
        str += GetValueByID(sUnitDs);

        str += jFldSep;            // IsIncluded
        str += GetValueByID(sIsIncluded, 'nchk');

        str += jFldSep;            // AddOnInfo
        str += GetValueByID(sAddOnInfo);

        str += jFldSep;            // NumVal1
        str += GetValueByID(sNumVal1);

        str += jFldSep;            // Base Consumption
        str += GetValueByID(sBaseConsumption);

        str += jFldSep;            // Waste %age
        str += GetValueByID(sWastePage);

        str += jFldSep;            // CalFormulaID
        str += GetValueByID(sCalFormulaID);

        str += jFldSep;            // CalFormulaDs
        str += GetValueByID(sCalFormulaDs);

        str += jFldSep;            // CalFormulaL
        str += GetValueByID(sCalFormulaL);

        str += jFldSep;            // CalFormulaW
        str += GetValueByID(sCalFormulaW);

        str += jFldSep;            // CalFormulaH
        str += GetValueByID(sCalFormulaH);

        str += jFldSep;            // CalFormulaNo
        str += GetValueByID(sCalFormulaNo);

        str += jFldSep;            // numVal2
        str += 0;

        str += jFldSep;            // Is [Color] + [Size] wise
        str += iNumVal3;

        str += jFldSep;            // Color Size Details
        str += GetValueByID(sColorSizeDetails) + ')FLD(' + iColorCount + ')FLD(' + iSizeCount;

        str += jFldSep;            // Weight
        str += GetValueByID(sWeight);

        str += jFldSep;            // Weight
        str += GetValueByID(sPackType, 'vcbo');
    }

    return str;
}


// ================================================================================================
