// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleCostsheetMaterial = null;
var SampleCostsheetMaterial_Cols = 0;
var SampleCostsheetMaterial_Heading_Rows = 0;
var SampleCostsheetMaterial_Records = 0;
var SampleCostsheetMaterial_CSType = 0;
var SampleCostsheetMaterial_ScreenType = 0;

var SampleCostsheetMaterial_ListIndex = -1;
var SampleCostsheetMaterial_OptionID = '';
var SampleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var SampleCostsheetMaterial_Mode = 0;
var SampleCostsheetMaterial_CalFormulaCount = 0;
var SampleCostsheetMaterial_SampleHasColor = 0;
var SampleCostsheetMaterial_SampleHasSize = 0;
var SampleCostsheetMaterial_SamplePackCalculation = 0;
var SampleCostsheetMaterial_InnerItemTypeID = '';
var SampleCostsheetMaterial_MaterItemTypeID = '';
var SampleCostsheetMaterial_PackMatCount = 3;
var SampleCostsheetMaterial_pBaseMatID = '';

function SampleCostsheetMaterial_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, iPackCalculation, sPBaseMatID) {
    var sVal;
    SampleCostsheetMaterial_Mode = iMode;
    SampleCostsheetMaterial_ScreenType = iScreenType;
    SampleCostsheetMaterial_CSType = iCsType;
    SampleCostsheetMaterial_OptionID = sOptionID;
    SampleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    SampleCostsheetMaterial_SampleHasColor = getInteger(GetValueByID('hdHasColor'));
    SampleCostsheetMaterial_SampleHasSize = getInteger(GetValueByID('hdHasSize'));
    SampleCostsheetMaterial_SamplePackCalculation = iPackCalculation;
    tblSampleCostsheetMaterial = GetObjectByID('SampleCostsheetMaterial_Table');

    SampleCostsheetMaterial_pBaseMatID = sPBaseMatID;

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr.|<input type='checkBox' name='chkSampleCostsheetMaterial_SelectAll' id='chkSampleCostsheetMaterial_SelectAll' onclick='SampleCostsheetMaterial_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Code|Particulars|Rate|Calculation|Weight(Kg.)|Consumption|Value";

    SampleCostsheetMaterial_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SampleCostsheetMaterial_SetIndex(iNewIndex) {
    if (iNewIndex >= SampleCostsheetMaterial_Records) return;
    if (iNewIndex == SampleCostsheetMaterial_ListIndex) return;
    SampleCostsheetMaterial_ListIndex = iNewIndex;
    jsTableSelectRow(tblSampleCostsheetMaterial, iNewIndex, SampleCostsheetMaterial_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SampleCostsheetMaterial_putHeading(sHeading) {
    if (tblSampleCostsheetMaterial == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblSampleCostsheetMaterial.rows[0];
    if (objRow == undefined) {
        objRow = tblSampleCostsheetMaterial.insertRow(SampleCostsheetMaterial_Records);
        SampleCostsheetMaterial_Records++;
    }
    SampleCostsheetMaterial_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SampleCostsheetMaterial_Cols = aCells.length;

    for (i = 0; i < SampleCostsheetMaterial_Cols; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        if (i == 5)
            objCell.setAttribute("id", "tdCalFormula_" + SampleCostsheetMaterial_CSType + "_" + 0);

        iWidth = ((i == 3) ? "70%" : "5%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function SampleCostsheetMaterial_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblSampleCostsheetMaterial == null) return;

    var i, iRow, iVal, sVal, bVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, sVal1, sVal2, sDspStyle, aRow, iColorCount = 0, iSizeCount = 0, iSelectedPackType;

    iRow = SampleCostsheetMaterial_Records;
    objRow = tblSampleCostsheetMaterial.insertRow(iRow);
    SampleCostsheetMaterial_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SampleCostsheetMaterial_Heading_Rows);
    if (getInteger(sCalFormulaID) > 0) SampleCostsheetMaterial_CalFormulaCount += 1;

    aRow = sColorSizeDetails.split(')FLD(');
    sColorSizeDetails = allTrim(aRow[0]);
    if (SampleCostsheetMaterial_SampleHasColor > 0 && aRow.length > 2) iColorCount = getInteger(aRow[1]);
    if (SampleCostsheetMaterial_SampleHasSize > 0 && aRow.length > 2) iSizeCount = getInteger(aRow[2]);
    
    iSelectedPackType = -1;
    if (getInteger(sItemTypeID) == 71) {
        if (SampleCostsheetMaterial_PackMatCount > 0) SampleCostsheetMaterial_PackMatCount--;
        iSelectedPackType = ((iPackType < 0) ? SampleCostsheetMaterial_PackMatCount : iPackType);
    }
    
    for (i = 0; i < SampleCostsheetMaterial_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SampleCostsheetMaterial_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentDescr_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                    + "<input type='hidden' name='hdComponentID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                    + "<input type='hidden' name='hdRowID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdRowID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdComponentFormula_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentFormula_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                    + "<input type='hidden' name='hdComponentValueModified_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdComponentValueModified_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                    + "<input type='hidden' name='hdIsColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdIsColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iIsColor + "' />"
                    + "<input type='hidden' name='hdIsSize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdIsSize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iIsSize + "' />"
                    + "<input type='hidden' name='hdColorID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sColorID + "' />"
                    + "<input type='hidden' name='hdItemTypeID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdItemTypeID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sItemTypeID + "' />"
                    + "<input type='hidden' name='hdItemNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdItemNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sItemNo + "' />"
                    + "<input type='hidden' name='hdCategoryID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCategoryID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCategoryID + "' />"
                    + "<input type='hidden' name='hdCategoryDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCategoryDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCategoryDs + "' />"
                    + "<input type='hidden' name='hdUnitID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdUnitID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sUnitID + "' />"
                    + "<input type='hidden' name='hdUnitDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdUnitDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sUnitDs + "' />"
                    + "<input type='hidden' name='hdCalFormulaID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCalFormulaID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCalFormulaID + "' />"
                    + "<input type='hidden' name='hdCalFormulaDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdCalFormulaDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sCalFormulaDs + "' />"
                    + "<input type='hidden' name='hdSeqNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdSeqNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iSeqNo + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_ColorCount_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_ColorCount_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iColorCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_SizeCount_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_SizeCount_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + iSizeCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='hdColorSizeDetails_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' value='" + sColorSizeDetails + "' />";

                if (sItemTypeID == '71' && iSelectedPackType > 0 && (IsBlank(SampleCostsheetMaterial_InnerItemTypeID) || IsBlank(SampleCostsheetMaterial_MaterItemTypeID))) {
                    if (IsBlank(SampleCostsheetMaterial_InnerItemTypeID) && iSelectedPackType > 0) SampleCostsheetMaterial_InnerItemTypeID = SampleCostsheetMaterial_CSType + "_" + iRow;
                    if (IsBlank(SampleCostsheetMaterial_MaterItemTypeID) && iSelectedPackType > 1) SampleCostsheetMaterial_MaterItemTypeID = SampleCostsheetMaterial_CSType + "_" + iRow;
                }
                break;

            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='chkInclude_" + SampleCostsheetMaterial_CSType + "_" + iRow + "'" + ((SampleCostsheetMaterial_Mode < 1 || SampleCostsheetMaterial_pBaseMatID == sCompID) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='SampleCostsheetMaterial_CalcCSMaterialCost()') />";
                break;

            case 2: 			// Code
                sHTML = "<a id='ancItemNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='ancItemNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + SampleCostsheetMaterial_CSType + "_" + iRow + "','',true) class='questext'>" + sItemNo + "</a>&nbsp;";
                break;

            case 3: 			     // Particulars
                str = "<a id='ancComponentDescr_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' href=javascript:jsCallMasterForm('MATERIALENT','" + sItemTypeID + "','" + sCategoryID + "','" + sCompID + "') "
			                        + " class='questions'>" + sCompDescr + "</a>&nbsp;";

                sHelpAnchor = "javascript:jsOpenHelp('252','txtColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "','hdColorID_" + SampleCostsheetMaterial_CSType + "_" + iRow + "','','',-1,6)";

                // AddOnInfo
                str += "<div id='divAddOnInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "'>";
                str += "<input type='text' id='txtAddOnInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtAddOnInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((SampleCostsheetMaterial_Mode == 0) ? " readonly " : "") + " "
                                    + " value='" + sAddOnInfo + "' style='width:99%; background-color: transparent' />";
                str += "</div>";

                // Applicability
                bVal = (SampleCostsheetMaterial_IsBOMColorSizeApplicability > 0 && SampleCostsheetMaterial_SampleHasColor + SampleCostsheetMaterial_SampleHasSize > 0);

                str += "<div id='divMaterialApplicability_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' style='" + (bVal ? "" : "display:none;") + "' >";
                if (false) {
                    str += "<input type='checkbox' id='chkIsApplicabilityPort_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilityPort_" + SampleCostsheetMaterial_CSType + "_" + iRow + "'" + ((SampleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 4) ? " checked " : "") + " value='1'  />";
                    str += "&nbsp;<a id='ancIsApplicabilityPort_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilityPort_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " href=javascript:SetCheckBoxByID('chkIsApplicabilityPort_" + SampleCostsheetMaterial_CSType + "_" + iRow + "','',true) class='questext'>Port wise</a>&nbsp;&nbsp;&nbsp;";
                }

                if (SampleCostsheetMaterial_SampleHasColor > 0) {
                    str += "<input type='checkbox' id='chkIsApplicabilityColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilityColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "'" + ((SampleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 1) ? " checked " : "") + " value='1' onchange=javascript:SampleCostsheetMaterial_SetHelpImage(" + iRow + ",'') />";
                    str += "&nbsp;<a id='ancIsApplicabilityColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilityColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " href=javascript:SampleCostsheetMaterial_SetHelpImage(" + iRow + ",'chkIsApplicabilityColor') class='questext'>Color wise</a>";

                    bVal = (iColorCount > 0 && ((iNumVal3 & 1) != 1)) || (iColorCount < 1 && ((iNumVal3 & 1) == 1));
                    str += "&nbsp;<span id='spnIsApplicabilityColorInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='spnIsApplicabilityColorInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " style='display:" + ((bVal || iColorCount > 0) ? "" : "none") + ";' class='questext2'>"
                        + "<span class='" + (bVal ? "red" : "") + " " + ((iColorCount > 0) ? "Bold" : "") + "'>(" + iColorCount + ")</span></span>";
                    str += "&nbsp;&nbsp;";
                }

                if (SampleCostsheetMaterial_SampleHasSize > 0) {
                    str += "<input type='checkbox' id='chkIsApplicabilitySize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='chkIsApplicabilitySize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "'" + ((SampleCostsheetMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iNumVal3 & 2) ? " checked " : "") + " value='1' onchange=javascript:SampleCostsheetMaterial_SetHelpImage(" + iRow + ",'')  />";
                    str += "&nbsp;<a id='ancIsApplicabilitySize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='ancIsApplicabilitySize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " href=javascript:SampleCostsheetMaterial_SetHelpImage(" + iRow + ",'chkIsApplicabilitySize') class='questext'>Size wise</a>";

                    bVal = (iSizeCount > 0 && ((iNumVal3 & 2) != 2)) || (iSizeCount < 1 && ((iNumVal3 & 2) == 2));
                    str += "&nbsp;<span id='spnIsApplicabilitySizeInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='spnIsApplicabilitySizeInfo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + " style='display:" + ((bVal || iSizeCount > 0) ? "" : "none") + ";' class='questext2'>"
                        + "<span class='" + (bVal ? "red" : "") + " " + ((iSizeCount > 0) ? "Bold" : "") + "'>(" + iSizeCount + ")</span></span>";
                    str += "&nbsp;&nbsp;";
                }

                if (SampleCostsheetMaterial_SampleHasColor + SampleCostsheetMaterial_SampleHasSize > 0) {
                    str += "&nbsp;<img name='imgIsApplicabilityBreakUp_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='imgIsApplicabilityBreakUp_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        + "style='cursor:pointer;  display:" + ((iNumVal3 & 1) || (iNumVal3 & 2) ? "" : "none") + "'"
                        + " onclick=javascript:SampleCostsheetMaterial_OpenColorApplicablity(" + iRow + ",'" + sRowID + "'," + getInteger(iIsColor) + ") src='" + jRootPath + "/sysImages/icon_toolbox.gif' />";
                }
                str += "<input type='button' name='btnColorSizeDtl_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='btnColorSizeDtl_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " onclick='SampleCostsheetMaterial_ShowColorApplicablityLabel(" + iRow + ")' style='width:0px;height:0px;visibility:hidden' />";
                str += "</div>";

                // Color
                bVal = (getInteger(iIsColor) > 0);
                if ((SampleCostsheetMaterial_IsBOMColorSizeApplicability > 0) && (iNumVal3 & 1)) bVal = false;
                 str += "<div id='divColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' " + (bVal ? "" : "style='display: none;'") + ">";
                str += "<span class='questext2'>Color:&nbsp;</span>";
                str += "<input type='text' id='txtColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtColor_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((SampleCostsheetMaterial_Mode == 0) ? " readonly " : " onchange='SampleCostsheetMaterial_StyleCostsheetColorFed(" + (iRow) + ")' ") + " "
                                    + " value='" + sColorDs + "' style='width:80px; background-color: transparent' />";
                if (SampleCostsheetMaterial_Mode > 0) {
                    str += "&nbsp;<img name='imgStyleCostsheetColorHelp_" + iRow + "' id='imgStyleCostsheetColorHelp_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (SampleCostsheetMaterial_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                        + " " + ((SampleCostsheetMaterial_Mode > 0) ? true : false) + ", 'imgStyleCostsheetColorHelp_" + iRow + "', 'imgStyleCostsheetColorHelp_" + iRow + "', ##SHOW##)";

                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                }
                str += "</div>";

                // Size
                str += "<div id='divSize_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' " + ((getInteger(iIsSize) > 0) ? "" : "style='display: none;'") + ">";
                str += "<span class='questext2'>Width:&nbsp;</span>";
                str += "<input type='text' name='txtMaterialWidth_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtMaterialWidth_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                        		+ " " + ((SampleCostsheetMaterial_Mode > 0) ? " onblur='checkNumeric(this,0)' " : " readonly ") + " "
                        		+ " value='" + sMaterialWidth + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:50px; background-color: transparent; text-align: right' />";
                str += "</div>";
                if (getInteger(sItemTypeID) == 71) {
                    str += "<div>"
                    str += jsBuildComboString("cboPackType_" + SampleCostsheetMaterial_CSType + "_" + iRow, "Add On~0|Inner~1|Master~2", iSelectedPackType, 
                                SampleCostsheetMaterial_Mode, "100px", true, "onchange='javascript:jsChangePackType();'", "InputBorder questext2", "background-color: transparent");
                    str += "</div>"
                }
                sHTML = str;
                break;

            case 4: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtRate_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + sRate + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;

            case 5: 			// Calculation
                objCell.setAttribute("id", "tdCalFormula_" + SampleCostsheetMaterial_CSType + "_" + iRow);
                sHTML = ""; sVal1 = ""; sVal2 = "";
                sHTML += "<table>";
                sVal = ((getInteger(sCalFormulaID) % 2) > 0 ? "''&nbsp;&nbsp;&nbsp;" : "cm");

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>L:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaL + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitL_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 10) ? "" : "none");
                sHTML += "<tr id='trCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>W:</td>"
                    + "<td width='98%'>"
                    + " <input type='text' id='txtCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaW + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitW_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 20) ? "" : "none");
                sHTML += "<tr id='trCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>H:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaH + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='tdCalFormulaUnitH_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='trCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>No:</td>"
                    + "<td width='1%'>"
                    + " <input type='text' id='txtCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' name='txtCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
                    + " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalFormulaChange(" + (iRow) + ")' " : " readonly ") + " "
                    + " value='" + dCalFormulaNo + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align:right' />"
                    + "</td>"
                    + "<td width='1%' align='left'>&nbsp;</td></tr>";
                sHTML += "</table>";
                break;

            case 6:             // Weight
                sHTML = "<input type='text' name='txtWeight_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtWeight_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((SampleCostsheetMaterial_CSType > 0) ? " onchange='SampleCostsheetMaterial_OnChangeWeight(" + (iRow) + ")' " : " readonly ") + " "
        			+ " value='" + sWeight + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;

            case 7: 			// Consumption
                sHTML = "<span id='ancUnitDs_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' class='questext2'>" + ((getInteger(sCalFormulaID) > 0) ? sCalFormulaDs : sUnitDs) + "&nbsp;</span>";
                sHTML += "<input type='text' name='txtBaseConsumption_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtBaseConsumption_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + dBaseConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
                sHTML += "<br /><span class='questext2'>&nbsp;Wastage:&nbsp;</span>";
                sHTML += "<input type='text' name='txtWastePage_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtWastePage_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			+ " value='" + dWastePage + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:54px; background-Color: transparent; text-align: right' />&nbsp;%&nbsp;";

                sHTML += "<br /><span class='questext2'>&nbsp;Net:&nbsp;</span>";
                sHTML += "<input type='text' name='txtConsumption_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtConsumption_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " readonly value='" + sConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
                // + " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalcMaterialComponentValue(" + (iRow) + ",true)' " : " readonly ") + " 
                break;

            case 8: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtComponentValue_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
        			+ " " + ((SampleCostsheetMaterial_Mode > 0) ? " onchange='SampleCostsheetMaterial_CalcMaterialComponentValue(" + iRow + ",false)' " : " readonly ") + " "
        			+ " value='" + sComponentValue + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-color: transparent; text-align: right' />"
                    + "<br/><input type='text' name='txtComponentPer_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' id='txtComponentPer_" + SampleCostsheetMaterial_CSType + "_" + iRow + "' "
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
    objRow.setAttribute("onclick", "SampleCostsheetMaterial_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSampleCostsheetMaterial_SelectAll', 'chk', 'visibility', (SampleCostsheetMaterial_Mode > 0 && SampleCostsheetMaterial_Records > SampleCostsheetMaterial_Heading_Rows + 1 ? "visible" : "hidden"));
    SetArrayAttributeByID('tdCalFormula_' + SampleCostsheetMaterial_CSType, 'html', 'display', (SampleCostsheetMaterial_CalFormulaCount > 0 ? "" : "none"), SampleCostsheetMaterial_Records);
    SampleCostsheetMaterial_CalcCSMaterialCost();
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SampleCostsheetMaterial_UpdateSampleCostsheetMaterial() {
    var jRow = -1, str, arrIDs, strIDs, jBaseMaterialIdx = -1, sComponentValue, iCalFormula, sVal, sUnit;
    jComponentID = allTrim(GetValueByID('hdPBMatID'));
    if (IsBlank(jComponentID)) return;

    // --- Get First Base Material Index -----------------------------
    for (i = SampleCostsheetMaterial_Heading_Rows; i < SampleCostsheetMaterial_Records; i++) {
        if (getNumeric(GetValueByID('hdItemTypeID_' + SampleCostsheetMaterial_CSType + '_' + i)) == 2)
        { jRow = i; break; }
    }
    // ---------------------------------------------------------------

    // --- If No Base Material ---------------------------------------
    if (jRow < SampleCostsheetMaterial_Heading_Rows) {
        jRow = SampleCostsheetMaterial_Records;
        SampleCostsheetMaterial_addItem('', jRow, '', 0, 0, '', '', 0, 0, '', '', '02', '', '', '', '', '', '', '', '', '', '', -1, '', '', 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0.000);
    }
    //---------------------------------------------------------------

    // --- If Already Loaded ----------------------------------------
    if (allTrim(GetValueByID('hdComponentID_' + SampleCostsheetMaterial_CSType + '_' + jRow)) == allTrim(jComponentID))
        return;
    //---------------------------------------------------------------

    // --- Get First Base Material Index -----------------------------
    if (AjaxObj == null) return;
    str = AjaxObj.GetSelectedMaterialString(jComponentID).value;
    if (str == null) return;
    arrIDs = str.split("|");
    if (arrIDs.length < 26) return;
    //SampleCostsheetMaterial_SetIndex(jRow);
    //SetValueByID('chkInclude_' + SampleCostsheetMaterial_CSType + '_' + jRow, 'chk', true);
    SetValueByID('txtRate_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[1]);
    SetValueByID('ancComponentDescr_' + SampleCostsheetMaterial_CSType + '_' + jRow, 'html', arrIDs[7]);
    SetValueByID('hdComponentDescr_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[7]);
    SetValueByID('hdComponentID_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[6]);
    SetValueByID('hdIsColor_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[12]);
    SetValueByID('hdIsSize_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[13]);
    SetValueByID('hdItemTypeID_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[8]);
    SetValueByID('ancItemNo_' + SampleCostsheetMaterial_CSType + '_' + jRow, 'html', arrIDs[9]);
    SetValueByID('hdItemNo_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[9]);
    SetValueByID('hdCategoryID_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[10]);
    SetValueByID('hdCategoryDs_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[11]);
    SetValueByID('hdUnitID_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[17]);
    SetValueByID('hdUnitDs_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[18]);

    iCalFormula = getInteger(arrIDs[19]);
    SetValueByID('hdCalFormulaID_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', iCalFormula);
    SetValueByID('hdCalFormulaDs_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', arrIDs[20]);

    sUnit = "";
    if (iCalFormula > 0) sUnit = ((iCalFormula % 2) > 0 ? "''&nbsp;&nbsp;&nbsp;" : "cm");

    SetAttributeByID("trCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 0) ? "" : "none"));
    SetAttributeByID("trCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 10) ? "" : "none"));
    SetAttributeByID("trCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 20) ? "" : "none"));
    SetAttributeByID("trCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", "display", ((iCalFormula > 0) ? "" : "none"));


    SetValueByID("txtCalFormulaL_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaW_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaH_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", 0);
    SetValueByID("txtCalFormulaNo_" + SampleCostsheetMaterial_CSType + "_" + jRow, "", 0);

    SetValueByID("tdCalFormulaUnitL_" + SampleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);
    SetValueByID("tdCalFormulaUnitW_" + SampleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);
    SetValueByID("tdCalFormulaUnitH_" + SampleCostsheetMaterial_CSType + "_" + jRow, "html", sUnit);

    if (iCalFormula > 0) { SampleCostsheetMaterial_CalFormulaCount += 1; }
    else { SampleCostsheetMaterial_CalFormulaCount -= 1; }


    SetValueByID('ancUnitDs_' + SampleCostsheetMaterial_CSType + '_' + jRow, 'html', ((iCalFormula > 0) ? arrIDs[20] : arrIDs[18]));
    SetAttributeByID('divColor_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', 'display', ((getInteger(arrIDs[12]) > 0) ? "" : "none"));
    SetAttributeByID('divSize_' + SampleCostsheetMaterial_CSType + '_' + jRow, '', 'display', ((getInteger(arrIDs[13]) > 0) ? "" : "none"));
    SampleCostsheetMaterial_CalcMaterialComponentValue(jRow, 1);
    // ---------------------------------------------------------------
    // SampleCostsheetMaterial_CalcCSMaterialCost();
    SetArrayAttributeByID('tdCalFormula_' + SampleCostsheetMaterial_CSType, 'html', 'display', (SampleCostsheetMaterial_CalFormulaCount > 0 ? "" : "none"), SampleCostsheetMaterial_Records);

}

function SampleCostsheetMaterial_HelpSelected() {
    var i, oTxt, sKeyRow, sOneRow, jComponentID, jComponentDs = '', arrIDs, strIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdSampleCostSheet_AddRowDs_0');
    strIDs = GetValueByID('hdSampleCostSheet_AddRowID');
    SetValueByID('hdSampleCostSheet_AddRowDs_0', '', ''); SetValueByID('hdSampleCostSheet_AddRowID', '', '');
  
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
    for (i = SampleCostsheetMaterial_Heading_Rows; i < SampleCostsheetMaterial_Records; i++) {
        // Validate Duplicacy
        sOneRow = GetValueByID('hdComponentID_' + SampleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + GetValueByID('hdColorID_' + SampleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + GetValueByID('txtAddOnInfo_' + SampleCostsheetMaterial_CSType + '_' + i);
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaL_' + SampleCostsheetMaterial_CSType + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaW_' + SampleCostsheetMaterial_CSType + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaH_' + SampleCostsheetMaterial_CSType + '_' + i));

        // Validate Duplicacy
        if (allTrim(sKeyRow) == allTrim(sOneRow)) {
            SampleCostsheetMaterial_SetIndex(i);
            SetValueByID('chkInclude_' + SampleCostsheetMaterial_CSType + '_' + i, 'chk', true);
            return;
        }
    }
    // --- Insert Row ----------------------
    SampleCostsheetMaterial_addItem('', SampleCostsheetMaterial_Records - 1, arrIDs[1], arrIDs[2], 0, arrIDs[2], arrIDs[3], arrIDs[4], arrIDs[5], arrIDs[6], arrIDs[7], arrIDs[8],
        arrIDs[9], arrIDs[10], arrIDs[11], arrIDs[12], arrIDs[13], arrIDs[14], arrIDs[15], arrIDs[16], arrIDs[17], arrIDs[18],
        -1, arrIDs[19], arrIDs[20], arrIDs[21], arrIDs[22], arrIDs[23], arrIDs[24], arrIDs[25], '', 0, 0, 0, '', '0.000');

    SetAttributeByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + (SampleCostsheetMaterial_Records - 1), '', 'select', '');

    // --- Set Base Mateiral ---------------
    // alert(arrIDs[8] + '\n' + arrIDs[7] + '\n' + arrIDs[10] + '\n' + jComponentID);
    if (IsBlank(GetValueByID('hdPBMatID')) && getNumeric(arrIDs[8]) == 2) {
        SetValueByID('hdPBMat', '', allTrim(arrIDs[7]));
        SetValueByID('hdPBMatID', '', allTrim(jComponentID));
        SetValueByID('hdTnaTemp', '', allTrim(arrIDs[10]));
    }

    // --- Focus on New Row ----------------
    SampleCostsheetMaterial_SetIndex(SampleCostsheetMaterial_Records - 1);
    if (windHelp != null) windHelp.focus();
    //    hdSampleCostSheet_AddRowID.focus();

    if (SampleCostsheetMaterial_SamplePackCalculation > 0) jsChangePackType();
}

function SampleCostsheetMaterial_ShowColorApplicablityLabel(jIdx) {
    var sVal, sCaption = '', iApplicability = 0, iColorCount = 0, iSizeCount = 0, iTotalSizes = 0;

    if (SampleCostsheetMaterial_SampleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 1;
    if (SampleCostsheetMaterial_SampleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 2;


    if (SampleCostsheetMaterial_SampleHasColor > 0) iColorCount = getInteger(GetValueByID('hdColorSizeDetails_ColorCount_' + SampleCostsheetMaterial_CSType + '_' + jIdx));
    if (SampleCostsheetMaterial_SampleHasSize > 0) iSizeCount = getInteger(GetValueByID('hdColorSizeDetails_SizeCount_' + SampleCostsheetMaterial_CSType + '_' + jIdx));

    // Color
    bVal = (iColorCount > 0 && ((iApplicability & 1) != 1)) || (iColorCount < 1 && ((iApplicability & 1) == 1));
    sVal = "<span class='" + (bVal ? "red" : "") + " " + ((iColorCount > 0) ? "Bold" : "") + "'>(" + iColorCount + ")</span>";
    SetValueByID('spnIsApplicabilityColorInfo_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'html', sVal);
    SetAttributeByID('spnIsApplicabilityColorInfo_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((bVal || iColorCount > 0) ? '' : 'none'));

    // Size
    bVal = (iSizeCount > 0 && ((iApplicability & 2) != 2)) || (iSizeCount < 1 && ((iApplicability & 2) == 2));
    sVal = "<span class='" + (bVal ? "red" : "") + " " + ((iSizeCount > 0) ? "Bold" : "") + "'>(" + iSizeCount + ")</span>";
    SetValueByID('spnIsApplicabilitySizeInfo_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'html', sVal);
    SetAttributeByID('spnIsApplicabilitySizeInfo_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((bVal || iSizeCount > 0) ? '' : 'none'));
}

function SampleCostsheetMaterial_SetHelpImage(jIdx, sChk) {
    if (SampleCostsheetMaterial_IsBOMColorSizeApplicability < 1 || (SampleCostsheetMaterial_SampleHasColor + SampleCostsheetMaterial_SampleHasSize) < 1) return;
    if (!IsBlank(sChk)) SetCheckBoxByID(sChk + "_" + SampleCostsheetMaterial_CSType + '_' + jIdx, "", true);

    var iVal = 0, iIsColor = 0;
    iIsColor = getInteger(GetValueByID('hdIsColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx));

    iVal = 0;
    if (SampleCostsheetMaterial_SampleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iVal |= 1;
    if (SampleCostsheetMaterial_SampleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iVal |= 2;

    SetAttributeByID('imgIsApplicabilityBreakUp_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', ((iVal == 0) ? 'none' : ''));
    SetAttributeByID('divColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 'display', (((iVal & 1) || (iIsColor < 1)) ? 'none' : ''));

    SampleCostsheetMaterial_ShowColorApplicablityLabel(jIdx);
}

function SampleCostsheetMaterial_OpenColorApplicablity(jIdx, sCSRowID, iMaterialHasColor) {
    if (SampleCostsheetMaterial_IsBOMColorSizeApplicability < 1 || (SampleCostsheetMaterial_SampleHasColor + SampleCostsheetMaterial_SampleHasSize) < 1) return;
    var sVal = '', sCaption = '', iApplicability = 0;

    if (SampleCostsheetMaterial_SampleHasColor > 0 && GetValueByID('chkIsApplicabilityColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 1;
    if (SampleCostsheetMaterial_SampleHasSize > 0 && GetValueByID('chkIsApplicabilitySize_' + SampleCostsheetMaterial_CSType + '_' + jIdx, 'chk')) iApplicability |= 2;

    if (iApplicability & 1) 
        if(ColorMatrix_BuildListOfSelectedColors) ColorMatrix_BuildListOfSelectedColors();

    sVal = '' + jRootPath + '/Sampling/SampleCostsheetMaterialApplicability.aspx?OptionID=' + SampleCostsheetMaterial_OptionID + '&CSRowID=' + sCSRowID + ''
        + '&rowIndex=' + jIdx + '&ColorSizeApplicability=' + iApplicability + ''
        + '&MaterialHasColor=' + iMaterialHasColor + '&intMode=' + SampleCostsheetMaterial_Mode;
    sCaption = "Material Applicability for" + ((iApplicability & 1) ? " Color(s)" : "")
        + ((iApplicability & 3) == 3 ? " and" : "") + ((iApplicability & 2) ? " Size(s)" : "");
    jsC1Window_Show(sVal, sCaption, 1, false, false, 500, 400);
}

function SampleCostsheetMaterial_StyleCostsheetColorFed(jIdx) {

    objID = GetObjectByID('hdColorID_' + SampleCostsheetMaterial_CSType + '_' + jIdx);
    objDs = GetObjectByID('txtColor_' + SampleCostsheetMaterial_CSType + '_' + jIdx);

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
function SampleCostsheetMaterial_CalcCSMaterialCost() {
    var iCS, jTotalCost = 0;
    for (i = SampleCostsheetMaterial_Heading_Rows; i < SampleCostsheetMaterial_Records; i++) {
        if (GetValueByID('chkInclude_' + SampleCostsheetMaterial_CSType + '_' + i, 'chk')) {
            jTotalCost += getNumeric(GetValueByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + i));
        }

        SetValueByID('txtCSCost1', '', jTotalCost);
        SetAttributeByID('txtCSCost1', '', 'readOnly', jTotalCost > 0);

    }
    CalcSampleCSCost(1);
}

function SampleCostsheetMaterial_OnChangeWeight(iIndex) {
    var sWeight = getNumeric(GetValueByID('txtWeight_' + SampleCostsheetMaterial_CSType + '_' + iIndex));
    SetValueByID('txtWeight_' + SampleCostsheetMaterial_CSType + '_' + iIndex, '', roundfloat(sWeight, 3));
}

function SampleCostsheetMaterial_CalFormulaChange(jIdx) {
    var iCalFormulaID, iTotal, iDivBy, iCalBase, iCalL, iCalW, iCalH, iCalNo,
            sBaseConsumption, sCalID, sCalL, sCalW, sCalH, sCalNo, sPackType;

    sBaseConsumption = 'txtBaseConsumption_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sCalID = 'hdCalFormulaID_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sCalL = 'txtCalFormulaL_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sCalW = 'txtCalFormulaW_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sCalH = 'txtCalFormulaH_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sCalNo = 'txtCalFormulaNo_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
   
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

        iDivBy *= iCalNo;
    }
    else {
        if (iCalFormulaID > 30) {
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
    }
    iTotal = roundfloat(iTotal / iDivBy, 4);

    SetValueByID(sBaseConsumption, '', iTotal);
    SampleCostsheetMaterial_CalcMaterialComponentValue(jIdx, true);
}

function SampleCostsheetMaterial_CalcMaterialComponentValue(jIdx, jForce) {
    var jComponentValue = 0, dRate, dBaseConsumption, dWastePage, dConsumption;
    var sRate, sBaseConsumption, sWastePage, sConsumption;

    sRate = 'txtRate_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sBaseConsumption = 'txtBaseConsumption_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sWastePage = 'txtWastePage_' + SampleCostsheetMaterial_CSType + '_' + jIdx;
    sConsumption = 'txtConsumption_' + SampleCostsheetMaterial_CSType + '_' + jIdx;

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
        SetValueByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', jComponentValue);
        SetValueByID('hdComponentValueModified_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 0);
    }
    else {
        SetValueByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', getNumeric(GetValueByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + jIdx)));
        SetValueByID('hdComponentValueModified_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '',
                    ((getNumeric(GetValueByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + jIdx)) == jComponentValue) ? 0 : 1));
    }

    SetAttributeByID('txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + jIdx, '', 'fontWeight',
            (getNumeric(GetValueByID('hdComponentValueModified_' + SampleCostsheetMaterial_CSType + '_' + jIdx)) > 0 ? "Bold" : ""));

    SampleCostsheetMaterial_CalcCSMaterialCost();
}

function SampleCostsheetMaterial_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + SampleCostsheetMaterial_CSType, 'chk', IsChecked, SampleCostsheetMaterial_Records, true);
    SampleCostsheetMaterial_CalcCSMaterialCost();
}

function jsChangePackType() {
    var i, sPackType, sItemTypeID;
    if (SampleCostsheetMaterial_SamplePackCalculation < 1) return;
    SampleCostsheetMaterial_InnerItemTypeID = ''; SampleCostsheetMaterial_MaterItemTypeID = '';
    for (i = SampleCostsheetMaterial_Heading_Rows; i < SampleCostsheetMaterial_Records; i++) {
        if (!IsBlank(SampleCostsheetMaterial_InnerItemTypeID) && !IsBlank(SampleCostsheetMaterial_MaterItemTypeID)) continue;
        iPackType = getInteger(GetValueByID('cboPackType_' + SampleCostsheetMaterial_CSType + '_' + i, 'vcbo'));
        sItemTypeID = GetValueByID('hdItemTypeID_' + SampleCostsheetMaterial_CSType + '_' + i);
        if (sItemTypeID == '71' && iPackType > 0) {
            if (IsBlank(SampleCostsheetMaterial_InnerItemTypeID) && iPackType == 1) SampleCostsheetMaterial_InnerItemTypeID = SampleCostsheetMaterial_CSType + "_" + i;
            if (IsBlank(SampleCostsheetMaterial_MaterItemTypeID) && iPackType == 2) SampleCostsheetMaterial_MaterItemTypeID = SampleCostsheetMaterial_CSType + "_" + i;
        }
    }
    if (!IsBlank(SampleCostsheetMaterial_InnerItemTypeID)) UpdateMaterialCBM(0);
    if (!IsBlank(SampleCostsheetMaterial_MaterItemTypeID)) UpdateMaterialCBM(1);
}

function UpdateMaterialCBM(iRecType)        //iRecType = 0~Inner|1~Master
{
    var iFormula = 0, dblUnit = 0.0, arrIndex, dblDimn0, dblDimn1, dbiDimn2, sKey, sField, sPackType, iQty;
    sKey = ((iRecType < 1) ? SampleCostsheetMaterial_InnerItemTypeID : SampleCostsheetMaterial_MaterItemTypeID);
    sField = ((iRecType < 1) ? 'txtIPDimn' : 'txtOPDimn');

    if (IsBlank(sKey)) return;

    arrIndex = sKey.split('_');
    iFormula = GetValueByID('hdCalFormulaID_' + sKey);
    if ((iFormula % 2) > 0) {
        if (getInteger(GetValueByID('hdOpDimnUnit')) == 0) dblUnit = 1;
        else dblUnit = 1 / 2.54;
    }
    else {
        if (getInteger(GetValueByID('hdOpDimnUnit')) == 1) dblUnit = 1;
        else dblUnit = 2.54;
    }
    
    dblDimn0 = getNumeric(GetValueByID(sField + '0')) * dblUnit;
    dblDimn1 = getNumeric(GetValueByID(sField + '1')) * dblUnit;
    dblDimn2 = getNumeric(GetValueByID(sField + '2')) * dblUnit;

    SetValueByID('txtCalFormulaL_' + sKey, '', roundfloat(dblDimn0, 4));
    SetValueByID('txtCalFormulaW_' + sKey, '', roundfloat(dblDimn1, 4));
    SetValueByID('txtCalFormulaH_' + sKey, '', roundfloat(dblDimn2, 4));

    sPackType = 'cboPackType_' + sKey;
    if (getInteger(GetValueByID(sPackType, 'vcbo')) == 2) {
        iQty = getInteger(GetValueByID('txtIPNo0')) * getInteger(GetValueByID('txtIPNo1')) * getInteger(GetValueByID('txtIPNo2'));
        SetValueByID('txtCalFormulaNo_' + sKey, '', iQty);
    }
    
    SampleCostsheetMaterial_CalFormulaChange(arrIndex[1]);
}

// ================================================================================================

// ========================== Save ================================================================
function SampleCostsheetMaterial_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|', sMsg = '', iNumVal3 = 0, sVal, iColorCount = 0, iSizeCount = 0;
    var sSel, sComponentID, sComponentDescr, sAddOnInfo, sCSRowID, sRate, sBaseConsumption, sWastePage, sConsumption, sComponentValue, sComponentValueModified, sComponentFormula, sWeight;
    var sItemTypeID, sItemNo, sCategoryID, sCategoryDs, sIsColor, sIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, sIsIncluded,
            sNumVal1, sCalFormulaID, sCalFormulaL, sCalFormulaW, sCalFormulaH, sCalFormulaNo, sColorSizeDetails, sPackType;

    for (i = SampleCostsheetMaterial_Heading_Rows; i < SampleCostsheetMaterial_Records; i++) {

        sComponentID = 'hdComponentID_' + SampleCostsheetMaterial_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sRate = 'txtRate_' + SampleCostsheetMaterial_CSType + '_' + i;
        sBaseConsumption = 'txtBaseConsumption_' + SampleCostsheetMaterial_CSType + '_' + i;
        sWastePage = 'txtWastePage_' + SampleCostsheetMaterial_CSType + '_' + i;
        sConsumption = 'txtConsumption_' + SampleCostsheetMaterial_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + SampleCostsheetMaterial_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + SampleCostsheetMaterial_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + SampleCostsheetMaterial_CSType + '_' + i;
        sItemTypeID = 'hdItemTypeID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sItemNo = 'hdItemNo_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCategoryID = 'hdCategoryID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCategoryDs = 'hdCategoryDs_' + SampleCostsheetMaterial_CSType + '_' + i;
        sIsColor = 'hdIsColor_' + SampleCostsheetMaterial_CSType + '_' + i;
        sIsSize = 'hdIsSize_' + SampleCostsheetMaterial_CSType + '_' + i;
        sColorID = 'hdColorID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sColorDs = 'txtColor_' + SampleCostsheetMaterial_CSType + '_' + i;
        sMaterialWidth = 'txtMaterialWidth_' + SampleCostsheetMaterial_CSType + '_' + i;
        sAddOnInfo = 'txtAddOnInfo_' + SampleCostsheetMaterial_CSType + '_' + i;
        sUnitID = 'hdUnitID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sUnitDs = 'hdUnitDs_' + SampleCostsheetMaterial_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + SampleCostsheetMaterial_CSType + '_' + i;
        sNumVal1 = 'txtNumVal1_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaID = 'hdCalFormulaID_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaDs = 'hdCalFormulaDs_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaL = 'txtCalFormulaL_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaW = 'txtCalFormulaW_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaH = 'txtCalFormulaH_' + SampleCostsheetMaterial_CSType + '_' + i;
        sCalFormulaNo = 'txtCalFormulaNo_' + SampleCostsheetMaterial_CSType + '_' + i;
        sColorSizeDetails = 'hdColorSizeDetails_' + SampleCostsheetMaterial_CSType + '_' + i;
        sWeight = 'txtWeight_' + SampleCostsheetMaterial_CSType + '_' + i;
        sPackType = 'cboPackType_' + SampleCostsheetMaterial_CSType + '_' + i;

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
                SampleCostsheetMaterial_SetIndex(i); 
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return '';
            }
            allRowStr += oneRowStr;
        }
        
        iNumVal3 = 0;
        if (GetValueByID('chkIsApplicabilityColor_' + SampleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 1;
        if (GetValueByID('chkIsApplicabilitySize_' + SampleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 2;
        if (GetValueByID('chkIsApplicabilityPort_' + SampleCostsheetMaterial_CSType + '_' + i, 'chk')) iNumVal3 |= 4;

        if (SampleCostsheetMaterial_SampleHasColor > 0) iColorCount = getInteger(GetValueByID('hdColorSizeDetails_ColorCount_' + SampleCostsheetMaterial_CSType + '_' + i));
        if (SampleCostsheetMaterial_SampleHasSize > 0) iSizeCount = getInteger(GetValueByID('hdColorSizeDetails_SizeCount_' + SampleCostsheetMaterial_CSType + '_' + i));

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
        { SampleCostsheetMaterial_SetIndex(i);  alert(sMsg); _gsSomeError++;  return ''; }


        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + SampleCostsheetMaterial_CSType;  // Component Type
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

        str += jFldSep;            // Pack Type
        str += GetValueByID(sPackType, 'vcbo');
    }

    return str;
}


// ================================================================================================
