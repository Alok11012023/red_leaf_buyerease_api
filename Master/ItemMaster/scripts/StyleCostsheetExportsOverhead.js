// ============= Constants ========================================================================
//------ Constants ------//
var tblStyleCostsheetExportsOverhead = null;
var StyleCostsheetExportsOverhead_Cols = 0;
var StyleCostsheetExportsOverhead_Heading_Rows = 0;
var StyleCostsheetExportsOverhead_Records = 0;
var StyleCostsheetExportsOverhead_CSType = 0;
var StyleCostsheetExportsOverhead_ScreenType = 0;

var StyleCostsheetExportsOverhead_ListIndex = -1;
var StyleCostsheetExportsOverhead_OptionID = '';
var StyleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var StyleCostsheetExportsOverhead_Mode = 0;

function StyleCostsheetExportsOverhead_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID) {

    var sVal;

    StyleCostsheetExportsOverhead_Mode = iMode;
    StyleCostsheetExportsOverhead_ScreenType = iScreenType;
    StyleCostsheetExportsOverhead_CSType = iCsType;
    StyleCostsheetExportsOverhead_OptionID = sOptionID;
    StyleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblStyleCostsheetExportsOverhead = GetObjectByID('StyleCostsheetExportsOverhead_Table');
    }
    // ================================================================================================

    // ============= Constants =========================================================================
    //-- Defaults --//

    // ================================================================================================

    // ============= INTERNAL =========================================================================
    function StyleCostsheetExportsOverhead_SetIndex(iNewIndex) {
        if (iNewIndex >= StyleCostsheetExportsOverhead_Records) return;
        if (iNewIndex == StyleCostsheetExportsOverhead_ListIndex) return;
        StyleCostsheetExportsOverhead_ListIndex = iNewIndex;
        jsTableSelectRow(tblStyleCostsheetExportsOverhead, iNewIndex, StyleCostsheetExportsOverhead_Heading_Rows);
    }
    // ================================================================================================

    function StyleCostsheetExportsOverhead_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr,
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblStyleCostsheetExportsOverhead == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    StyleCostsheetExportsOverhead_Cols = 5;

    iRow = StyleCostsheetExportsOverhead_Records;
    objRow = tblStyleCostsheetExportsOverhead.insertRow(iRow);
    StyleCostsheetExportsOverhead_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - StyleCostsheetExportsOverhead_Heading_Rows);
    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    for (i = 0; i < StyleCostsheetExportsOverhead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - StyleCostsheetExportsOverhead_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentDescr_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentID_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdRowID_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentFormula_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentValueModified_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdSeqNo_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' name='chkInclude_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "'" + ((StyleCostsheetExportsOverhead_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + StyleCostsheetExportsOverhead_CSType + ", 1)') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' name='ancParticulars_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='txtRate_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetExportsOverhead_Mode > 0) ? " onchange='StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + StyleCostsheetExportsOverhead_CSType + ", 1)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:40px;" + (getInteger(iCompFormula) > 0 ? "visibility:hidden;" : "") + " background-color: transparent; text-align: right' />";
                if (getInteger(iCompFormula) < 1) sHTML += "<span class='questions'>&nbsp;%</span>";
                break;
            case 4: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='txtComponentValue_" + StyleCostsheetExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetExportsOverhead_Mode > 0) ? " onchange='StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + StyleCostsheetExportsOverhead_CSType + ", 1)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />"
                                + " <br/> <input type='text' name='txtComponentPer_" + StyleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='txtComponentPer_" + StyleCostsheetVendorsOverhead_CSType + "_" + iRow + "' "
        			            + " readonly value='" + sComponentPer + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />%";
                break;
            default:       //
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((StyleCostsheetExportsOverhead_Records == 1) ? 1 :0), 1);

    }   // for
    objRow.setAttribute("onclick", "StyleCostsheetExportsOverhead_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkStyleCostsheetExportsOverhead_SelectAll', 'chk', 'visibility', (StyleCostsheetExportsOverhead_Mode > 0 && StyleCostsheetExportsOverhead_Records > StyleCostsheetExportsOverhead_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================

function StyleCostsheetExportsOverhead_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + StyleCostsheetExportsOverhead_CSType, 'chk', IsChecked, StyleCostsheetExportsOverhead_Records, false);
    StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 9, -1);
}

function StyleCostsheetExportsOverhead_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdStyleCostSheet_AddRowDs');
    strIDs = GetValueByID('hdStyleCostSheet_AddRowID');
    SetValueByID('hdStyleCostSheet_AddRowDs', '', ''); SetValueByID('hdStyleCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    // --- Check If Duplicate --------------
    for (i = StyleCostsheetExportsOverhead_Heading_Rows; i < StyleCostsheetExportsOverhead_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + StyleCostsheetExportsOverhead_CSType + '_' + i) == jComponentID) {
            StyleCostsheetExportsOverhead_SetIndex(i);
            SetValueByID('chkInclude_' + StyleCostsheetExportsOverhead_CSType + '_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
     StyleCostsheetExportsOverhead_addItem('', StyleCostsheetExportsOverhead_Records - 1, ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, 0, 0,
                        ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), 
                        jComponentID, jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + StyleCostsheetExportsOverhead_CSType + '_' + (StyleCostsheetExportsOverhead_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    StyleCostsheetExportsOverhead_SetIndex(StyleCostsheetExportsOverhead_Records - 1);
    StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(StyleCostsheetExportsOverhead_Records - 1, 9, 0);

}

// ================================================================================================
// ========================== Save ================================================================
function StyleCostsheetExportsOverhead_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sCSRowID, sRate, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded;

    for (i = StyleCostsheetExportsOverhead_Heading_Rows; i < StyleCostsheetExportsOverhead_Records; i++) {

        sComponentID = 'hdComponentID_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sRate = 'txtRate_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + StyleCostsheetExportsOverhead_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + StyleCostsheetExportsOverhead_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + '';
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                StyleCostsheetExportsOverhead_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + StyleCostsheetExportsOverhead_CSType;  // Component Type
        str += jFldSep + (i + 1);    // SeqNo

        str += jFldSep;            // Rate
        str += GetValueByID(sRate);

        str += jFldSep;            // Consumption
        str += '';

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
        str += '';

        str += jFldSep;            // ItemNo
        str += '';

        str += jFldSep;            // CategoryID
        str += '';

        str += jFldSep;            // CategoryDs
        str += '';

        str += jFldSep;            // IsColor
        str += '';

        str += jFldSep;            // IsSize
        str += '';

        str += jFldSep;            // ColorID
        str += '';

        str += jFldSep;            // ColorDs
        str += '';

        str += jFldSep;            // MaterialWidth
        str += '';

        str += jFldSep;            // UnitID
        str += '';

        str += jFldSep;            // UnitDs
        str += '';

        str += jFldSep;            // IsIncluded
        str += GetValueByID(sIsIncluded, 'nchk');

        str += jFldSep;            // AddOnInfo
        str += '';

        str += jFldSep;            // NumVal1
        str += '';

        str += jFldSep;            // Base Consumption
        str += '';

        str += jFldSep;            // Waste %age
        str += '';
        
        str += jFldSep;            // CalFormulaID
        str += '';

        str += jFldSep;            // CalFormulaDs
        str += '';

        str += jFldSep;            // CalFormulaL
        str += 0;

        str += jFldSep;            // CalFormulaW
        str += 0;

        str += jFldSep;            // CalFormulaH
        str += 0;

        str += jFldSep;            // CalFormulaNo
        str += 0;

        str += jFldSep;            // numVal2
        str += 0;

        str += jFldSep;            // numVal3
        str += 0;

        str += jFldSep;            // Color Size Details
        str += '';

        str += jFldSep;            // Weight
        str += 0.00;
    }

    return str;
}


// ================================================================================================