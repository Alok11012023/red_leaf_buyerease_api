// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleCostsheetExportsOverhead = null;
var SampleCostsheetExportsOverhead_Cols = 0;
var SampleCostsheetExportsOverhead_Heading_Rows = 0;
var SampleCostsheetExportsOverhead_Records = 0;
var SampleCostsheetExportsOverhead_CSType = 0;
var SampleCostsheetExportsOverhead_ScreenType = 0;

var SampleCostsheetExportsOverhead_ListIndex = -1;
var SampleCostsheetExportsOverhead_OptionID = '';
var SampleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var SampleCostsheetExportsOverhead_Mode = 0;

function SampleCostsheetExportsOverhead_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, iPackCalculation) {

    var sVal;

    SampleCostsheetExportsOverhead_Mode = iMode;
    SampleCostsheetExportsOverhead_ScreenType = iScreenType;
    SampleCostsheetExportsOverhead_CSType = iCsType;
    SampleCostsheetExportsOverhead_OptionID = sOptionID;
    SampleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblSampleCostsheetExportsOverhead = GetObjectByID('SampleCostsheetExportsOverhead_Table');
    }
    // ================================================================================================

    // ============= Constants =========================================================================
    //-- Defaults --//

    // ================================================================================================

    // ============= INTERNAL =========================================================================
    function SampleCostsheetExportsOverhead_SetIndex(iNewIndex) {
        if (iNewIndex >= SampleCostsheetExportsOverhead_Records) return;
        if (iNewIndex == SampleCostsheetExportsOverhead_ListIndex) return;
        SampleCostsheetExportsOverhead_ListIndex = iNewIndex;
        jsTableSelectRow(tblSampleCostsheetExportsOverhead, iNewIndex, SampleCostsheetExportsOverhead_Heading_Rows);
    }
    // ================================================================================================

    function SampleCostsheetExportsOverhead_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblSampleCostsheetExportsOverhead == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    SampleCostsheetExportsOverhead_Cols = 5;

    iRow = SampleCostsheetExportsOverhead_Records;
    objRow = tblSampleCostsheetExportsOverhead.insertRow(iRow);
    SampleCostsheetExportsOverhead_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SampleCostsheetExportsOverhead_Heading_Rows);
    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    for (i = 0; i < SampleCostsheetExportsOverhead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SampleCostsheetExportsOverhead_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentDescr_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentID_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdRowID_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentFormula_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdComponentValueModified_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='hdSeqNo_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' name='chkInclude_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "'" + ((SampleCostsheetExportsOverhead_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + SampleCostsheetExportsOverhead_CSType + ", 1)') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' name='ancParticulars_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='txtRate_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((SampleCostsheetExportsOverhead_Mode > 0) ? " onchange='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + SampleCostsheetExportsOverhead_CSType + ", 1)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:40px;" + (getInteger(iCompFormula) > 0 ? "visibility:hidden;" : "") + " background-color: transparent; text-align: right' />";
                if (getInteger(iCompFormula) < 1) sHTML += "<span class='questions'>&nbsp;%</span>";
                break;
            case 4: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='txtComponentValue_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((SampleCostsheetExportsOverhead_Mode > 0) ? " onchange='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + SampleCostsheetExportsOverhead_CSType + ", 1)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />"
                                + " <br/> <input type='text' name='txtComponentPer_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' id='txtComponentPer_" + SampleCostsheetExportsOverhead_CSType + "_" + iRow + "' "
        			            + " readonly value='" + sComponentPer + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />%";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((SampleCostsheetExportsOverhead_Records == 1) ? 1 :0), 1);

    }   // for
    objRow.setAttribute("onclick", "SampleCostsheetExportsOverhead_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSampleCostsheetExportsOverhead_SelectAll', 'chk', 'visibility', (SampleCostsheetExportsOverhead_Mode > 0 && SampleCostsheetExportsOverhead_Records > SampleCostsheetExportsOverhead_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================

function SampleCostsheetExportsOverhead_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + SampleCostsheetExportsOverhead_CSType, 'chk', IsChecked, SampleCostsheetExportsOverhead_Records, false);
    SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 9, -1);
}

function SampleCostsheetExportsOverhead_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdSampleCostSheet_AddRowDs');
    strIDs = GetValueByID('hdSampleCostSheet_AddRowID');
    SetValueByID('hdSampleCostSheet_AddRowDs', '', ''); SetValueByID('hdSampleCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    // --- Check If Duplicate --------------
    for (i = SampleCostsheetExportsOverhead_Heading_Rows; i < SampleCostsheetExportsOverhead_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + SampleCostsheetExportsOverhead_CSType + '_' + i) == jComponentID) {
            SampleCostsheetExportsOverhead_SetIndex(i);
            SetValueByID('chkInclude_' + SampleCostsheetExportsOverhead_CSType + '_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    SampleCostsheetExportsOverhead_addItem('', SampleCostsheetExportsOverhead_Records - 1, ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, 0, 0,
                        ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), jComponentID,
                        jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + SampleCostsheetExportsOverhead_CSType + '_' + (SampleCostsheetExportsOverhead_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    SampleCostsheetExportsOverhead_SetIndex(SampleCostsheetExportsOverhead_Records - 1);
    SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(SampleCostsheetExportsOverhead_Records - 1, 9, 0);

}

// ================================================================================================
// ========================== Save ================================================================
function SampleCostsheetExportsOverhead_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sCSRowID, sRate, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded;

    for (i = SampleCostsheetExportsOverhead_Heading_Rows; i < SampleCostsheetExportsOverhead_Records; i++) {

        sComponentID = 'hdComponentID_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sRate = 'txtRate_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + SampleCostsheetExportsOverhead_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + SampleCostsheetExportsOverhead_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + '';
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                SampleCostsheetExportsOverhead_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + SampleCostsheetExportsOverhead_CSType;  // Component Type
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