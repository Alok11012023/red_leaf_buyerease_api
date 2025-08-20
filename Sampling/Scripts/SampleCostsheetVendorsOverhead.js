// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleCostsheetVendorsOverhead = null;
var SampleCostsheetVendorsOverhead_Cols = 0;
var SampleCostsheetVendorsOverhead_Heading_Rows = 0;
var SampleCostsheetVendorsOverhead_Records = 0;
var SampleCostsheetVendorsOverhead_CSType = 0;
var SampleCostsheetVendorsOverhead_ScreenType = 0;

var SampleCostsheetVendorsOverhead_ListIndex = -1;
var SampleCostsheetVendorsOverhead_OptionID = '';
var SampleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var SampleCostsheetVendorsOverhead_Mode = 0;

function SampleCostsheetVendorsOverhead_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, iPackCalculation) {

    var sVal;

    SampleCostsheetVendorsOverhead_Mode = iMode;
    SampleCostsheetVendorsOverhead_ScreenType = iScreenType;
    SampleCostsheetVendorsOverhead_CSType = iCsType;
    SampleCostsheetVendorsOverhead_OptionID = sOptionID;
    SampleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblSampleCostsheetVendorsOverhead = GetObjectByID('SampleCostsheetVendorsOverhead_Table');
    }
    // ================================================================================================

    // ============= Constants =========================================================================
    //-- Defaults --//

    // ================================================================================================

    // ============= INTERNAL =========================================================================
    function SampleCostsheetVendorsOverhead_SetIndex(iNewIndex) {
        if (iNewIndex >= SampleCostsheetVendorsOverhead_Records) return;
        if (iNewIndex == SampleCostsheetVendorsOverhead_ListIndex) return;
        SampleCostsheetVendorsOverhead_ListIndex = iNewIndex;
        jsTableSelectRow(tblSampleCostsheetVendorsOverhead, iNewIndex, SampleCostsheetVendorsOverhead_Heading_Rows);
    }
    // ================================================================================================

    function SampleCostsheetVendorsOverhead_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblSampleCostsheetVendorsOverhead == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    SampleCostsheetVendorsOverhead_Cols = 5;

    iRow = SampleCostsheetVendorsOverhead_Records;
    objRow = tblSampleCostsheetVendorsOverhead.insertRow(iRow);
    SampleCostsheetVendorsOverhead_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SampleCostsheetVendorsOverhead_Heading_Rows);

    for (i = 0; i < SampleCostsheetVendorsOverhead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SampleCostsheetVendorsOverhead_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdComponentDescr_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdComponentID_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdRowID_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdComponentFormula_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdComponentValueModified_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='hdSeqNo_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' name='chkInclude_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "'" + ((SampleCostsheetVendorsOverhead_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + SampleCostsheetVendorsOverhead_CSType + ", -1)') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' name='ancParticulars_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='txtRate_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((SampleCostsheetVendorsOverhead_Mode > 0) ? " onchange='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + (iRow) + "," + SampleCostsheetVendorsOverhead_CSType + ", 0)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:40px;" + (getInteger(iCompFormula) > 0 ? "visibility:hidden;" : "") + " background-color: transparent; text-align: right' />";
                if (getInteger(iCompFormula) < 1) sHTML += "<span class='questions'>&nbsp;%</span>";
                break;
            case 4: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='txtComponentValue_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((SampleCostsheetVendorsOverhead_Mode > 0) ? " onchange='SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + SampleCostsheetVendorsOverhead_CSType + ", 1)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />"
                                + " <br/> <input type='text' name='txtComponentPer_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' id='txtComponentPer_" + SampleCostsheetVendorsOverhead_CSType + "_" + iRow + "' "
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
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((SampleCostsheetVendorsOverhead_Records == 1) ? 1 : 0), 1);

    }   // for
    objRow.setAttribute("onclick", "SampleCostsheetVendorsOverhead_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSampleCostsheetVendorsOverhead_SelectAll', 'chk', 'visibility', (SampleCostsheetVendorsOverhead_Mode > 0 && SampleCostsheetVendorsOverhead_Records > SampleCostsheetVendorsOverhead_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================

function SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(jIdx, jCSType, jCallFrom) {
    var sComponentID, sRate, sComponentFormula, sComponentValueModified, sComponentValue, sIsIncluded;
    var iCS, jBaseValue, jComponentValue = 0, jTComponentValue = 0, iStartIndex, iLastIndex;

    if (GetObjectByID('txtCSDirectCostPerUnit')) {
        jBaseValue = getNumeric(GetValueByID('txtCSDirectCostPerUnit'));
    }
    else {
        jBaseValue = getNumeric(GetValueByID('txtCSCost1')) + getNumeric(GetValueByID('txtCSCost2'));
    }

     if (jCSType == 9)
        jBaseValue = getNumeric(GetValueByID('txtCSCostPerUnit'));

     if (jCSType == 1) {
         iStartIndex = SampleCostsheetMaterial_Heading_Rows;
         iLastIndex = SampleCostsheetMaterial_Records;
     } 
     
     if (jCSType == 2) {
         iStartIndex = SampleCostsheetProduction_Heading_Rows;
         iLastIndex = SampleCostsheetProduction_Records;
     }
     
     if (jCSType == 8) {
         iStartIndex = SampleCostsheetVendorsOverhead_Heading_Rows;
         iLastIndex = SampleCostsheetVendorsOverhead_Records;
     } 
     
     if (jCSType == 9) {
         iStartIndex = SampleCostsheetExportsOverhead_Heading_Rows;
         iLastIndex = SampleCostsheetExportsOverhead_Records;
     }
//     if (GetObjectByID('txtCSFreightTotal')) {
//         jBaseValue += getNumeric(GetValueByID('txtCSFreightTotal'));
//     }
     for (iCS = iStartIndex; iCS < iLastIndex; iCS++) {
         sComponentID = 'hdComponentID_' + jCSType + '_' + iCS;
         sRate = 'txtRate_' + jCSType + '_' + iCS;
         sComponentFormula = 'hdComponentFormula_' + jCSType + '_' + iCS;
         sComponentValueModified = 'hdComponentValueModified_' + jCSType + '_' + iCS;
         sComponentValue = 'txtComponentValue_' + jCSType + '_' + iCS;
         sIsIncluded = 'chkInclude_' + jCSType + '_' + iCS;

         if (GetValueByID(sIsIncluded, 'chk')) {
             if (jCallFrom >= 0 && iCS == jIdx) SetValueByID(sComponentValueModified, '', jCallFrom);
             //AC Brother Export OverHead not Calculate Old Condition getNumeric(GetValueByID(sComponentValueModified)) < 1  By Deepak(02Jan2015)
             if (getNumeric(GetValueByID(sComponentFormula)) < 1 && getNumeric(GetValueByID(sComponentValueModified)) <= 1) {
                 SetValueByID(sRate, '', getNumeric(GetValueByID(sRate)));
                 //  SetValueByID(sComponentValue, '', roundfloat(jBaseValue * getNumeric(GetValueByID(sRate))) / 100, 2);
                 SetValueByID(sComponentValue, '', roundfloat((jBaseValue * 100) / (100 - getNumeric(GetValueByID(sRate))) - jBaseValue, 2)); // By Anoop Rai 20-Sep-2016
             }
             else SetValueByID(sComponentValue, '', getNumeric(GetValueByID(sComponentValue)));
             SetAttributeByID(sComponentValue, '', 'fontWeight', (getNumeric(GetValueByID(sComponentValueModified))) > 0 ? "Bold" : "");
             jTComponentValue += getNumeric(GetValueByID(sComponentValue));
             jBaseValue += getNumeric(GetValueByID(sComponentValue));
         }
     }

    jTComponentValue = roundfloat(jTComponentValue, 2);
    jBaseValue = roundfloat(jBaseValue, 2);

    if (jCSType == 8) {
        SetValueByID('txtCSCost8', '', jTComponentValue);
        SetValueByID('txtCSCostPerUnit', '', jBaseValue);
    }
    else if (jCSType == 9) {
    SetValueByID('txtCSCost9', '', jTComponentValue);
    SetValueByID('txtCSPricePerUnit', '', jBaseValue);
    SetValueByID('txtCSPricePerUnit2', '', GetValueByID('txtCSPricePerUnit'));
    }

    if (jCSType < 9) SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 9, -1);
    SampleCostsheetSellingPrice_CalcComputedPrice();
    CalcFreight();
}

function SampleCostsheetVendorsOverhead_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + SampleCostsheetVendorsOverhead_CSType, 'chk', IsChecked, SampleCostsheetVendorsOverhead_Records, false);
    SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 8, -1);
}

function SampleCostsheetVendorsOverhead_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdSampleCostSheet_AddRowDs');
    strIDs = GetValueByID('hdSampleCostSheet_AddRowID');
    SetValueByID('hdSampleCostSheet_AddRowDs', '', ''); SetValueByID('hdSampleCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    // --- Check If Duplicate --------------
    for (i = SampleCostsheetVendorsOverhead_Heading_Rows; i < SampleCostsheetVendorsOverhead_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + SampleCostsheetVendorsOverhead_CSType + '_' + i) == jComponentID) {
            SampleCostsheetVendorsOverhead_SetIndex(i);
            SetValueByID('chkInclude_' + SampleCostsheetVendorsOverhead_CSType + '_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    SampleCostsheetVendorsOverhead_addItem('', SampleCostsheetVendorsOverhead_Records - 1, ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, 0, 0,
                        ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), jComponentID,
                        jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + SampleCostsheetVendorsOverhead_CSType + '_' + (SampleCostsheetVendorsOverhead_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    SampleCostsheetVendorsOverhead_SetIndex(SampleCostsheetVendorsOverhead_Records - 1);
    SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(SampleCostsheetVendorsOverhead_Records - 1, 8, 0);
}

// ================================================================================================
// ========================== Save ================================================================
function SampleCostsheetVendorsOverhead_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sCSRowID, sRate, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded;

    for (i = SampleCostsheetVendorsOverhead_Heading_Rows; i < SampleCostsheetVendorsOverhead_Records; i++) {

        sComponentID = 'hdComponentID_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sRate = 'txtRate_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + SampleCostsheetVendorsOverhead_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + '';
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                SampleCostsheetVendorsOverhead_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + SampleCostsheetVendorsOverhead_CSType;  // Component Type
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
