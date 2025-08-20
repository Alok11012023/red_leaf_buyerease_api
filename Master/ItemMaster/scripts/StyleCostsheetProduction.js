// ============= Constants ========================================================================
//------ Constants ------//
var tblStyleCostsheetProduction = null;
var StyleCostsheetProduction_Cols = 0;
var StyleCostsheetProduction_Heading_Rows = 0;
var StyleCostsheetProduction_Records = 0;
var StyleCostsheetProduction_CSType = 0;
var StyleCostsheetProduction_ScreenType = 0;

var StyleCostsheetProduction_ListIndex = -1;
var StyleCostsheetProduction_OptionID = '';
var StyleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var StyleCostsheetProduction_Mode = 0;

function StyleCostsheetProduction_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID) {

    var sVal;

    StyleCostsheetProduction_Mode = iMode;
    StyleCostsheetProduction_ScreenType = iScreenType;
    StyleCostsheetProduction_CSType = iCsType;
    StyleCostsheetProduction_OptionID = sOptionID;
    StyleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblStyleCostsheetProduction = GetObjectByID('StyleCostsheetProduction_Table');

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr."
           + "|<input type='checkBox' name='chkStyleCostsheetProduction_SelectAll' id='chkStyleCostsheetProduction_SelectAll' onclick='StyleCostsheetProduction_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Process|Capacity<br />/day|Rate|Unit|Value";

    StyleCostsheetProduction_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function StyleCostsheetProduction_SetIndex(iNewIndex) {
    if (iNewIndex >= StyleCostsheetProduction_Records) return;
    if (iNewIndex == StyleCostsheetProduction_ListIndex) return;
    StyleCostsheetProduction_ListIndex = iNewIndex;
    jsTableSelectRow(tblStyleCostsheetProduction, iNewIndex, StyleCostsheetProduction_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StyleCostsheetProduction_putHeading(sHeading) {
    if (tblStyleCostsheetProduction == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblStyleCostsheetProduction.rows[0];
    if (objRow == undefined) {
        objRow = tblStyleCostsheetProduction.insertRow(StyleCostsheetProduction_Records);
        StyleCostsheetProduction_Records++;
    }
    StyleCostsheetProduction_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    StyleCostsheetProduction_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "78%" : "5%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1) , 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function StyleCostsheetProduction_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
    sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
    sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sComponentPer) {

    if (tblStyleCostsheetProduction == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    iRow = StyleCostsheetProduction_Records;
    objRow = tblStyleCostsheetProduction.insertRow(iRow);
    StyleCostsheetProduction_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - StyleCostsheetProduction_Heading_Rows);
    if (sComponentPer == undefined || (sComponentPer == NaN)) sComponentPer = 0;
    for (i = 0; i < StyleCostsheetProduction_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - StyleCostsheetProduction_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentDescr_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentID_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdRowID_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentFormula_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentValueModified_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='hdSeqNo_" + StyleCostsheetProduction_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + StyleCostsheetProduction_CSType + "_" + iRow + "' name='chkInclude_" + StyleCostsheetProduction_CSType + "_" + iRow + "'" + ((StyleCostsheetProduction_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='StyleCostsheetProduction_CalcLabourCost()') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + StyleCostsheetProduction_CSType + "_" + iRow + "' name='ancParticulars_" + StyleCostsheetProduction_CSType + "_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + StyleCostsheetProduction_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                break;
            case 3: 			     // Particulars
                sHTML = "<input type='text' name='txtNumVal1_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='txtNumVal1_" + StyleCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetProduction_Mode > 0) ? " onchange='StyleCostsheetProduction_CalcLabourComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			            + " value='" + iNumVal1 + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 4: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='txtRate_" + StyleCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetProduction_Mode > 0) ? " onchange='StyleCostsheetProduction_CalcLabourComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 5: 			// Consumption
                sHTML = jsBuildComboString("cboUnit_" + StyleCostsheetProduction_CSType + "_" + iRow, "pc~0|hr~1", iCompFormula, StyleCostsheetProduction_Mode, '40px', true, "onchange=StyleCostsheetProduction_CalcLabourComponentValue(" + iRow + ",true)");
                sHTML += "<input type='text' name='txtConsumption_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='txtConsumption_" + StyleCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetProduction_Mode > 0 && getInteger(iCompFormula) == 1) ? "" : " readonly ") + " "
        			            + " value='" + (getInteger(iCompFormula) == 1 ? sConsumption : 1) + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " onchange='StyleCostsheetProduction_CalcLabourComponentValue(" + iRow + ",true)'  " 
                                + " style='width:50px; background-color: transparent; text-align: right' />";
                break;
            case 6: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='txtComponentValue_" + StyleCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((StyleCostsheetProduction_Mode > 0) ? " onchange='StyleCostsheetProduction_CalcLabourComponentValue(" + iRow + ",false)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />"
                               + "<br/><input type='text' name='txtComponentPer_" + StyleCostsheetProduction_CSType + "_" + iRow + "' id='txtComponentPer_" + StyleCostsheetProduction_CSType + "_" + iRow + "' "
        			           + " readonly value='" + sComponentPer + "' maxlength='10' class='InputBorder questext2' "
        			           + " style='width:30px; background-color: transparent; text-align: right' />%";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "78%" : "5%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1) , 0, 1);

    }   // for
    objRow.setAttribute("onclick", "StyleCostsheetProduction_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkStyleCostsheetProduction_SelectAll', 'chk', 'visibility', (StyleCostsheetProduction_Mode > 0 && StyleCostsheetProduction_Records > StyleCostsheetProduction_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function StyleCostsheetProduction_CalcLabourCost() {
    var iCS, jTotalCost = 0;
    for (i = StyleCostsheetProduction_Heading_Rows; i < StyleCostsheetProduction_Records; i++) {
        if (GetValueByID('chkInclude_' + StyleCostsheetProduction_CSType + '_' + i, 'chk')) {
            jTotalCost += getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + i));
        }

        SetValueByID('txtCSCost2', '', jTotalCost);
        SetAttributeByID('txtCSCost2', '', 'readOnly', jTotalCost > 0);

    }
    CalcStyleCSCost(2);
}

function StyleCostsheetProduction_CalcLabourComponentValue(jIdx, jForce) {
    var jComponentValue = 0, sRate, sCompFormula, sUnit, sConsumption;

    sRate = 'txtRate_' + StyleCostsheetProduction_CSType + '_' + jIdx;
    sCompFormula = 'hdComponentFormula_' + StyleCostsheetProduction_CSType + '_' + jIdx;
    sUnit = 'cboUnit_' + StyleCostsheetProduction_CSType + '_' + jIdx;
    sConsumption = 'txtConsumption_' + StyleCostsheetProduction_CSType + '_' + jIdx;
    
    SetValueByID(sRate, '', getNumeric(GetValueByID(sRate)));
    SetValueByID(sCompFormula, '', getNumeric(GetValueByID(sUnit)));

    if (GetValueByID(sCompFormula) > 0) {
        SetValueByID(sConsumption, '', getNumeric(GetValueByID(sConsumption)));
        SetAttributeByID(sConsumption, '', 'readOnly', false);
    }
    else {
        SetValueByID(sConsumption, '', 1);
        SetAttributeByID(sConsumption, '', 'readOnly', true);
    }

    jComponentValue = roundfloat(getNumeric(GetValueByID(sConsumption)) * getNumeric(GetValueByID(sRate)), 2);
    if (jForce) {
        SetValueByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + jIdx, '', jComponentValue);
        SetValueByID('hdComponentValueModified_' + StyleCostsheetProduction_CSType + '_' + jIdx, '', 0);
    }
    else {
        SetValueByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + jIdx, '', getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + jIdx)));
        SetValueByID('hdComponentValueModified_' + StyleCostsheetProduction_CSType + '_' + jIdx, '',
                        ((getNumeric(GetValueByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + jIdx)) == jComponentValue) ? 0 : 1));
    }

    SetAttributeByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + jIdx, '', 'fontWeight',
                        (getNumeric(GetValueByID('hdComponentValueModified_' + StyleCostsheetProduction_CSType + '_' + jIdx)) > 0 ? "Bold" : ""));

    StyleCostsheetProduction_CalcLabourCost();
}

function StyleCostsheetProduction_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + StyleCostsheetProduction_CSType, 'chk', IsChecked, StyleCostsheetProduction_Records, false);
    StyleCostsheetProduction_CalcLabourCost();
}

function StyleCostsheetProduction_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;
    
    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdStyleCostSheet_AddRowDs');
    strIDs = GetValueByID('hdStyleCostSheet_AddRowID');
    SetValueByID('hdStyleCostSheet_AddRowDs', '', ''); SetValueByID('hdStyleCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];
    
        // --- Check If Duplicate --------------
    for (i = StyleCostsheetProduction_Heading_Rows; i < StyleCostsheetProduction_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + StyleCostsheetProduction_CSType + '_' + i) == jComponentID) {
            StyleCostsheetProduction_SetIndex(i);
            SetValueByID('chkInclude_' + StyleCostsheetProduction_CSType + '_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    StyleCostsheetProduction_addItem('', StyleCostsheetProduction_Records - 1, 0, 0, 0, 0, 0, 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), 
                  jComponentID, jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + (StyleCostsheetProduction_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    StyleCostsheetProduction_SetIndex(StyleCostsheetProduction_Records - 1);
    StyleCostsheetProduction_CalcLabourCost();
}

// ================================================================================================
// ========================== Save ================================================================
function StyleCostsheetProduction_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sAddOnInfo, sCSRowID, sRate, sConsumption, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded, sNumVal1;

    for (i = StyleCostsheetProduction_Heading_Rows; i < StyleCostsheetProduction_Records; i++) {

        sComponentID = 'hdComponentID_' + StyleCostsheetProduction_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + StyleCostsheetProduction_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + StyleCostsheetProduction_CSType + '_' + i;
        sRate = 'txtRate_' + StyleCostsheetProduction_CSType + '_' + i;
        sConsumption = 'txtConsumption_' + StyleCostsheetProduction_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + StyleCostsheetProduction_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + StyleCostsheetProduction_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + StyleCostsheetProduction_CSType + '_' + i;
        sAddOnInfo = 'txtAddOnInfo_' + StyleCostsheetProduction_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + StyleCostsheetProduction_CSType + '_' + i;
        sNumVal1 = 'txtNumVal1_' + StyleCostsheetProduction_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + GetValueByID(sAddOnInfo);
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                StyleCostsheetProduction_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + StyleCostsheetProduction_CSType;  // Component Type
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
        str += GetValueByID(sAddOnInfo);

        str += jFldSep;            // NumVal1
        str += GetValueByID(sNumVal1);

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
