// ============= Constants ========================================================================
//------ Constants ------//
var tblExportsOverhead = null;
var ExportsOverhead_Cols = 0;
var ExportsOverhead_Heading_Rows = 0;
var ExportsOverhead_Records = 0;
var ExportsOverhead_CSType = 0;
var ExportsOverhead_ScreenType = 0;

var ExportsOverhead_ListIndex = -1;
var ExportsOverhead_OptionID = '';
var StyleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var ExportsOverhead_Mode = 0;

function ExportsOverhead_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID) {

    var sVal;

    ExportsOverhead_Mode = iMode;
    ExportsOverhead_ScreenType = iScreenType;
    ExportsOverhead_CSType = iCsType;
    ExportsOverhead_OptionID = sOptionID;
    StyleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblExportsOverhead = GetObjectByID('ExportsOverhead_Table');
    }
    // ================================================================================================

    // ============= Constants =========================================================================
    //-- Defaults --//

    // ================================================================================================

    // ============= INTERNAL =========================================================================
    function ExportsOverhead_SetIndex(iNewIndex) {
        if (iNewIndex >= ExportsOverhead_Records) return;
        if (iNewIndex == ExportsOverhead_ListIndex) return;
        ExportsOverhead_ListIndex = iNewIndex;
        jsTableSelectRow(tblExportsOverhead, iNewIndex, ExportsOverhead_Heading_Rows);
    }
    // ================================================================================================

    function ExportsOverhead_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr,
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight,sVenID, sVenName, iCheckDuplicate) {

    if (tblExportsOverhead == null) return;

    if (iCheckDuplicate != undefined && iCheckDuplicate == 1 && ExportsOverhead_IsDuplicate(sCompID) == true)
        return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    ExportsOverhead_Cols = 5;

    iRow = ExportsOverhead_Records;
    objRow = tblExportsOverhead.insertRow(iRow);
    ExportsOverhead_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ExportsOverhead_Heading_Rows);

    for (i = 0; i < ExportsOverhead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ExportsOverhead_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdComponentDescr_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdComponentID_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdRowID_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdComponentFormula_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdComponentValueModified_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + ExportsOverhead_CSType + "_" + iRow + "' id='hdSeqNo_" + ExportsOverhead_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + ExportsOverhead_CSType + "_" + iRow + "' name='chkInclude_" + ExportsOverhead_CSType + "_" + iRow + "'" + ((ExportsOverhead_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='VendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + ExportsOverhead_CSType + ", 0)') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + ExportsOverhead_CSType + "_" + iRow + "' name='ancParticulars_" + ExportsOverhead_CSType + "_" + iRow + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + ExportsOverhead_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + ExportsOverhead_CSType + "_" + iRow + "' id='txtRate_" + ExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((ExportsOverhead_Mode > 0) ? " onchange='VendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + ExportsOverhead_CSType + ", 0)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:40px;" + (getInteger(iCompFormula) > 0 ? "visibility:hidden;" : "") + " background-color: transparent; text-align: right' />";
                if (getInteger(iCompFormula) < 1) sHTML += "<span class='questions'>&nbsp;%</span>";
                break;
            case 4: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + ExportsOverhead_CSType + "_" + iRow + "' id='txtComponentValue_" + ExportsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((ExportsOverhead_Mode > 0) ? " onchange='VendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + ExportsOverhead_CSType + ", 0)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((ExportsOverhead_Records == 1) ? 1 :0), 1);

    }   // for
    objRow.setAttribute("onclick", "ExportsOverhead_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkExportsOverhead_SelectAll', 'chk', 'visibility', (ExportsOverhead_Mode > 0 && ExportsOverhead_Records > ExportsOverhead_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================

function ExportsOverhead_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + ExportsOverhead_CSType, 'chk', IsChecked, ExportsOverhead_Records, false);
    VendorsOverhead_CalcOverheadsComponentValue(0, 9, -1);
}

function ExportsOverhead_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdOverHead_AddRowDs');
    strIDs = GetValueByID('hdOverHead_AddRowID');
    SetValueByID('hdOverHead_AddRowDs', '', ''); SetValueByID('hdOverHead_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    if (ExportsOverhead_IsDuplicate(jComponentID) == true)
        return;

//    // --- Check If Duplicate --------------
//    for (i = ExportsOverhead_Heading_Rows; i < ExportsOverhead_Records; i++) {

//        // Validate Duplicacy
//        if (GetValueByID('hdComponentID_' + ExportsOverhead_CSType + '_' + i) == jComponentID) {
//            ExportsOverhead_SetIndex(i);
//            SetValueByID('chkInclude_' + ExportsOverhead_CSType + '_' + i, 'chk', true);
//            return;
//        }
//    }

    // --- Insert Row ----------------------
     ExportsOverhead_addItem('', ExportsOverhead_Records - 1, ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, 0, 0,
                        ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), 
                        jComponentID, jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + ExportsOverhead_CSType + '_' + (ExportsOverhead_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    ExportsOverhead_SetIndex(ExportsOverhead_Records - 1);
    VendorsOverhead_CalcOverheadsComponentValue(ExportsOverhead_Records - 1, 9, 0);

}

function ExportsOverhead_IsDuplicate(jComponentID) {
    // --- Check If Duplicate --------------
    for (i = ExportsOverhead_Heading_Rows; i < ExportsOverhead_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + ExportsOverhead_CSType + '_' + i) == jComponentID) {
            ExportsOverhead_SetIndex(i);
            SetValueByID('chkInclude_' + ExportsOverhead_CSType + '_' + i, 'chk', true);
            return true;
        }
    }
    return false;
}

// ================================================================================================
// ========================== Save ================================================================
function ExportsOverhead_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sCSRowID, sRate, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded;

    for (i = ExportsOverhead_Heading_Rows; i < ExportsOverhead_Records; i++) {

        sComponentID = 'hdComponentID_' + ExportsOverhead_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + ExportsOverhead_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + ExportsOverhead_CSType + '_' + i;
        sRate = 'txtRate_' + ExportsOverhead_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + ExportsOverhead_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + ExportsOverhead_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + ExportsOverhead_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + ExportsOverhead_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + '';
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                ExportsOverhead_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + ExportsOverhead_CSType;  // Component Type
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