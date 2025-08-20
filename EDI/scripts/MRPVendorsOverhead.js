// ============= Constants ========================================================================
//------ Constants ------//
var tblVendorsOverhead = null;
var VendorsOverhead_Cols = 0;
var VendorsOverhead_Heading_Rows = 0;
var VendorsOverhead_Records = 0;
var VendorsOverhead_CSType = 0;
var VendorsOverhead_ScreenType = 0;

var VendorsOverhead_ListIndex = -1;
var VendorsOverhead_OptionID = '';
var StyleCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var VendorsOverhead_Mode = 0;

function VendorsOverhead_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID) {

    var sVal;

    VendorsOverhead_Mode = iMode;
    VendorsOverhead_ScreenType = iScreenType;
    VendorsOverhead_CSType = iCsType;
    VendorsOverhead_OptionID = sOptionID;
    StyleCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblVendorsOverhead = GetObjectByID('VendorsOverhead_Table');
    }
    // ================================================================================================

    // ============= Constants =========================================================================
    //-- Defaults --//

    // ================================================================================================

    // ============= INTERNAL =========================================================================
    function VendorsOverhead_SetIndex(iNewIndex) {
        if (iNewIndex >= VendorsOverhead_Records) return;
        if (iNewIndex == VendorsOverhead_ListIndex) return;
        VendorsOverhead_ListIndex = iNewIndex;
        jsTableSelectRow(tblVendorsOverhead, iNewIndex, VendorsOverhead_Heading_Rows);
    }
    // ================================================================================================

    function VendorsOverhead_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr, 
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, sVenID, sVenName, iCheckDuplicate) {

    if (tblVendorsOverhead == null) return;

    if (iCheckDuplicate != undefined && iCheckDuplicate == 1 && VendorsOverhead_IsDuplicate(sCompID) == true)
        return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;

    VendorsOverhead_Cols = 5;

    iRow = VendorsOverhead_Records;
    objRow = tblVendorsOverhead.insertRow(iRow);
    VendorsOverhead_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - VendorsOverhead_Heading_Rows);

    for (i = 0; i < VendorsOverhead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - VendorsOverhead_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdComponentDescr_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdComponentID_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdRowID_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdComponentFormula_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdComponentValueModified_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + VendorsOverhead_CSType + "_" + iRow + "' id='hdSeqNo_" + VendorsOverhead_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + VendorsOverhead_CSType + "_" + iRow + "' name='chkInclude_" + VendorsOverhead_CSType + "_" + iRow + "'" + ((VendorsOverhead_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='VendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + VendorsOverhead_CSType + ", -1)') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + VendorsOverhead_CSType + "_" + iRow + "' name='ancParticulars_" + VendorsOverhead_CSType + "_" + iRow + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + VendorsOverhead_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + VendorsOverhead_CSType + "_" + iRow + "' id='txtRate_" + VendorsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((VendorsOverhead_Mode > 0) ? " onchange='VendorsOverhead_CalcOverheadsComponentValue(" + (iRow) + "," + VendorsOverhead_CSType + ", 0)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:40px;" + (getInteger(iCompFormula) > 0 ? "visibility:hidden;" : "") + " background-color: transparent; text-align: right' />";
                if (getInteger(iCompFormula) < 1) sHTML += "<span class='questions'>&nbsp;%</span>";
                break;
            case 4: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + VendorsOverhead_CSType + "_" + iRow + "' id='txtComponentValue_" + VendorsOverhead_CSType + "_" + iRow + "' "
        			            + " " + ((VendorsOverhead_Mode > 0) ? " onchange='VendorsOverhead_CalcOverheadsComponentValue(" + iRow + "," + VendorsOverhead_CSType + ", 1)' " : " readonly ") + " "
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
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((VendorsOverhead_Records == 1) ? 1 : 0), 1);

    }   // for
    objRow.setAttribute("onclick", "VendorsOverhead_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkVendorsOverhead_SelectAll', 'chk', 'visibility', (VendorsOverhead_Mode > 0 && VendorsOverhead_Records > VendorsOverhead_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================

function VendorsOverhead_CalcOverheadsComponentValue(jIdx, jCSType, jCallFrom) {
    var sComponentID, sRate, sComponentFormula, sComponentValueModified, sComponentValue, sIsIncluded;
    var iCS, jBaseValue, jComponentValue = 0, jTComponentValue = 0, iStartIndex, iLastIndex;

    if (GetObjectByID('txtCSDirectCostPerUnit')) {
        jBaseValue = getNumeric(GetValueByID('txtCSDirectCostPerUnit'));
    }
    else {
        jBaseValue = getNumeric(GetValueByID('txtCSCost1')) + getNumeric(GetValueByID('txtCSCost2'));
        jBaseValue += getNumeric(GetValueByID('txtCSCost_02'));
        jBaseValue += getNumeric(GetValueByID('txtCSCost_12'));
        jBaseValue += getNumeric(GetValueByID('txtCSCost_71'));
        jBaseValue += getNumeric(GetValueByID('txtCSCost_11'));
    }

     if (jCSType == 9)
        jBaseValue = getNumeric(GetValueByID('txtCSCostPerUnit'));

     if (jCSType == 1) {
         iStartIndex = StyleCostsheetMaterial_Heading_Rows;
         iLastIndex = StyleCostsheetMaterial_Records;
     } 
     
     if (jCSType == 2) {
         iStartIndex = StyleCostsheetProduction_Heading_Rows;
         iLastIndex = StyleCostsheetProduction_Records;
     }
     
     if (jCSType == 8) {
         iStartIndex = VendorsOverhead_Heading_Rows;
         iLastIndex = VendorsOverhead_Records;
     } 
     
     if (jCSType == 9) {
         iStartIndex = ExportsOverhead_Heading_Rows;
         iLastIndex = ExportsOverhead_Records;
     }
    
     for (iCS = iStartIndex; iCS < iLastIndex; iCS++) {
         sComponentID = 'hdComponentID_' + jCSType + '_' + iCS;
         sRate = 'txtRate_' + jCSType + '_' + iCS;
         sComponentFormula = 'hdComponentFormula_' + jCSType + '_' + iCS;
         sComponentValueModified = 'hdComponentValueModified_' + jCSType + '_' + iCS;
         sComponentValue = 'txtComponentValue_' + jCSType + '_' + iCS;
         sIsIncluded = 'chkInclude_' + jCSType + '_' + iCS;

         if (GetValueByID(sIsIncluded, 'chk')) {
             if (jCallFrom >= 0 && iCS == jIdx) SetValueByID(sComponentValueModified, '', jCallFrom);
             if (getNumeric(GetValueByID(sComponentFormula)) < 1 && getNumeric(GetValueByID(sComponentValueModified)) < 1) {
                 SetValueByID(sRate, '', getNumeric(GetValueByID(sRate)));
                 SetValueByID(sComponentValue, '', roundfloat(jBaseValue * getNumeric(GetValueByID(sRate))) / 100, 2);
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
        SetValueByID('txtTotalMRPCost', '', jBaseValue);
    }
    else if (jCSType == 9) {
        SetValueByID('txtCSCost9', '', jTComponentValue);

        SetValueByID('txtCSPricePerUnit', '', jBaseValue);
        SetValueByID('txtTotalMRPCost', '', jBaseValue);
    SetValueByID('txtCSPricePerUnit2', '', GetValueByID('txtCSPricePerUnit'));
    }

    if (jCSType < 9) VendorsOverhead_CalcOverheadsComponentValue(0, 9, -1);
    CalculateProfitability();
}

function VendorsOverhead_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + VendorsOverhead_CSType, 'chk', IsChecked, VendorsOverhead_Records, false);
    VendorsOverhead_CalcOverheadsComponentValue(0, 8, -1);
}

function VendorsOverhead_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdOverHead_AddRowDs');
    strIDs = GetValueByID('hdOverHead_AddRowID');
    SetValueByID('hdOverHead_AddRowDs', '', ''); SetValueByID('hdOverHead_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    if (VendorsOverhead_IsDuplicate(jComponentID) == true)
        return;

//    // --- Check If Duplicate --------------
//    for (i = VendorsOverhead_Heading_Rows; i < VendorsOverhead_Records; i++) {

//        // Validate Duplicacy
//        if (GetValueByID('hdComponentID_' + VendorsOverhead_CSType + '_' + i) == jComponentID) {
//            VendorsOverhead_SetIndex(i);
//            SetValueByID('chkInclude_' + VendorsOverhead_CSType + '_' + i, 'chk', true);
//            return;
//        }
//    }

    // --- Insert Row ----------------------
    VendorsOverhead_addItem('', VendorsOverhead_Records - 1, ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, 0, 0,
                        ((arrIDs.length > 3) ? getInteger(arrIDs[3]) : 0), 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0),
                        jComponentID, jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + VendorsOverhead_CSType + '_' + (VendorsOverhead_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    VendorsOverhead_SetIndex(VendorsOverhead_Records - 1);
    VendorsOverhead_CalcOverheadsComponentValue(VendorsOverhead_Records - 1, 8, 0);
}

function VendorsOverhead_IsDuplicate(jComponentID) {
    // --- Check If Duplicate --------------
    for (i = VendorsOverhead_Heading_Rows; i < VendorsOverhead_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + VendorsOverhead_CSType + '_' + i) == jComponentID) {
            VendorsOverhead_SetIndex(i);
            SetValueByID('chkInclude_' + VendorsOverhead_CSType + '_' + i, 'chk', true);
            return true;
        }
    }
    return false;
}

// ================================================================================================
// ========================== Save ================================================================
function VendorsOverhead_Save() {
    
    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sCSRowID, sRate, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded;

    for (i = VendorsOverhead_Heading_Rows; i < VendorsOverhead_Records; i++) {

        sComponentID = 'hdComponentID_' + VendorsOverhead_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + VendorsOverhead_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + VendorsOverhead_CSType + '_' + i;
        sRate = 'txtRate_' + VendorsOverhead_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + VendorsOverhead_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + VendorsOverhead_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + VendorsOverhead_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + VendorsOverhead_CSType + '_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + '';
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                VendorsOverhead_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + VendorsOverhead_CSType;  // Component Type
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
