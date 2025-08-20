// ============= Constants ========================================================================
//------ Constants ------//
var tblMRPCostsheetProduction = null;
var MRPCostsheetProduction_Cols = 0;
var MRPCostsheetProduction_Heading_Rows = 0;
var MRPCostsheetProduction_Records = 0;
var MRPCostsheetProduction_CSType = 0;
var MRPCostsheetProduction_ScreenType = 0;
var MRPCostsheetProduction_ListIndex = -1;
var MRPCostsheetProduction_OptionID = '';
var MRPCostsheetMaterial_IsBOMColorSizeApplicability = 0;
var MRPCostsheetProduction_Mode = 0;

function MRPCostsheetProduction_setVars(iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, iPackCalculation) {

    var sVal;

    MRPCostsheetProduction_Mode = iMode;
    MRPCostsheetProduction_ScreenType = iScreenType;
    MRPCostsheetProduction_CSType = iCsType;
    MRPCostsheetProduction_OptionID = sOptionID;
    MRPCostsheetMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;

    tblMRPCostsheetProduction = GetObjectByID('Production_Table');

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr."
           + "|<input type='checkBox' name='chkMRPCostsheetProduction_SelectAll' id='chkMRPCostsheetProduction_SelectAll' onclick='MRPCostsheetProduction_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Process|Input Material|Output Material|Capacity<br />/day|Rate|Unit|Value|Job Worker Ref.";

    MRPCostsheetProduction_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function MRPCostsheetProduction_SetIndex(iNewIndex) {
    if (iNewIndex >= MRPCostsheetProduction_Records) return;
    if (iNewIndex == MRPCostsheetProduction_ListIndex) return;
    MRPCostsheetProduction_ListIndex = iNewIndex;
    jsTableSelectRow(tblMRPCostsheetProduction, iNewIndex, MRPCostsheetProduction_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MRPCostsheetProduction_putHeading(sHeading) {
    if (tblMRPCostsheetProduction == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblMRPCostsheetProduction.rows[0];
    if (objRow == undefined) {
        objRow = tblMRPCostsheetProduction.insertRow(MRPCostsheetProduction_Records);
        MRPCostsheetProduction_Records++;
    }
    MRPCostsheetProduction_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    MRPCostsheetProduction_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1 || i == 2) ? "1%" : ((i == 3 || i == 4) ? "15%" : "5%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1) , 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function MRPCostsheetProduction_addItem(sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr,
    sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
    sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, iJobWorker, sJobWorkerName, iCheckDuplicate) {

    if (tblMRPCostsheetProduction == null) return;

    if (iCheckDuplicate != undefined && iCheckDuplicate == 1) {
        if (MRPCostsheetProduction_IsDuplicate(sCompID) == true)
            return;
    }

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor;
    if (sJobWorkerName == undefined || sJobWorkerName == null) sJobWorkerName = '';
    iRow = MRPCostsheetProduction_Records;
    objRow = tblMRPCostsheetProduction.insertRow(iRow);
    MRPCostsheetProduction_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - MRPCostsheetProduction_Heading_Rows);

    for (i = 0; i < MRPCostsheetProduction_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - MRPCostsheetProduction_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdComponentDescr_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentDescr_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + sCompDescr + "' />"
                	    + "<input type='hidden' name='hdComponentID_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentID_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + sCompID + "' />"
                	    + "<input type='hidden' name='hdRowID_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdRowID_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + sRowID + "' />"
                	    + "<input type='hidden' name='hdComponentFormula_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentFormula_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + iCompFormula + "' />"
                	    + "<input type='hidden' name='hdComponentValueModified_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdComponentValueModified_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + iCompValueModified + "' />"
                        + "<input type='hidden' name='hdSeqNo_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdSeqNo_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + iSeqNo + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + MRPCostsheetProduction_CSType + "_" + iRow + "' name='chkInclude_" + MRPCostsheetProduction_CSType + "_" + iRow + "'" + ((MRPCostsheetProduction_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick='MRPCostsheetProduction_CalcLabourCost()') />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + MRPCostsheetProduction_CSType + "_" + iRow + "' name='ancParticulars_" + MRPCostsheetProduction_CSType + "_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + MRPCostsheetProduction_CSType + "_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                break;
            case 3: 			// InPut Material --------Added By Vinay Rai ------------
                sHTML = "<table id='tblRMaterial_" + iRow + "' cellspacing='0' cellpading='0' width='100%' border='0'><tr><td width='70%'>"
                + "<div id='dvinputm_" + iRow + "' class='questext2' style='display:'none'> "
                +"<table id='tblInputMaterial_" + iRow + "'  width='100%' ><tr><td >"
                 + "<input type='button' name='btnHelpSelected_" + iRow + "' id='btnHelpSelected_" + iRow + "' onclick='InputMaterial_HelpSelected(" + iRow + ")' style='width:0px;height:0px;visibility:hidden'></td> </tr></table></div></td>"
                + "<img style='cursor: pointer' onclick=javascript:jsOpenMRPMaterialHelp('228','hdInputMaterial_AddRowDs','hdInputMaterial_AddRowID','btnHelpSelected_" + iRow + "','1','','')  src='../sysImages/help.gif'  alt='Select Input Material' name='imgHelp' /> </div></td> </tr></table>";
                break;
            case 4: 			// Output Material --------Added By Vinay Rai -------------
                sHTML = "<table id='tblOMaterial_" + iRow + "' cellspacing='0' cellpading='0' border='0' width='100%' ><tr><td width='70%'>"
                + "<div id='dvOutPutm_" + iRow + "' class='questext2' style='display:'none'> "
                + "<table id='tblOutPutMaterial_" + iRow + "' cellspacing='0' cellpading='0' border='0' width='100%' ><tr><td >"
                 + "<input type='button' name='btnOutPutHelpSelected_" + iRow + "' id='btnOutPutHelpSelected_" + iRow + "' onclick='OutPutMaterial_HelpSelected(" + iRow + ")' style='width:0px;height:0px;visibility:hidden'></td> </tr></table></div></td>"
                + "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('1007','hdOutPutMaterial_AddRowDs','hdOutPutMaterial_AddRowID','btnOutPutHelpSelected_" + iRow + "','','','')  src='../sysImages/help.gif'  alt='Select Input Material' name='imgHelp' /> </div></td> </tr></table>";
                 break;
            case 5: 			     // Particulars
                sHTML = "<input type='text' name='txtNumVal1_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='txtNumVal1_" + MRPCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((MRPCostsheetProduction_Mode > 0) ? " onchange='MRPCostsheetProduction_CalcLabourComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			            + " value='" + iNumVal1 + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 6: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='txtRate_" + MRPCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((MRPCostsheetProduction_Mode > 0) ? " onchange='MRPCostsheetProduction_CalcLabourComponentValue(" + (iRow) + ",true)' " : " readonly ") + " "
        			            + " value='" + sRate + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 7: 			// Consumption
                sHTML = jsBuildComboString("cboUnit_" + MRPCostsheetProduction_CSType + "_" + iRow, "pc~0|hr~1", iCompFormula, MRPCostsheetProduction_Mode, '40px', true, "onchange=MRPCostsheetProduction_CalcLabourComponentValue(" + iRow + ",true)");
                sHTML += "<input type='text' name='txtConsumption_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='txtConsumption_" + MRPCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((MRPCostsheetProduction_Mode > 0 && getInteger(iCompFormula) == 1) ? "" : " readonly ") + " "
        			            + " value='" + (getInteger(iCompFormula) == 1 ? sConsumption : 1) + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " onchange='MRPCostsheetProduction_CalcLabourComponentValue(" + iRow + ",true)'  " 
                                + " style='width:50px; background-color: transparent; text-align: right' />";
                break;
            case 8: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='txtComponentValue_" + MRPCostsheetProduction_CSType + "_" + iRow + "' "
        			            + " " + ((MRPCostsheetProduction_Mode > 0) ? " onchange='MRPCostsheetProduction_CalcLabourComponentValue(" + iRow + ",false)' " : " readonly ") + " "
        			            + " value='" + sComponentValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' />";
                break;
            case 9: 			// Value
                sHTML = "<input type='text' name='txtJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='txtJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "' readonly "
        			            + " value='" + sJobWorkerName + "' maxlength='20' class='InputBorder questext2'  "
        			            + " style='width:125px; background-color: transparent; text-align: right' />";
                sHTML += "<input type='hidden' name='hdJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "' id='hdJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "' value='" + iJobWorker + "' /><br/> ";
                sHTML += "<img title='Job Worker Ref.' style='cursor: pointer' onclick=javascript:jsOpenHelp('995','txtJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "','hdJobWorkerRef_" + MRPCostsheetProduction_CSType + "_" + iRow + "')  src='../sysImages/file.gif'  alt='Select Job Worker' name='imgHelp' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1 || i == 2) ? "1%" : ((i == 3 || i == 4) ? "20%" : (i == 9) ? "10%" : "5%"));
        //sAlign = ((i == 0) ? "center" : "left");
        sAlign = ((i == 0 || i == 9) ? "right" : ((i == 3 || i == 4) ? "right" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1) , 0, 1);

    }   // for
    objRow.setAttribute("onclick", "MRPCostsheetProduction_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkMRPCostsheetProduction_SelectAll', 'chk', 'visibility', (MRPCostsheetProduction_Mode > 0 && MRPCostsheetProduction_Records > MRPCostsheetProduction_Heading_Rows + 1 ? "visible" : "hidden"));
    MRPCostsheetProduction_CalcLabourCost();
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function MRPCostsheetProduction_CalcLabourCost() {
    var iCS, jTotalCost = 0;
    for (i = MRPCostsheetProduction_Heading_Rows; i < MRPCostsheetProduction_Records; i++) {
        if (GetValueByID('chkInclude_' + MRPCostsheetProduction_CSType + '_' + i, 'chk')) {
            jTotalCost += getNumeric(GetValueByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + i));
        }

        SetValueByID('txtCSCost2', '', jTotalCost);
        SetAttributeByID('txtCSCost2', '', 'readOnly', jTotalCost > 0);

    }
    CalcMRPCSCost(2);
}

function MRPCostsheetProduction_CalcLabourComponentValue(jIdx, jForce) {
    var jComponentValue = 0, sRate, sCompFormula, sUnit, sConsumption;

    sRate = 'txtRate_' + MRPCostsheetProduction_CSType + '_' + jIdx;
    sCompFormula = 'hdComponentFormula_' + MRPCostsheetProduction_CSType + '_' + jIdx;
    sUnit = 'cboUnit_' + MRPCostsheetProduction_CSType + '_' + jIdx;
    sConsumption = 'txtConsumption_' + MRPCostsheetProduction_CSType + '_' + jIdx;
    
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
    
    //jComponentValue = roundfloat(getNumeric(GetValueByID(sConsumption)) * getNumeric(GetValueByID(sRate)), 2);
    jComponentValue = roundfloat(ProductionActivityCost(jIdx), 2);
    if (jForce) {
        SetValueByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + jIdx, '', jComponentValue);
        SetValueByID('hdComponentValueModified_' + MRPCostsheetProduction_CSType + '_' + jIdx, '', 0);
    }
    else {
        SetValueByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + jIdx, '', getNumeric(GetValueByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + jIdx)));
        SetValueByID('hdComponentValueModified_' + MRPCostsheetProduction_CSType + '_' + jIdx, '',
                        ((getNumeric(GetValueByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + jIdx)) == jComponentValue) ? 0 : 1));
    }

    SetAttributeByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + jIdx, '', 'fontWeight',
                        (getNumeric(GetValueByID('hdComponentValueModified_' + MRPCostsheetProduction_CSType + '_' + jIdx)) > 0 ? "Bold" : ""));

    MRPCostsheetProduction_CalcLabourCost();
}
function ProductionActivityCost(iRowID) {
    var TotalValue=0;
    var Rate = getNumeric(GetValueByID('txtRate_' + MRPCostsheetProduction_CSType + '_' + iRowID));
    var tblOMaterial_C = GetObjectByID('tblOutPutMaterial_' + iRowID);
    if (tblOMaterial_C == null) { return; }
    var tblOMaterial_C_Index = tblOMaterial_C.rows.length;
    for (var O = 1; O < tblOMaterial_C_Index; O++) {
        var ItemQty = getNumeric(GetValueByID('txtOutPutMaterialqnty_' + iRowID + '_' + O));
        TotalValue += getNumeric(Rate * ItemQty);
    }
   return  TotalValue;
}
function MRPCostsheetProduction_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude_' + MRPCostsheetProduction_CSType, 'chk', IsChecked, MRPCostsheetProduction_Records, false);
    MRPCostsheetProduction_CalcLabourCost();
}

function Production_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str;
    
    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('hdMRPCostSheet_AddRowDs');
    strIDs = GetValueByID('hdMRPCostSheet_AddRowID');
    SetValueByID('hdMRPCostSheet_AddRowDs', '', ''); SetValueByID('hdMRPCostSheet_AddRowID', '', '');
    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;

    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];
    
//        // --- Check If Duplicate --------------
//    for (i = MRPCostsheetProduction_Heading_Rows; i < MRPCostsheetProduction_Records; i++) {

//        // Validate Duplicacy
//        if (GetValueByID('hdComponentID_' + MRPCostsheetProduction_CSType + '_' + i) == jComponentID) {
//            MRPCostsheetProduction_SetIndex(i);
//            SetValueByID('chkInclude_' + MRPCostsheetProduction_CSType + '_' + i, 'chk', true);
//            return;
//        }
    //    }

    if (MRPCostsheetProduction_IsDuplicate(jComponentID) == true)
        return;

    // --- Insert Row ----------------------
    MRPCostsheetProduction_addItem('', MRPCostsheetProduction_Records - 1, 0, 0, 0, 0, 0, 0, ((arrIDs.length > 2) ? getInteger(arrIDs[2]) : 0), jComponentID,
                  jComponentDs, '', '', '', '', 0, 0, '', '', 0, '', '', -1, '', '', 0, 0, 0, 0, 1, '', 0, 0, 0, '', '');

    SetAttributeByID('txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + (MRPCostsheetProduction_Records - 1), '', 'select', '');

    // --- Focus on New Row ----------------
    MRPCostsheetProduction_SetIndex(MRPCostsheetProduction_Records - 1);
    MRPCostsheetProduction_CalcLabourCost();
}

function MRPCostsheetProduction_IsDuplicate(jComponentID) {
    // --- Check If Duplicate --------------
    for (i = MRPCostsheetProduction_Heading_Rows; i < MRPCostsheetProduction_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdComponentID_' + MRPCostsheetProduction_CSType + '_' + i) == jComponentID) {
            MRPCostsheetProduction_SetIndex(i);
            SetValueByID('chkInclude_' + MRPCostsheetProduction_CSType + '_' + i, 'chk', true);
            return true;
        }
    }
    return false;
}

// ================================================================================================
// ========================== Save ================================================================
function MRPCostsheetProduction_Save() {
   
    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|';
    var sSel, sComponentID, sComponentDescr, sAddOnInfo, sCSRowID, sRate, sConsumption, sComponentValue, sComponentValueModified, sComponentFormula;
    var sIsIncluded, sNumVal1,sJobWorkerRef,sJobWorker;

    for (i = MRPCostsheetProduction_Heading_Rows; i < MRPCostsheetProduction_Records; i++) {

        sComponentID = 'hdComponentID_' + MRPCostsheetProduction_CSType + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';

        sComponentDescr = 'hdComponentDescr_' + MRPCostsheetProduction_CSType + '_' + i;
        sCSRowID = 'hdRowID_' + MRPCostsheetProduction_CSType + '_' + i;
        sRate = 'txtRate_' + MRPCostsheetProduction_CSType + '_' + i;
        sConsumption = 'txtConsumption_' + MRPCostsheetProduction_CSType + '_' + i;
        sComponentValue = 'txtComponentValue_' + MRPCostsheetProduction_CSType + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + MRPCostsheetProduction_CSType + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + MRPCostsheetProduction_CSType + '_' + i;
        sAddOnInfo = 'txtAddOnInfo_' + MRPCostsheetProduction_CSType + '_' + i;
        sIsIncluded = 'chkInclude_' + MRPCostsheetProduction_CSType + '_' + i;
        sNumVal1 = 'txtNumVal1_' + MRPCostsheetProduction_CSType + '_' + i;
        sJobWorkerRef = 'hdJobWorkerRef_' + MRPCostsheetProduction_CSType + '_' + i;
        sJobWorker = 'txtJobWorkerRef_' + MRPCostsheetProduction_CSType + '_' + i; 

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sComponentID);
            oneRowStr += "|" + GetValueByID(sAddOnInfo);
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > 0) {
                MRPCostsheetProduction_SetIndex(i);
                alert('Duplicate Componenet is not allowed');
                _gsSomeError++;
                return false;
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);
        str += jFldSep + MRPCostsheetProduction_CSType;  // Component Type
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

        str += jFldSep;            // Blank
        str += '';
        str += jFldSep;            // Blank
        str += '';
        str += jFldSep;            // Blank
        str += '';
        str += jFldSep;            // Blank
        str += '';
        str += jFldSep;           // Job Worker Ref.
        str += GetValueByID(sJobWorkerRef);
        str += jFldSep;           // Job Worker 
        str += GetValueByID(sJobWorker);
    }
   
    SetValueByID('hdMRPProduction_Save', '', str);
    return true;
}

// ================================================================================================
