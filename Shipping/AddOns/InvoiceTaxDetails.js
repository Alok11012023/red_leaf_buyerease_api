// ============= Constants ========================================================================
//------ Constants ------//
var tblInvoiceTaxDetails = null;
var InvoiceTaxDetails_Cols = 0;
var InvoiceTaxDetails_Heading_Rows = 0;
var InvoiceTaxDetails_Records = 0;

var InvoiceTaxDetails_ListIndex = -1;
var InvoiceTaxDetails_Mode = 0;

function InvoiceTaxDetails_setVars(iMode, iScreenType) {
    var sVal;

    InvoiceTaxDetails_Mode = iMode;
    tblInvoiceTaxDetails = GetObjectByID('InvoiceTaxDetails_Table');

    // ------- Put Heading ---------------------------------------------
    InvoiceTaxDetails_Cols = 5;
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InvoiceTaxDetails_SetIndex(iNewIndex) {
    if (iNewIndex >= InvoiceTaxDetails_Records) return;
    if (iNewIndex == InvoiceTaxDetails_ListIndex) return;
    InvoiceTaxDetails_ListIndex = iNewIndex;
    jsTableSelectRow(tblInvoiceTaxDetails, iNewIndex, InvoiceTaxDetails_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InvoiceTaxDetails_addItem(iRecType, sTaxID, sComponentID, sComponentDescr, iComponentFormula, iComponentValueModified, dComponentPage, dComponentValue, dInvoiceValue, sAddOnValue) {
    if (tblInvoiceTaxDetails == null) return;

    var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sRowID, aAddOn;

    iRow = InvoiceTaxDetails_Records;
    objRow = tblInvoiceTaxDetails.insertRow(iRow);
    InvoiceTaxDetails_Records++;

    objRow.setAttribute("id", "trInvoiceTaxDetails_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    aAddOn = sAddOnValue.split('|');
    sRowID = sTaxID;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New_' + iRow;

    for (i = 0, iCol = 0; i < InvoiceTaxDetails_Cols; i++) {
        if ((i == 1 && iRecType < 2) || (i == 2 && iRecType < 1)) continue;

        objCell = objRow.insertCell(iCol++);

        switch (i) {
            case 0: 	// Component Descr
                sHTML = "&nbsp;";
                switch (iRecType) {
                    case 0:     // Goods Value
                        sHTML += "<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('460') >Goods Value</a>&nbsp;";
                        objCell.colSpan = "3";
                        break;
                    case 1:     // Tax Row
                        sHTML += "<span id='spnInvoiceTaxDetails_TaxCaption' name='spnInvoiceTaxDetails_TaxCaption' class='questext2'>" + sComponentDescr + "</span>&nbsp;";
                        if(getInteger(aAddOn[0]) != 1)
                            sHTML += "<img src='" + jRootPath + "/sysImages/alert.gif' style='cursor: pointer' onclick=javascript:InvoiceTaxDetails_ShowTaxAlert('" + aAddOn[0] + "') />";
                        objCell.colSpan = "2";
                        break;
                    default:    // Charges Row
                        sHTML += "<span class='questext2'>" + sComponentDescr + "</span>&nbsp;";
                        break;
                }

                sHTML += "<input type='hidden' name='hdInvoiceTaxDetails_RecType_" + (iRow) + "' id='hdInvoiceTaxDetails_RecType_" + (iRow) + "' value='" + iRecType + "' />"
                    + "<input type='hidden' name='hdInvoiceTaxDetails_ComponentDescr_" + (iRow) + "' id='hdInvoiceTaxDetails_ComponentDescr_" + (iRow) + "' value='" + sComponentDescr + "' />"
                    + "<input type='hidden' name='hdInvoiceTaxDetails_ComponentID_" + (iRow) + "' id='hdInvoiceTaxDetails_ComponentID_" + (iRow) + "' value='" + sComponentID + "' />"
                    + "<input type='hidden' name='hdInvoiceTaxDetails_ComponentFormula_" + (iRow) + "' id='hdInvoiceTaxDetails_ComponentFormula_" + (iRow) + "' value='" + iComponentFormula + "' />"
                    + "<input type='hidden' name='txtInvoiceTaxDetails_ComponentValueModified_" + (iRow) + "' id='txtInvoiceTaxDetails_ComponentValueModified_" + (iRow) + "' value='" + iComponentValueModified + "' />"
                    + "<input type='hidden' name='hdInvoiceTaxDetails_TaxID_" + (iRow) + "' id='hdInvoiceTaxDetails_TaxID_" + (iRow) + "' value='" + sTaxID + "' />"
                    + "<input type='hidden' name='hdInvoiceTaxDetails_RowID_" + (iRow) + "' id='hdInvoiceTaxDetails_RowID_" + (iRow) + "' value='" + sRowID + "' />";
                break;

            case 1:         // Component %age
                sHTML = "<input type='text' name='txtInvoiceTaxDetails_ComponentPage_" + (iRow) + "' id='txtInvoiceTaxDetails_ComponentPage_" + (iRow) + "' "
                    + " " + ((InvoiceTaxDetails_Mode > 0 && iRecType > 1) ? " onchange=InvoiceTaxDetails_GetComponentValue(" + (iRow) + ",0) " : " readOnly ") + " "
                    + " class='" + ((InvoiceTaxDetails_Mode > 0 && iRecType > 1) ? "InputBorder" : "InputNoBorder") + " questext2' "
                    + " maxlength=10 value='" + dComponentPage + "' style='width:60px; text-align:right; background-color: transparent;' />";
                if (iRecType > 1) sHTML += "<span class='questext2'>&nbsp;%</span>&nbsp;";
                break;

            case 2:         // Component Value
                sHTML = "<input type='text' name='txtInvoiceTaxDetails_ComponentValue_" + (iRow) + "' id='txtInvoiceTaxDetails_ComponentValue_" + (iRow) + "' "
                    + " class='" + ((InvoiceTaxDetails_Mode > 0 && iRecType > 1) ? "InputBorder" : "InputNoBorder") + " questext2' "
                    + " " + ((InvoiceTaxDetails_Mode > 0 && iRecType > 1) ? " onchange=InvoiceTaxDetails_EditComponentValue(" + (iRow) + ") " : " readOnly ") + " "
                    + " maxlength=10 value='" + dComponentValue + "' style='width:100px; text-align:right; background-color: transparent;" + ((iComponentValueModified > 0) ? "Font-weight:bold;" : "") + "' />";
                break;

            case 3:         // Invoice Running Value
                sHTML = "";
                if (iRecType < 1) {
                    sHTML += "<input type='text' name='txtvGoodsValue' id='txtvGoodsValue' "
                    + " class='InputNoBorder questext2 Bold' readOnly "
                    + " value='" + dInvoiceValue + "' style='width:120px; text-align:right; background-color: transparent;' />";
                }
                else {
                    sHTML += "<input type='text' name='txtInvoiceTaxDetails_InvoiceValue_" + (iRow) + "' id='txtInvoiceTaxDetails_InvoiceValue_" + (iRow) + "' "
                    + " class='InputNoBorder questext2 Bold' readOnly "
                    + " value='" + dInvoiceValue + "' style='width:120px; text-align:right; background-color: transparent;' />";
                }
                break;

            case 4:         // Add On Information
                sHTML = "";
                switch (iRecType) {
                    case 0:     // Goods Value
                        sHTML += jsBuildComboString("cboTaxType", "VAT~0|CST~1", getInteger(aAddOn[0]), InvoiceTaxDetails_Mode, "60px", true, "onchange='javascript:InvoiceTaxDetails_OnTaxTypeSelected()'");
                        sHTML += "&nbsp;&nbsp;&nbsp;&nbsp;";
                        sHTML += "<input type='checkbox' id='chkForm' name='chkForm' "
                            + " value='1' " + ((aAddOn.length > 1 && getInteger(aAddOn[1]) > 0) ? " checked " : "") + " "
                            + " " + (InvoiceTaxDetails_Mode > 0 ? " onclick='javascript:InvoiceTaxDetails_SetTaxWithForm()' " : " disabled ") + " />";
                        sHTML += "&nbsp;";
                        sHTML += BuildComboString("cboForm", FormTypeArray, (aAddOn.length > 2 ? aAddOn[2] : ''),
                            ((aAddOn.length > 1 && getInteger(aAddOn[1]) > 0) ? InvoiceTaxDetails_Mode : 0), "100px", true, "", '', '', false);
                        break;
                    case 1:     // Tax Row
                        sHTML += "&nbsp;<input type='button' name='btnCalcTAX' id='btnCalcTAX' "
                            + " value='Calculate " + sComponentDescr + "' onclick='CalcDBK()' class='InputButtonBorder XXSmall' style='width: 100px; height: 20px' />";
                        break;
                    default:    // Charges Row
                        sHTML += "&nbsp;";
                        break;
                }
                break;

            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i < 1 || i > 3) ? "40%" : "1%");
        sAlign = ((i < 1 || i > 3) ? "left" : "right");
        
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }   // for

    objRow.setAttribute("onclick", "InvoiceTaxDetails_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save Data ========================================================================
function InvoiceTaxDetails_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = InvoiceTaxDetails_Heading_Rows + 2; i < InvoiceTaxDetails_Records; i++) {
        if (getNumeric(GetValueByID('hdInvoiceTaxDetails_RecType_' + i)) < 2) continue;

        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdInvoiceTaxDetails_RowID_' + i)
		    + strFldSep + GetValueByID('hdInvoiceTaxDetails_ComponentID_' + i)
		    + strFldSep + GetValueByID('hdInvoiceTaxDetails_ComponentDescr_' + i)
		    + strFldSep + GetValueByID('hdInvoiceTaxDetails_ComponentFormula_' + i)
		    + strFldSep + GetValueByID('txtInvoiceTaxDetails_ComponentValueModified_' + i)
		    + strFldSep + GetValueByID('txtInvoiceTaxDetails_ComponentPage_' + i)
		    + strFldSep + GetValueByID('txtInvoiceTaxDetails_ComponentValue_' + i)
		    + strFldSep + GetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + i);
    }

    SetValueByID('hdInvoiceTaxDetails_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Tax - VAT / CST ==================================================================
// ------- Select Tax Type -----------------------------------------
function InvoiceTaxDetails_OnTaxTypeSelected() {
    var sVal = GetValueByID('cboTaxType', 'cbo');
    GetValueByID('cboTaxType', 'cbo');
    SetValueByID('spnInvoiceTaxDetails_TaxCaption', 'html', sVal);
    SetValueByID('btnCalcTAX', '', ' Calculate ' + sVal);
}
//------------------------------------------------------------------

// ------- On W/ Form Checked --------------------------------------
function InvoiceTaxDetails_SetTaxWithForm() {
    SetAttributeByID('cboForm', '', 'disabled', InvoiceTaxDetails_Mode < 1 || !GetValueByID('chkForm', 'chk'));
}
//------------------------------------------------------------------

// ------- Show Tax Alerts -----------------------------------------
function InvoiceTaxDetails_ShowTaxAlert(jErrorNo) {
    var jErrMsg = '';
    switch (getInteger(jErrorNo)) {
        case -2: jErrMsg = 'Billing State is not defned!';
            break;
        case -1: jErrMsg = 'Customer State is not defned!';
            break;
        default: jErrMsg = 'Tax %age is missing for some of the Product(s) and/or Composition(s)!';
            break;
    }
    if (!IsBlank(jErrMsg)) alert(jErrMsg);
}
//------------------------------------------------------------------
// ================================================================================================

// ============= Calculations =====================================================================
// ------- On %age Change ------------------------------------------
function InvoiceTaxDetails_GetComponentValue(iRow, jCalledFrom) {
    var dVal = 0, dPage = 0;

    switch (getNumeric(GetValueByID('hdInvoiceTaxDetails_ComponentFormula_' + iRow))) {
        case 1:                 // On Net Invoice Value
            dVal = getNumeric(GetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + (iRow - 1)));
            break;
        case 2:                 // On Goods Value
            dVal = getNumeric(GetValueByID('txtvGoodsValue')); 
            break;
        default:                // On Tax
            dVal = getNumeric(GetValueByID('txtInvoiceTaxDetails_ComponentValue_1')); 
            break;
    }
    dVal = roundfloat(dVal * getNumeric(GetValueByID('txtInvoiceTaxDetails_ComponentPage_' + iRow)) / 100, 2);

    SetValueByID('txtInvoiceTaxDetails_ComponentValue_' + iRow, '', dVal);
    SetAttributeByID('txtInvoiceTaxDetails_ComponentValue_' + iRow, '', 'fontWeight', '');
    SetValueByID('txtInvoiceTaxDetails_ComponentValueModified_' + iRow, '', 0);

    if (jCalledFrom == 0) InvoiceTaxDetails_GetNetInvoiceValue();
}
// -----------------------------------------------------------------

// ------- On Component Value Modified -----------------------------
function InvoiceTaxDetails_EditComponentValue(iRow) {
    var dVal = getNumeric(GetValueByID('txtInvoiceTaxDetails_ComponentValue_' + iRow));
    dVal = roundfloat(dVal, 2);

    SetValueByID('txtInvoiceTaxDetails_ComponentValue_' + iRow, '', dVal);
    SetAttributeByID('txtInvoiceTaxDetails_ComponentValue_' + iRow, '', 'fontWeight', 'bold');
    SetValueByID('txtInvoiceTaxDetails_ComponentValueModified_' + iRow, '', 1);

    InvoiceTaxDetails_GetNetInvoiceValue();
}
// -----------------------------------------------------------------

// ------- Calc Tax Amount -----------------------------------------
function InvoiceTaxDetails_GetTaxAmount() {
    var dVal = 0;
    dVal = getNumeric(GetValueByID('txtvGoodsValue')) + getNumeric(GetValueByID('txtInvoiceTaxDetails_ComponentValue_0'));
    dVal = roundfloat(dVal, 2);
    SetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + iRow, '', dVal);
}
// -----------------------------------------------------------------

// ------- Calc Cummulative Invoice Value --------------------------
function InvoiceTaxDetails_GetNetInvoiceValue() {
    var i, dVal;
    for (i = InvoiceTaxDetails_Heading_Rows + 2; i < InvoiceTaxDetails_Records; i++) {
        if (getInteger(GetValueByID('txtInvoiceTaxDetails_ComponentValueModified_' + i)) < 1)
            InvoiceTaxDetails_GetComponentValue(i, 1);

        dVal = getNumeric(GetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + (i-1))) + getNumeric(GetValueByID('txtInvoiceTaxDetails_ComponentValue_' + i));
        dVal = roundfloat(dVal, 2);
        SetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + i, '', dVal);
    }
    ShowInvoiceValuesInfo();
}
// -----------------------------------------------------------------

// ------- Get Final Invoice Value ---------------------------------
function InvoiceTaxDetails_GetFinalInvoiceValue() {
    return getNumeric(GetValueByID('txtInvoiceTaxDetails_InvoiceValue_' + (InvoiceTaxDetails_Records - 1)));
    
}
// -----------------------------------------------------------------
// ================================================================================================

// ============= Add An Activity Row ==============================================================
function InvoiceTaxDetails_OpenTaxComponentHelp() {
    var sHelpNo = '', sSearchOn = '';
    if (InvoiceTaxDetails_Mode < 1) return;

    jsOpenHelp('860', 'hdInvoiceTaxDetails_AddRowDs', 'hdInvoiceTaxDetails_AddRowID', 'btnInvoiceTaxDetails_AddRow', sSearchOn, -1, 6);
}

function InvoiceTaxDetails_HelpSelected() {
    var i, sComponentDescr, sComponentID, strIDs, arrIDs;

    sComponentDescr = GetValueByID('hdInvoiceTaxDetails_AddRowDs');
    strIDs = GetValueByID('hdInvoiceTaxDetails_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdInvoiceTaxDetails_AddRowID', '', ''); SetValueByID('hdInvoiceTaxDetails_AddRowDs', '', '');

    arrIDs = strIDs.split("|");
    if(arrIDs.length < 4) return;

    sComponentID = arrIDs[0];
    sComponentDescr = arrIDs[1];

    // --- Check If Duplicate --------------
    for (i = InvoiceTaxDetails_Heading_Rows; i < InvoiceTaxDetails_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdInvoiceTaxDetails_ComponentID_' + i) == sComponentID) {
            InvoiceTaxDetails_SetIndex(i);
            return;
        }
    }

    // --- Insert Row ----------------------
    InvoiceTaxDetails_addItem(2, '', sComponentID, sComponentDescr, arrIDs[3], 0, arrIDs[2], 0, 0, '');

    var iRow = InvoiceTaxDetails_Records - 1;
    InvoiceTaxDetails_GetComponentValue(iRow, 0);

    // --- Focus on New Row ----------------
    InvoiceTaxDetails_SetIndex(iRow);
    SetAttributeByID('txtInvoiceTaxDetails_ComponentPage_' + iRow, '', 'select', '');
}
// ================================================================================================
