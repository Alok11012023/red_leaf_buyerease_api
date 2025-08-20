// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleCostsheetSellingPrice = null;
var SampleCostsheetSellingPrice_Cols = 0;
var SampleCostsheetSellingPrice_Heading_Rows = 0;
var SampleCostsheetSellingPrice_Records = 0;
var SampleCostsheetSellingPrice_ScreenType = 0;

var SampleCostsheetSellingPrice_ListIndex = -1;
var SampleCostsheetSellingPrice_OptionID = '';
var SampleCostsheetSellingPrice_Mode = 0;

var SampleCostsheetSellingPrice_SampleCurrency = '';
var SampleCostsheetSellingPrice_SamplePriceTerm = '';
var SampleCostsheetSellingPrice_SamplePaymentTerm = '';


function SampleCostsheetSellingPrice_setVars(iMode, iScreenType, sOptionID, sSampleCurrency, sSamplePriceTerm, sSamplePaymentTerm) {

    var sVal;

    SampleCostsheetSellingPrice_Mode = iMode;
    SampleCostsheetSellingPrice_ScreenType = iScreenType;
    
    SampleCostsheetSellingPrice_OptionID = sOptionID;
    SampleCostsheetSellingPrice_SampleCurrency = sSampleCurrency;
    SampleCostsheetSellingPrice_SamplePriceTerm = sSamplePriceTerm;
    SampleCostsheetSellingPrice_SamplePaymentTerm = sSamplePaymentTerm;

    tblSampleCostsheetSellingPrice = GetObjectByID('SellingPrice_Table');

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr.|<input type='checkBox' name='chkSellingPrice_SelectAll' id='chkSellingPrice_SelectAll' onclick='SampleCostsheetSellingPrice_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Payment Term|Price Term|Currency|Conversion<br>Rate|Min. Order<br>Qty.|Computed<br>Price|Price|Remarks|Computable";

    SampleCostsheetSellingPrice_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SampleCostsheetSellingPrice_SetIndex(iNewIndex) {
    if (iNewIndex >= SampleCostsheetSellingPrice_Records) return;
    if (iNewIndex == SampleCostsheetSellingPrice_ListIndex) return;
    SampleCostsheetSellingPrice_ListIndex = iNewIndex;
    jsTableSelectRow(tblSampleCostsheetSellingPrice, iNewIndex, SampleCostsheetSellingPrice_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SampleCostsheetSellingPrice_putHeading(sHeading) {
    if (tblSampleCostsheetSellingPrice == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblSampleCostsheetSellingPrice.rows[0];
    if (objRow == undefined) {
        objRow = tblSampleCostsheetSellingPrice.insertRow(SampleCostsheetSellingPrice_Records);
        SampleCostsheetSellingPrice_Records++;
    }
    SampleCostsheetSellingPrice_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SampleCostsheetSellingPrice_Cols = aCells.length;

    for (i = 0; i < SampleCostsheetSellingPrice_Cols; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        //iWidth = ((i == 3) ? "70%" : "5%");
        // iWidth = ((i == 2 || i == 3 || i == 4) ? "20%" : ((i == 0 || i == 1) ? "1%" : "5%"));

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

// ================================================================================================
function SampleCostsheetSellingPrice_addItem(sRowID, sSRID, sPaymentTermID, sPriceTermID, sCurrencyID, sConversionRate, sOrderQty, sPrice, sComputedPrice, sRemarks, iIsIncluded, iCompValueModified, iIsComputable) {
 
    if (tblSampleCostsheetSellingPrice == null) return;

    var i, iRow, iVal, sVal, bVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, sVal1, sVal2, sDspStyle, aRow;

    iRow = SampleCostsheetSellingPrice_Records;
    objRow = tblSampleCostsheetSellingPrice.insertRow(iRow);

    SampleCostsheetSellingPrice_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SampleCostsheetSellingPrice_Heading_Rows);

    for (i = 0; i < SampleCostsheetSellingPrice_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SampleCostsheetSellingPrice_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdRowID_" + iRow + "' id='hdRowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdSRID_" + iRow + "' id='hdSRID_" + "_" + iRow + "' value='" + sSRID + "' />"
                	+ "<input type='hidden' name='hdComponentValueModified_" + iRow + "' id='hdComponentValueModified_" + iRow + "' value='" + iCompValueModified + "' />";
                break;

            case 1: 			// Include
                sHTML = "<input type='checkbox' id='chkInclude_" + iRow + "' name='chkInclude_" + iRow + "'" + ((SampleCostsheetSellingPrice_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1' ) />";
                break;

            case 2: 			// Sample Payment Term                
                sHTML = jsBuildComboString('cboSamplePaymentTerm_' + iRow, SampleCostsheetSellingPrice_SamplePaymentTerm, sPaymentTermID, SampleCostsheetSellingPrice_Mode > 0, '99%', true);
                break;

            case 3: 			// Sample Price Term                
                sHTML = jsBuildComboString('cboSamplePriceTerm_' + iRow, SampleCostsheetSellingPrice_SamplePriceTerm, sPriceTermID, SampleCostsheetSellingPrice_Mode > 0, '99%', true);
                break;

            case 4: 			// Sample Currency   
                var strOnChange = "onchange='SampleCostsheetSellingPrice_OnChangeCurrency(" + iRow + ")' "
                sHTML = jsBuildComboString('cboSampleCurrency_' + iRow, SampleCostsheetSellingPrice_SampleCurrency, sCurrencyID, SampleCostsheetSellingPrice_Mode > 0, '99%', true, strOnChange);                
                break;

            case 5: 			// Conversion Rate
                sHTML = "<input type='text' name='txtConversionRate_" + iRow + "' id='txtConversionRate_" + iRow + "' "
        			+ " " + ((SampleCostsheetSellingPrice_Mode > 0) ? " onchange='SampleCostsheetSellingPrice_ComputedPrice(" + (iRow) + ")' " : " readonly ") + " "
        			+ " value='" + sConversionRate + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;

            case 6: 			// Min Order Qty
                sHTML = "<input type='text' name='txtOrderQty_" + iRow + "' id='txtOrderQty_" + iRow + "' "
        			+ " " + ((SampleCostsheetSellingPrice_Mode > 0) ? " onchange='SampleCostsheetSellingPrice_ComputedPrice(" + (iRow) + ")' " : " readonly ") + " "
        			+ " value='" + sOrderQty + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;

            case 7: 			// Computed Price
                sHTML = "<input type='text' name='txtComputedPrice_" + iRow + "' id='txtComputedPrice_" + iRow + "' readonly "
        			+ " value='" + sComputedPrice + "' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;

            case 8: 			// Price
                sHTML = "<input type='text' name='txtPrice_" + iRow + "' id='txtPrice_" + iRow + "' "
        			+ " " + ((SampleCostsheetSellingPrice_Mode > 0) ? " onchange='SampleCostsheetSellingPrice_CalcPriceComponentValue(" + iRow + ", 1)' " : " readonly ") + " "
        			+ " value='" + sPrice + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;
          
            case 9: 			// Remarks             
                sHTML = "<textarea name='txtRemarks_" + iRow + "' id='txtRemarks_" + iRow + "'  "
                        + " rows = '2' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:120px;'   "
                        + ((SampleCostsheetSellingPrice_Mode > 0) ? '' : ' readonly ') + " >" + sRemarks + "</textarea>";
                break;

            case 10: 			// Computable
                sHTML = "<input type='checkbox' id='chkComputable_" + iRow + "' name='chkComputable_" + iRow + "'" + ((SampleCostsheetSellingPrice_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsComputable == 1) ? " checked " : "") + " value='1') />";
                break;          
                
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        //  iWidth = ((i == 2 || i == 3 || i == 4) ? "20%" : ((i == 0 || i == 1) ? "1%" : "5%"));
        //sAlign = ((i == 0 || i == 5) ? "center" : ((i >= 6) ? "right" : "left"));
        sAlign = ((i == 10) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
    }   // for

    objRow.setAttribute("onclick", "SampleCostsheetSellingPrice_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSellingPrice_SelectAll', 'chk', 'visibility', (SampleCostsheetSellingPrice_Mode > 0 && SampleCostsheetSellingPrice_Records > SampleCostsheetSellingPrice_Heading_Rows + 1 ? "visible" : "hidden"));
}

// ============= Form Functionality ===============================================================

// ========================== Add New Row =========================================================
function SampleCostsheetSellingPrice_AddNewRow(sSRID) {
    var sSamplePaymentTerm, sSamplePriceTerm, sSampleCurrency, sConversionRate;
    if (SampleCostsheetSellingPrice_Records > 1) {
        sSamplePaymentTerm = GetValueByID('cboSamplePaymentTerm_' + (SampleCostsheetSellingPrice_Records - 1), 'vcbo');
        sSamplePriceTerm = GetValueByID('cboSamplePriceTerm_' + (SampleCostsheetSellingPrice_Records - 1), 'vcbo');
        sSampleCurrency = GetValueByID('cboSampleCurrency_' + (SampleCostsheetSellingPrice_Records - 1), 'vcbo');
        sConversionRate = GetValueByID('txtConversionRate_' + (SampleCostsheetSellingPrice_Records - 1));        
    }
    else {
        sSamplePaymentTerm = GetValueByID('cboPaymentTerm_Sample', 'vcbo');
        sSamplePriceTerm = GetValueByID('cboPriceTerm_Sample', 'vcbo');
        sSampleCurrency = GetValueByID('cboCurrency_Sample', 'vcbo');
        sConversionRate = '';
    }
    SampleCostsheetSellingPrice_addItem('', sSRID, sSamplePaymentTerm, sSamplePriceTerm, sSampleCurrency, sConversionRate, '', '', '', '', 1, 0, 1);
    SampleCostsheetSellingPrice_OnChangeCurrency(SampleCostsheetSellingPrice_Records - 1);
}

// ========================== Calc Computed Price =================================================
function SampleCostsheetSellingPrice_ComputedPrice(index) {
    var dblPricePerUnit, dblConversionRate, dblOrderQty, dblComputedPrice;

    dblPricePerUnit = getNumeric(GetValueByID('txtCSPricePerUnit'));

    dblConversionRate = getNumeric(GetValueByID('txtConversionRate_' + index));
    SetValueByID('txtConversionRate_' + index, '', dblConversionRate);

    dblOrderQty = getNumeric(GetValueByID('txtOrderQty_' + index));
    SetValueByID('txtOrderQty_' + index, '', dblOrderQty);
    
    dblComputedPrice = dblPricePerUnit / dblConversionRate;
    SetValueByID('txtComputedPrice_' + index, '', roundfloat(dblComputedPrice,2));

    if (getNumeric(GetValueByID('hdComponentValueModified_' + index)) < 1 && GetValueByID('chkComputable_' + index, 'chk')) {
        SetValueByID('txtPrice_' + index, '', roundfloat(dblComputedPrice, 2));
    }
}

function SampleCostsheetSellingPrice_CalcComputedPrice() {
    var i;

    for (i = SampleCostsheetSellingPrice_Heading_Rows; i < SampleCostsheetSellingPrice_Records; i++) {
        SampleCostsheetSellingPrice_ComputedPrice(i);
    }

    SampleCostsheetSellingPrice_CalcPriceComponentValue(0, -1);
}
 
function SampleCostsheetSellingPrice_CalcPriceComponentValue(jIdx, jCallFrom) {
    var i, sComponentValueModified, sComponentValue, sIsIncluded, sComputedPrice, sIsComputable;
        
    for (i = SampleCostsheetSellingPrice_Heading_Rows; i < SampleCostsheetSellingPrice_Records; i++) {    
        sComponentValueModified = 'hdComponentValueModified_' + i;
        sComponentValue = 'txtPrice_' + i;
        sIsIncluded = 'chkInclude_' + i;
        sComputedPrice = 'txtComputedPrice_' + i;
        sIsComputable = 'chkComputable_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            if (jCallFrom >= 0 && i == jIdx) SetValueByID(sComponentValueModified, '', jCallFrom);
            if (getNumeric(GetValueByID(sComponentValueModified)) < 1 && GetValueByID(sIsComputable, 'chk')) {
                SetValueByID(sComponentValue, '', getNumeric(GetValueByID(sComputedPrice)));                
            }
            else SetValueByID(sComponentValue, '', getNumeric(GetValueByID(sComponentValue)));
            SetAttributeByID(sComponentValue, '', 'fontWeight', (getNumeric(GetValueByID(sComponentValueModified))) > 0 ? "Bold" : "");            
        }
    }
}

function SampleCostsheetSellingPrice_OnChangeCurrency(index) {
    var sCurrency, sTemp, dblConversionRate, jCurrID;

    sCurrency = GetValueByID('cboSampleCurrency_' + index, 'vcbo');

    for (i = SampleCostsheetSellingPrice_Heading_Rows; i < SampleCostsheetSellingPrice_Records; i++) {
       if (i != index)
       {
            sTemp = GetValueByID('cboSampleCurrency_' + i, 'vcbo');//txtConversionRate_
            if(sTemp == sCurrency)
            {
                    dblConversionRate = getNumeric(GetValueByID('txtConversionRate_' + i));
                    SetValueByID('txtConversionRate_' + index, '', dblConversionRate);
                    SampleCostsheetSellingPrice_ComputedPrice(index);
                    return;
            }
        }
     }

    // ---- Use AJAX to get Conv Rate --------------------------------------------
//    jCurrID = GetValueByID('cboCurrency_Sample', 'vcbo');
    var jReturnValue = SmplEntry.GetCurrencyConversionRate(sCurrency);
    jConvRate = getNumeric(jReturnValue.value);
    if (jConvRate > 0) SetValueByID('txtConversionRate_' + index, '', jConvRate);
    SampleCostsheetSellingPrice_ComputedPrice(index);
    // ---------------------------------------------------------------------------
}

function SampleCostsheetSellingPrice_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude', 'chk', IsChecked, SampleCostsheetSellingPrice_Records, false);
    SampleCostsheetSellingPrice_CalcComputedPrice();
}

// ========================== Save ================================================================
function SampleCostsheetSellingPrice_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|', sVal, sIsIncluded, sConvertionRate;
    var sSamplePaymentTerm, sCSRowID, sSamplePriceTerm, sSampleCurrency, sOrderQty, sPrice, sComputedPrice, sRemarks, sComponentValueModified, sIsComputable;
    
    for (i = SampleCostsheetSellingPrice_Heading_Rows; i < SampleCostsheetSellingPrice_Records; i++) {
    
        sCSRowID = 'hdRowID_' + i;
        sSamplePaymentTerm = 'cboSamplePaymentTerm_' + i;
        sSamplePriceTerm = 'cboSamplePriceTerm_' + i;
        sSampleCurrency = 'cboSampleCurrency_' + i;
        sOrderQty = 'txtOrderQty_' + i;
        sPrice = 'txtPrice_' + i;
        sComputedPrice = 'txtComputedPrice_' + i;
        sRemarks = 'txtRemarks_' + i;
        sIsIncluded = 'chkInclude_' + i;
        sConvertionRate = 'txtConversionRate_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + i;
        sIsComputable = 'chkComputable_' + i;

        if (GetValueByID(sIsIncluded, 'chk')) {
            if (GetValueByID(sSamplePaymentTerm, 'vcbo') == '' || GetValueByID(sSamplePaymentTerm, 'vcbo') == '' || GetValueByID(sSampleCurrency, 'vcbo') == '') {
                SampleCostsheetSellingPrice_SetIndex(i);
                alert('Payment Term, Price Term and Currency must be selected !!');
                _gsSomeError++;
                return '';
            }
        }

        if (GetValueByID(sIsIncluded, 'chk')) {
            oneRowStr = "";
            oneRowStr += "|" + GetValueByID(sSamplePaymentTerm, 'vcbo');
            oneRowStr += "|" + GetValueByID(sSamplePriceTerm, 'vcbo');
            oneRowStr += "|" + GetValueByID(sSampleCurrency, 'vcbo');
            oneRowStr += "|" + GetValueByID(sOrderQty);
            oneRowStr += "|" + GetValueByID(sRemarks);
            oneRowStr = "__" + oneRowStr + "__";
            if (allRowStr.indexOf(oneRowStr) > -1) {
                SampleCostsheetSellingPrice_SetIndex(i);
                alert('Duplicate Selling Price Componenet is not allowed');
                _gsSomeError++;
                return '';
            }
            allRowStr += oneRowStr;
        }

        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID);

        str += jFldSep;            // Payment Term
        str += GetValueByID(sSamplePaymentTerm, 'vcbo');

        str += jFldSep;            // Price Term
        str += GetValueByID(sSamplePriceTerm, 'vcbo');

        str += jFldSep;            // Currency
        str += GetValueByID(sSampleCurrency, 'vcbo');

        str += jFldSep;            // Order Qty
        str += GetValueByID(sOrderQty);

        str += jFldSep;            // Price
        str += GetValueByID(sPrice);

        str += jFldSep;            // Computed Price
        str += GetValueByID(sComputedPrice);

        str += jFldSep;            // Remarks
        str += GetValueByID(sRemarks);

        str += jFldSep;            // IsIncluded
        str += GetValueByID(sIsIncluded, 'nchk');

        str += jFldSep;            // Conversion Rate
        str += GetValueByID(sConvertionRate);

        str += jFldSep;            // Component Modified
        str += GetValueByID(sComponentValueModified);

        str += jFldSep;            // IsComputable
        str += GetValueByID(sIsComputable);
     }

    return str;    
}

// ================================================================================================
