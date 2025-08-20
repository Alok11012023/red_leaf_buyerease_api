// ============= Constants ========================================================================
//------ Constants ------//
var tblSellingPrice = null;
var SellingPrice_Cols = 0;
var SellingPrice_Heading_Rows = 0;
var SellingPrice_Records = 0;
var SellingPrice_ScreenType = 0;

var SellingPrice_ListIndex = -1;
var SellingPrice_OptionID = '';
var SellingPrice_Mode = 0;

var SellingPrice_SampleCurrency = '';
var SellingPrice_SamplePriceTerm = '';
var SellingPrice_SamplePaymentTerm = '';


function SellingPrice_setVars(iMode, iScreenType, sOptionID, sSampleCurrency, sSamplePriceTerm, sSamplePaymentTerm) {

    var sVal;

    SellingPrice_Mode = iMode;
    SellingPrice_ScreenType = iScreenType;
    
    SellingPrice_OptionID = sOptionID;
    SellingPrice_SampleCurrency = sSampleCurrency;
    SellingPrice_SamplePriceTerm = sSamplePriceTerm;
    SellingPrice_SamplePaymentTerm = sSamplePaymentTerm;

    tblSellingPrice = GetObjectByID('SellingPrice_Table');

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr.|<input type='checkBox' name='chkSellingPrice_SelectAll' id='chkSellingPrice_SelectAll' onclick='SellingPrice_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + "|Payment Term|Price Term|Currency|Conversion<br>Rate|Min. Order<br>Qty.|Computed<br>Price|Price|Remarks|Computable";

    SellingPrice_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SellingPrice_SetIndex(iNewIndex) {
    if (iNewIndex >= SellingPrice_Records) return;
    if (iNewIndex == SellingPrice_ListIndex) return;
    SellingPrice_ListIndex = iNewIndex;
    jsTableSelectRow(tblSellingPrice, iNewIndex, SellingPrice_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SellingPrice_putHeading(sHeading) {
    if (tblSellingPrice == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblSellingPrice.rows[0];
    if (objRow == undefined) {
        objRow = tblSellingPrice.insertRow(SellingPrice_Records);
        SellingPrice_Records++;
    }
    SellingPrice_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SellingPrice_Cols = aCells.length;

    for (i = 0; i < SellingPrice_Cols; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        //        iWidth = ((i == 3) ? "70%" : "5%");
//        iWidth = ((i == 2 || i == 3 || i == 4) ? "20%" : ((i == 0 || i == 1) ? "1%" : "5%"));

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

// ================================================================================================
function SellingPrice_addItem(sRowID, sSRID, sPaymentTermID, sPriceTermID, sCurrencyID, sConversionRate, sOrderQty, sPrice, sComputedPrice, sRemarks, iIsIncluded, iCompValueModified, iIsComputable) {

    if (tblSellingPrice == null) return;

    var i, iRow, iVal, sVal, bVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, sVal1, sVal2, sDspStyle, aRow;

    iRow = SellingPrice_Records;
    objRow = tblSellingPrice.insertRow(iRow);

    SellingPrice_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SellingPrice_Heading_Rows);
    
        for (i = 0; i < SellingPrice_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SellingPrice_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdRowID_" + iRow + "' id='hdRowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdSRID_" + iRow + "' id='hdSRID_" + "_" + iRow + "' value='" + sSRID + "' />"
                	+ "<input type='hidden' name='hdComponentValueModified_" + iRow + "' id='hdComponentValueModified_" + iRow + "' value='" + iCompValueModified + "' />";
                break;

            case 1: 			// Include
                sHTML = "<input type='checkbox' id='chkInclude_" + iRow + "' name='chkInclude_" + iRow + "'" + ((SellingPrice_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1' ) />";
                break;

            case 2: 			// Sample Payment Term                
                sHTML = jsBuildComboString('cboSamplePaymentTerm_' + iRow, SellingPrice_SamplePaymentTerm, sPaymentTermID, SellingPrice_Mode, '99%', true);
                break;

            case 3: 			// Sample Price Term                
                sHTML = jsBuildComboString('cboSamplePriceTerm_' + iRow, SellingPrice_SamplePriceTerm, sPriceTermID, SellingPrice_Mode, '99%', true);
                break;

            case 4: 			// Sample Currency   
                var strOnChange = "onchange='SellingPrice_OnChangeCurrency(" + iRow + ")' "
                sHTML = jsBuildComboString('cboSampleCurrency_' + iRow, SellingPrice_SampleCurrency, sCurrencyID, SellingPrice_Mode, '99%', true, strOnChange);
                //sHTML = jsBuildComboString('cboSamplePaymentTerm_' + iRow, SellingPrice_SamplePaymentTerm, sPaymentTermID, SellingPrice_Mode, '99%', jShow, jOnChange, jsClass, jsDisplayStyle);
                break;

            case 5: 			// Conversion Rate
                sHTML = "<input type='text' name='txtConversionRate_" + iRow + "' id='txtConversionRate_" + iRow + "' "
        			+ " " + ((SellingPrice_Mode > 0) ? " onchange='SellingPrice_ComputedPrice(" + (iRow) + ")' " : " readonly ") + " "
        			+ " value='" + sConversionRate + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;

            case 6: 			// Min Order Qty
                sHTML = "<input type='text' name='txtOrderQty_" + iRow + "' id='txtOrderQty_" + iRow + "' "
        			+ " " + ((SellingPrice_Mode > 0) ? " onchange='SellingPrice_ComputedPrice(" + (iRow) + ")' " : " readonly ") + " "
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
        			+ " " + ((SellingPrice_Mode > 0) ? " onchange='SellingPrice_CalcPriceComponentValue(" + iRow + ", 1)' " : " readonly ") + " "
        			+ " value='" + sPrice + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:99%; background-color: transparent; text-align: right' />";
                break;
          
            case 9: 			// Remarks             
                sHTML = "<textarea name='txtRemarks_" + iRow + "' id='txtRemarks_" + iRow + "'  "
                        + " rows = '2' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:120px;'   "
                        + ((SellingPrice_Mode > 0) ? '' : ' readonly ') + " >" + sRemarks + "</textarea>";
                break;

            case 10: 			// Computable
                sHTML = "<input type='checkbox' id='chkComputable_" + iRow + "' name='chkComputable_" + iRow + "'" + ((SellingPrice_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsComputable == 1) ? " checked " : "") + " value='1') />";
                break;          
                
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
//        iWidth = ((i == 2 || i == 3 || i == 4) ? "20%" : ((i == 0 || i == 1) ? "1%" : "5%"));
        //sAlign = ((i == 0 || i == 5) ? "center" : ((i >= 6) ? "right" : "left"));
        sAlign = ((i == 10) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
    }   // for

    objRow.setAttribute("onclick", "SellingPrice_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkSellingPrice_SelectAll', 'chk', 'visibility', (SellingPrice_Mode > 0 && SellingPrice_Records > SellingPrice_Heading_Rows + 1 ? "visible" : "hidden"));
}

// ============= Form Functionality ===============================================================

// ========================== Add New Row =========================================================
function SellingPrice_AddNewRow(sSRID) {
    var sSamplePaymentTerm, sSamplePriceTerm, sSampleCurrency, sConversionRate;
    if (SellingPrice_Records > 1) {
        sSamplePaymentTerm = GetValueByID('cboSamplePaymentTerm_' + (SellingPrice_Records - 1), 'vcbo');
        sSamplePriceTerm = GetValueByID('cboSamplePriceTerm_' + (SellingPrice_Records - 1), 'vcbo');
        sSampleCurrency = GetValueByID('cboSampleCurrency_' + (SellingPrice_Records - 1), 'vcbo');
        sConversionRate = GetValueByID('txtConversionRate_' + (SellingPrice_Records - 1));        
    }
    else {
        sSamplePaymentTerm = GetValueByID('cboPaymentTerm_Sample', 'vcbo');
        sSamplePriceTerm = GetValueByID('cboPriceTerm_Sample', 'vcbo');
        sSampleCurrency = GetValueByID('cboCurrency_Sample', 'vcbo');
        sConversionRate = '';
    }
    SellingPrice_addItem('', sSRID, sSamplePaymentTerm, sSamplePriceTerm, sSampleCurrency, sConversionRate, '', '', '', '', 1, 0, 1);
    SellingPrice_OnChangeCurrency(SellingPrice_Records - 1);
}

// ========================== Calc Computed Price =================================================
function SellingPrice_ComputedPrice(index) {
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

function SellingPrice_CalcComputedPrice() {
    var i;

    for (i = SellingPrice_Heading_Rows; i < SellingPrice_Records; i++) {
        SellingPrice_ComputedPrice(i);
    }

    SellingPrice_CalcPriceComponentValue(0, -1);
}


//function SellingPrice_OverheadsComponentValue(index ,jIdx, jCallFrom) {
//    var sComponentValueModified, sComponentValue, sIsIncluded, sComputedPrice;
//  
//        sComponentValueModified = 'hdComponentValueModified_' + index;
//        sComponentValue = 'txtPrice_' + index;
//        sIsIncluded = 'chkInclude_' + index;
//        sComputedPrice = 'txtComputedPrice_' + index;

//        if (GetValueByID(sIsIncluded, 'chk')) {
//            if (jCallFrom >= 0 && i == jIdx) SetValueByID(sComponentValueModified, '', jCallFrom);
//            if (getNumeric(GetValueByID(sComponentValueModified)) < 1) {
//                SetValueByID(sComponentValue, '', getNumeric(GetValueByID(sComputedPrice)));
//            }
//            else SetValueByID(sComponentValue, '', getNumeric(GetValueByID(sComponentValue)));
//            SetAttributeByID(sComponentValue, '', 'fontWeight', (getNumeric(GetValueByID(sComponentValueModified))) > 0 ? "Bold" : "");
//        }

//    }

 
function SellingPrice_CalcPriceComponentValue(jIdx, jCallFrom) {
    var i, sComponentValueModified, sComponentValue, sIsIncluded, sComputedPrice, sIsComputable;
        
    for (i = SellingPrice_Heading_Rows; i < SellingPrice_Records; i++) {    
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

function SellingPrice_OnChangeCurrency(index) {
    var sCurrency, sTemp, dblConversionRate, jCurrID;

    sCurrency = GetValueByID('cboSampleCurrency_' + index, 'vcbo');

    for (i = SellingPrice_Heading_Rows; i < SellingPrice_Records; i++) {
       if (i != index)
       {
            sTemp = GetValueByID('cboSampleCurrency_' + i, 'vcbo');//txtConversionRate_
            if(sTemp == sCurrency)
            {
                    dblConversionRate = getNumeric(GetValueByID('txtConversionRate_' + i));
                    SetValueByID('txtConversionRate_' + index, '', dblConversionRate);
                    SellingPrice_ComputedPrice(index);
                    return;
            }
        }
     }

    // ---- Use AJAX to get Conv Rate --------------------------------------------
//    jCurrID = GetValueByID('cboCurrency_Sample', 'vcbo');
    var jReturnValue = SmplEntry.GetCurrencyConversionRate(sCurrency);
    jConvRate = getNumeric(jReturnValue.value);
    if (jConvRate > 0) SetValueByID('txtConversionRate_' + index, '', jConvRate);
    SellingPrice_ComputedPrice(index);
    // ---------------------------------------------------------------------------
}

function SellingPrice_OnChangeSampleCurency() {
//    var sCurrency, sTemp, dblConversionRate, jCurrID;

//    
//    jCurrID = GetValueByID('cboCurrency_Sample', 'vcbo');
//    for (i = SellingPrice_Heading_Rows; i < SellingPrice_Records; i++) {

//        // ---- Use AJAX to get Conv Rate --------------------------------------------
//        sCurrency = GetValueByID('cboSampleCurrency_' + i, 'vcbo');
//        var jReturnValue = SmplEntry.GetCurrencyConversionRate(jCurrID, sCurrency);
//        jConvRate = getNumeric(jReturnValue.value);
//        if (jConvRate > 0) SetValueByID('txtConversionRate_' + i, '', jConvRate);
//        SellingPrice_ComputedPrice(i);
//        // ---------------------------------------------------------------------------
//           
//    }
}

function SellingPrice_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkInclude', 'chk', IsChecked, SellingPrice_Records, false);
    SellingPrice_CalcComputedPrice();
}

// ========================== Save ================================================================
function SellingPrice_Save() {

    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|', sVal, sIsIncluded, sConvertionRate;
    var sSamplePaymentTerm, sCSRowID, sSamplePriceTerm, sSampleCurrency, sOrderQty, sPrice, sComputedPrice, sRemarks, sComponentValueModified, sIsComputable;
    
    for (i = SellingPrice_Heading_Rows; i < SellingPrice_Records; i++) {
    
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
                SellingPrice_SetIndex(i);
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
                SellingPrice_SetIndex(i);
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
