// ============= Constants ========================================================================
//------ Constants ------//
var tblInvoiceMaterialCatgCommodity = null;
var InvoiceMaterialCatgCommodity_Cols = 0;
var InvoiceMaterialCatgCommodity_Heading_Rows = 0;
var InvoiceMaterialCatgCommodity_Records = 0;
var InvoiceMaterialCatgCommodity_ScreenType = 0;
var InvoiceMaterialCatgCommodity_CSRowID = '';
var InvoiceMaterialCatgCommodity_RowIndex = 0;

var InvoiceMaterialCatgCommodity_ListIndex = -1;
var InvoiceMaterialCatgCommodity_C1Win = '';
var InvoiceMaterialCatgCommodity_Mode = 0;

var InvoiceMaterialCatgCommodity_MaterialHasColor = 0;
var InvoiceMaterialCatgCommodity_StyleSizeList = '';
var InvoiceMaterialCatgCommodity_IsValidated = true;
var InvoiceMaterialCatgCommodity_CurrencyDs = '';

function DisplayFormHeader() {
    var sVal = '', sVal1 = '';

    // PO
    sVal = InvoiceMaterialCatgCommodity_GetValueByID('ancPONo_' + InvoiceMaterialCatgCommodity_RowIndex, 'html');
    SetValueByID('tdPONo', 'html', sVal);

    // Item Description
    sVal = InvoiceMaterialCatgCommodity_GetValueByID('ancCustRef_' + InvoiceMaterialCatgCommodity_RowIndex, 'html');
    SetValueByID('tdCustRef', 'html', sVal);

    // Rate
    sVal = InvoiceMaterialCatgCommodity_CurrencyDs + ' ' + InvoiceMaterialCatgCommodity_GetValueByID('hdNetPrice_' + InvoiceMaterialCatgCommodity_RowIndex);
    SetValueByID('tdPrice', 'html', sVal);

    sVal = InvoiceMaterialCatgCommodity_GetValueByID('hdNetPrice_' + InvoiceMaterialCatgCommodity_RowIndex);
    SetValueByID('hdPrice', '', sVal);

}

function InvoiceMaterialCatgCommodity_AddDefaultItem() {
    var str = '', strMsg = '', aRows;
    str = InvoiceMaterialCatgCommodity_GetValueByID('hdInvCommodities_' + InvoiceMaterialCatgCommodity_RowIndex);

    strMsg = AjaxObj.AddItem(str, InvoiceMaterialCatgCommodity_CSRowID).value;
    if (strMsg == null || IsBlank(strMsg)) {
    }
    else {
        aRows = strMsg.split(')ROW(');
        for (i = 0; i < aRows.length; i++) {
            eval(aRows[i]);
        }
    }
}

function InvoiceMaterialCatgCommodity_setVars(iMode, iScreenType, strC1Win, strCSRowID, iRowIndex) {
    var sVal = '';

    tblInvoiceMaterialCatgCommodity = GetObjectByID('InvoiceMaterialCatgCommodity_Table');
    InvoiceMaterialCatgCommodity_Mode = iMode;
    InvoiceMaterialCatgCommodity_ScreenType = iScreenType;
    InvoiceMaterialCatgCommodity_C1Win = strC1Win;
    InvoiceMaterialCatgCommodity_CSRowID = strCSRowID;
    InvoiceMaterialCatgCommodity_RowIndex = iRowIndex;
    InvoiceMaterialCatgCommodity_CurrencyDs = InvoiceMaterialCatgCommodity_GetValueByID('cboCurrency', 'cbo');

    // ------- Set Form Header -----------------------------------------
    DisplayFormHeader();
    // -----------------------------------------------------------------
   
    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.";
    sVal += "|<input type='checkBox' name='chkInvoiceMaterialCatgCommodity_ApplicabilityAll' id='chkInvoiceMaterialCatgCommodity_ApplicabilityAll' onclick=InvoiceMaterialCatgCommodity_CheckAllRow(this.checked) style='visibility:hidden' />";
    sVal += "|Category|Weight</br>(Kgs)|Price</br>(" + InvoiceMaterialCatgCommodity_CurrencyDs+')';
   

    InvoiceMaterialCatgCommodity_putHeading(sVal);
    // -----------------------------------------------------------------
}

function InvoiceMaterialCatgCommodity_GetValueByID(sObj, sType) {
    var sVal = '';
    if (!IsBlank(InvoiceMaterialCatgCommodity_C1Win))
        sVal = GetParentWindowValueByID(sObj, sType);
    else
        sVal = GetParentValueByID(sObj, sType);
    return sVal;
}

function InvoiceMaterialCatgCommodity_SetValueByID(sObj, sType, sVal) {
    if (!IsBlank(InvoiceMaterialCatgCommodity_C1Win))
        SetParentWindowValueByID(sObj, sType, sVal);
    else
        SetParentValueByID(sObj, sType, sVal);
}

function InvoiceMaterialCatgCommodity_SetAttributeByID(sObj, sType, sAttribute, sValue) {
    if (!IsBlank(InvoiceMaterialCatgCommodity_C1Win))
        SetParentWindowAttributeByID(sObj, sType, sAttribute, sValue)
    else
        SetParentAttributeByID(sObj, sType, sAttribute, sValue);
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function InvoiceMaterialCatgCommodity_SetIndex(iNewIndex) {
    if (iNewIndex >= InvoiceMaterialCatgCommodity_Records) return;
    if (iNewIndex == InvoiceMaterialCatgCommodity_ListIndex) return;
    InvoiceMaterialCatgCommodity_ListIndex = iNewIndex;
    jsTableSelectRow(tblInvoiceMaterialCatgCommodity, iNewIndex, InvoiceMaterialCatgCommodity_Heading_Rows);
}
// ================================================================================================


// ============= Heading & Add ====================================================================
function InvoiceMaterialCatgCommodity_putHeading(sHeading) {
    if (tblInvoiceMaterialCatgCommodity == null) return;

    var i, iWidth, objRow, objCell, aCells, sHtml;

    // ------- Row 1 ---------------------------------------------------
    objRow = tblInvoiceMaterialCatgCommodity.rows[0];
    if (objRow == undefined) {
        objRow = tblInvoiceMaterialCatgCommodity.insertRow(InvoiceMaterialCatgCommodity_Records);
        InvoiceMaterialCatgCommodity_Records++;
    }
    InvoiceMaterialCatgCommodity_Heading_Rows++;

    aCells = sHeading.split("|");
    InvoiceMaterialCatgCommodity_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {

        objCell = objRow.insertCell(i);

        sHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";

        iWidth = ((i == 0 || i == 1) ? "1%" : "33%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------
}

function InvoiceMaterialCatgCommodity_addItem(sCatgID, sCategory, sWeight, sPrice) {
    if (tblInvoiceMaterialCatgCommodity == null) return;

    var i, iRow, iCol, sHTML, sAlign, iWidth, objRow, objCell, bIsRowChecked = true;
    
        iRow = InvoiceMaterialCatgCommodity_Records;
        objRow = tblInvoiceMaterialCatgCommodity.insertRow(iRow);
        InvoiceMaterialCatgCommodity_Records++;

//        objRow.setAttribute("id", iRow); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        for (i = 0, iCol = 0; i < InvoiceMaterialCatgCommodity_Cols; i++) {
            objCell = objRow.insertCell(iCol++);
            sAlign = "left";
            switch (i) {
                case 0: // Sr. No.
                    sHTML = "<span class='questext2'>" + (iRow - InvoiceMaterialCatgCommodity_Heading_Rows + 1) + ".&nbsp;</span>";
                    sHTML += "<input type='hidden' id='hdInvoiceMaterialCatgCommodity_CatgoryID_" + iRow + "' name='hdInvoiceMaterialCatgCommodity_CatgoryID_" + iRow + "' value='" + sCatgID + "' />";                    
                    sAlign = "right";
                    break;
                case 1: // Include
                    sHTML = "<input type='checkbox' id='chkInvoiceMaterialCatgCommodity_Applicability_" + iRow + "' name='chkInvoiceMaterialCatgCommodity_Applicability_" + iRow + "' "
                        + " " + ((InvoiceMaterialCatgCommodity_Mode < 1) ? " disabled " : "") + " "
                        + " " + (bIsRowChecked ? " checked " : "") + " "
                        + " value='1' />";
                    sAlign = "center";
                    break;
                case 2: // Category
                    sHTML = "<span class='questext2' id='spnInvoiceMaterialCatgCommodity_CatgoryDs_" + iRow + "' name='spnInvoiceMaterialCatgCommodity_CatgoryDs_" + iRow + "'>" + sCategory + "&nbsp;</span>";
                    sAlign = "center";
                    break;
                case 3: // Weight
                    sHTML = "<input type='text' name='txtInvoiceMaterialCatgCommodity_Weight_" + iRow + "' id='txtInvoiceMaterialCatgCommodity_Weight_" + iRow + "' "
                        		+ " " + ((InvoiceMaterialCatgCommodity_Mode > 0) ? " onblur='InvoiceMaterialCatgCommodity_OnChange(this,0)' " : " readonly ") + " "
                        		+ " value='" + roundfloat(sWeight, 3) + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:90%; background-color: transparent; text-align: right' />";
                    sAlign = "right";
                    break;
                case 4: // Price
                    sHTML = "<input type='text' name='txtInvoiceMaterialCatgCommodity_Price_" + iRow + "' id='txtInvoiceMaterialCatgCommodity_Price_" + iRow + "' "
                        		+ " " + ((InvoiceMaterialCatgCommodity_Mode > 0) ? " onblur='InvoiceMaterialCatgCommodity_OnChange(this,1)' " : " readonly ") + " "
                        		+ " value='" + roundfloat(sPrice, 2) + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:90%; background-color: transparent; text-align: right' />";
                    sAlign = "right";
                    break;
                default:         // 
                    continue;
                    break;
            } //Switch
            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";

            iWidth = ((i == 0 || i == 1) ? "1%" : "33%");
            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);

        } //For        

      objRow.setAttribute("onclick", "InvoiceMaterialCatgCommodity_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
      SetAttributeByID('chkInvoiceMaterialCatgCommodity_ApplicabilityAll', 'chk', 'visibility', (InvoiceMaterialCatgCommodity_Mode > 0 && InvoiceMaterialCatgCommodity_Records > InvoiceMaterialCatgCommodity_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================
//function InvoiceMaterialCatgCommodity_Footer(sFooterName, sFieldName, sDefectCount, iRowID, iMode) {
//    if (tblInvoiceMaterialCatgCommodity == null) return;
//    var i, j, iRow, sHTML, objRow, objCell, aDefectCount, iVal;

//    aDefectCount = sDefectCount.split("|");
//    iRow = getNumeric(InspectionReportEntryWorkManShipDefectPoints_Records) + iRowID;
//    objRow = tblInspectionReportEntryWorkManShipDefectPoints.insertRow(iRow);
//    //InspectionReportEntryWorkManShipDefectPoints_Records++;

//    //objRow.setAttribute("id", iRow); 	//-- assign listindex --//
//    objRow.style.backgroundColor = TABLE_FOOTER_COLOR;
//    objRow.style.color = TABLE_FOOTER_FORECOLOR;

//    for (i = 0; i < 6; i++) {
//        objCell = objRow.insertCell(i);
//        switch (i) {
//            case 0: 		 // Name
//                objCell.colSpan = "6";
//                sHTML = "<span name='div" + sFieldName + "' id='div" + sFieldName + "' class='questext2 bold'>&nbsp;" + sFooterName + "&nbsp;</span>";
//                break;

//            case 1:           // Critical
//            case 2:           // Major
//            case 3:           // Minor
//                j = i - 1;
//                sHTML = "<input type='text' name='txt" + sFieldName + j + "' id='txt" + sFieldName + j + "' "
//                    + " " + ((iMode > 0) ? " onblur='InspectionReportEntryWorkManShipDefectPoints_CalcPeicesCountAll()'" : " readOnly ") + " "
//                    + " value='" + ((aDefectCount.length > j && getInteger(aDefectCount[j]) > 0) ? getInteger(aDefectCount[j]) : ((iMode > 0) ? "0" : "-")) + "' "
//                    + " class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
//                break;

//            case 4:          // Total
//                sHTML = "&nbsp;";
//                if (sFieldName.indexOf('Permissible') < 1) {
//                    iVal = getInteger(aDefectCount[0]);
//                    if (aDefectCount.length > 1) iVal += getInteger(aDefectCount[1]);
//                    if (aDefectCount.length > 2) iVal += getInteger(aDefectCount[2]);
//                    sHTML = "<input type='text' name='txt" + sFieldName + "T' id='txt" + sFieldName + "T' readonly "
//                    + " value='" + ((iVal > 0) ? iVal : "-") + "' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
//                }
//                break;

//            case 5:          // Space for Comments & Remove
//                objCell.colSpan = 2 + ((InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0) ? 2 : 0);
//                sHTML = "&nbsp;";
//                break;

//            default: 		// Any column
//                continue;
//                break;
//        } // switch

//        objCell.innerHTML = sHTML;
//        jsTableSetCellFormat(objCell, "lighter", "xx-small", ((i < 1) ? "left" : "center"), "middle", ((i < 1) ? "60%" : "1%"));
//        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
//    }   // for
//}

// ============= Form Functionality ===============================================================

function InvoiceMaterialCatgCommodity_CalcTotalWeight() {
    var strVal = 0.000 ;
    for (i = InvoiceMaterialCatgCommodity_Heading_Rows; i < InvoiceMaterialCatgCommodity_Records; i++) {
        strVal = getNumeric(strVal) + getNumeric(GetValueByID('txtInvoiceMaterialCatgCommodity_Weight_' + i));
    }
    SetValueByID('tdTotalWeight','html',roundfloat(strVal,3)+' Kgs');
}

function InvoiceMaterialCatgCommodity_CalcTotalPrice() {
    var strVal = 0.00;
    for (i = InvoiceMaterialCatgCommodity_Heading_Rows; i < InvoiceMaterialCatgCommodity_Records; i++) {
        strVal = getNumeric(strVal) + getNumeric(GetValueByID('txtInvoiceMaterialCatgCommodity_Price_' + i));
    }
    SetValueByID('tdTotalPrice', 'html', InvoiceMaterialCatgCommodity_CurrencyDs + ' ' + roundfloat(strVal, 2));
    SetValueByID('hdTotalPrice', '', roundfloat(strVal, 2));
}

function InvoiceMaterialCatgCommodity_ValidatePrice() {
    var dPrice, dTotPrice, dVal;
    dPrice = getNumeric(GetValueByID('hdPrice'));
    dTotPrice = getNumeric(GetValueByID('hdTotalPrice'));
    if (dTotPrice > dPrice) {
        for (i = InvoiceMaterialCatgCommodity_Records - 1; i >= InvoiceMaterialCatgCommodity_Heading_Rows; i--) {
            dVal = getNumeric(GetValueByID('txtInvoiceMaterialCatgCommodity_Price_' + i));
            if (dVal > 0) break;
        }
        SetAttributeByID('txtInvoiceMaterialCatgCommodity_Price_' + i, '', 'borderColor', 'red');
        SetAttributeByID('txtInvoiceMaterialCatgCommodity_Price_' + i, '', 'color', 'red');
        InvoiceMaterialCatgCommodity_IsValidated = false;
    }
    else {
        InvoiceMaterialCatgCommodity_IsValidated = true;
    }
}

function InvoiceMaterialCatgCommodity_OnChange(oObj, iOpt) {
    var sVal;
    if (iOpt == 0) {
        sVal = getNumeric(oObj.value);
        oObj.value = roundfloat(sVal, 3);
        InvoiceMaterialCatgCommodity_CalcTotalWeight();
    }
    else {
        sVal = getNumeric(oObj.value);
        oObj.value = roundfloat(sVal, 2);
        InvoiceMaterialCatgCommodity_CalcTotalPrice();
        InvoiceMaterialCatgCommodity_ValidatePrice();
    }    
}

function InvoiceMaterialCatgCommodity_CheckAllRow(IsChecked) {
    SetArrayValueByID('chkInvoiceMaterialCatgCommodity_Applicability', 'chk', IsChecked, InvoiceMaterialCatgCommodity_Records, false)   
}
// ================================================================================================

// ================== OnSelect Material Category ==================================================
function InvoiceMaterialCatgCommodity_OnSelectedCategory() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('hdCatg_AddRowDs');
    sID = GetValueByID('hdCatg_AddRowID');
    SetValueByID('hdCatg_AddRowDs', '', ''); SetValueByID('hdCatg_AddRowID', '', '');
    if (IsBlank(sID)) return;

    // --- Check If Duplicate --------------
    for (i = InvoiceMaterialCatgCommodity_Heading_Rows; i < InvoiceMaterialCatgCommodity_Records; i++) {
        aVal = GetValueByID('hdInvoiceMaterialCatgCommodity_CatgoryID_' + i, '');
        if (aVal == sID) {
            InvoiceMaterialCatgCommodity_SetIndex(i);
            return;
        }
    }
    InvoiceMaterialCatgCommodity_addItem(sID, sDs, 0.000, 0.00);
    InvoiceMaterialCatgCommodity_SetIndex(i);
}
// ================================================================================================


// ========================== Save ================================================================
function InvoiceMaterialCatgCommodity_Submit() {
    if (!InvoiceMaterialCatgCommodity_IsValidated) {
        alert('Rate assiged in Invoice is Not Matched');
        SetAttributeByID('txtInvoiceMaterialCatgCommodity_Price_' + (InvoiceMaterialCatgCommodity_Records - 1), '', 'focus', '');
        //return;
    }
    var iRow, iCol, IsRowChecked, IsSizeChecked, sMsg = '', str = '', sCatgID, sWeight, sPrice, sTotalWeight = 0, sTotalPrice = 0;
    
    for (iRow = InvoiceMaterialCatgCommodity_Heading_Rows; iRow < InvoiceMaterialCatgCommodity_Records; iRow++) {

        sMsg = ''; sCatgID = ''; sCatgDs = ''; sWeight = ''; sPrice = '';

        // Initialize Row Variables
        IsRowChecked = GetValueByID('chkInvoiceMaterialCatgCommodity_Applicability_' + iRow, 'chk');
        sCatgID = GetValueByID('hdInvoiceMaterialCatgCommodity_CatgoryID_' + iRow);
        sCatgDs = GetValueByID('spnInvoiceMaterialCatgCommodity_CatgoryDs_' + iRow, 'html');
        sWeight = GetValueByID('txtInvoiceMaterialCatgCommodity_Weight_' + iRow);
        sPrice = GetValueByID('txtInvoiceMaterialCatgCommodity_Price_' + iRow);
        
        // Check If Selected and Validate        
        if (!IsRowChecked) continue;


            // Validation
            sMsg = "";

            if (getNumeric(sWeight) == 0 || getNumeric(sPrice) == 0) {
                    sMsg = "Please Enter Weight and Price";
                }
         
            if (!IsBlank(sMsg)) {
                InvoiceMaterialCatgCommodity_SetIndex(iRow); 	//-- assign listindex --//
                alert(sMsg);
                return;
            }


        // Build String
        str += (!IsBlank(str) ? ")ROW(" : "")
                + sCatgID + ")COL(" + sCatgDs + ")COL(" + sWeight + ")COL(" + sPrice;

        sTotalWeight = sTotalWeight + getNumeric(sWeight);
        sTotalPrice = sTotalPrice + getNumeric(sPrice);
    }
 
    InvoiceMaterialCatgCommodity_SetValueByID('hdInvCommodities_' + InvoiceMaterialCatgCommodity_RowIndex, '', str);
    InvoiceMaterialCatgCommodity_SetValueByID('hdTotalPrice_' + InvoiceMaterialCatgCommodity_RowIndex, '', roundfloat(sTotalPrice, 2));
    InvoiceMaterialCatgCommodity_SetValueByID('hdNetWeight_' + InvoiceMaterialCatgCommodity_RowIndex, '', roundfloat(sTotalWeight, 3));    
    InvoiceMaterialCatgCommodity_SetAttributeByID('btnNetWeight', '', 'click', '');

    jsC1Window_Hide(InvoiceMaterialCatgCommodity_C1Win);
}
// ================================================================================================
