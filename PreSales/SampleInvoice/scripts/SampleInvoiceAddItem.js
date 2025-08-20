// ============= Constants ========================================================================
//------ Constants ------//
var tblSampleInvoiceAddItem = null;
var SampleInvoiceAddItem_Cols = 0;
var SampleInvoiceAddItem_Heading_Rows = 0;
var SampleInvoiceAddItem_Records = 0;

var SampleInvoiceAddItem_ListIndex = -1;
var SampleInvoiceAddItem_Mode = 0;

function SampleInvoiceAddItem_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    SampleInvoiceAddItem_Mode = iMode;

    tblSampleInvoiceAddItem = GetObjectByID('SampleInvoice_Table');

    sVal = "Sr No.|Item Code|Particular|Color|Sample Qty|Price|Amount|CBM|Net Weight|Gross Weight|Remove";

    SampleInvoiceAddItem_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SampleInvoiceAddItem_SetIndex(iNewIndex) {
    if (iNewIndex >= SampleInvoiceAddItem_Records) return;
    if (iNewIndex == SampleInvoiceAddItem_ListIndex) return;
    SampleInvoiceAddItem_ListIndex = iNewIndex;
    jsTableSelectRow(tblSampleInvoiceAddItem, iNewIndex, SampleInvoiceAddItem_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SampleInvoiceAddItem_putHeading(sHeading) {
    if (tblSampleInvoiceAddItem == null) return;

    var i, iwidth, objRow, objCell, aCells;

    objRow = tblSampleInvoiceAddItem.rows[0];
    if (objRow == undefined) {
        objRow = tblSampleInvoiceAddItem.insertRow(SampleInvoiceAddItem_Records);
        SampleInvoiceAddItem_Records++;
    }
    SampleInvoiceAddItem_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SampleInvoiceAddItem_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = aCells[i];

         iwidth = ((i==0) ? "2%" : (i== 2) ? "32%" : "6%");

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    return objCell;
}

function SampleInvoice_AddItem(strItemID, strRefID, strItemCode, strParticulars, strColorID, strColor, strQty, strPrice, strAmount,
        strCBM, strGrossWeight, strNetWeight, stype, sRowID, iStatus, ItemStatus, strInnerQty, strMasterQty) {    
    if (tblSampleInvoiceAddItem == null) return;
   
    var i, iRow, iVal, sVal, sHTML, sAlign, iwidth, objRow, objCell;

    SampleInvoiceAddItem_Cols = 10;
    iRow = SampleInvoiceAddItem_Records;
    objRow = tblSampleInvoiceAddItem.insertRow(iRow);
    SampleInvoiceAddItem_Records++;
    
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - SampleInvoiceAddItem_Heading_Rows);

    for (i = 0; i <= SampleInvoiceAddItem_Cols; i++) {
        strStatusValue = "";
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:  // Item Code
                sHTML = "<input type='text' readonly name='txtSampleInvoice_ItemCode_" + (iRow) + "'  id='txtSampleInvoice_ItemCode_" + (iRow) + "' "
                          + " value='" + strItemCode + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;'  "
                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
                break;
            case 2:  // Particulars
                sHTML = "<input type='text' name='txtSampleInvoice_Particulars_" + (iRow) + "' id='txtSampleInvoice_Particulars_" + (iRow) + "'  "
                          + " value = '" + strParticulars + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;'   "
                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
                break;
            case 3:  // Color 
                sHTML = "<input type='text' readonly name='txtSampleInvoice_Color_" + (iRow) + "' id='txtSampleInvoice_Color_" + (iRow) + "'  "
                          + " value='" + strColor + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;'  />";
                break;
            case 4:  // Qty 
                sHTML = "<input type='text' name='txtSampleInvoice_Qty_" + (iRow) + "' id='txtSampleInvoice_Qty_" + (iRow) + "'  "
                          + " value='" + strQty + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
                          + " onblur='Calculate(" + iRow + ");CalculateCBMnWeight(" + iRow + ")' " 
                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
                break;
//            case 5:  // InnerQty 
//                sHTML = "<input type='hidden' name='txtSampleInvoice_InnerQty_" + (iRow) + "' id='txtSampleInvoice_InnerQty_" + (iRow) + "'  "
//                          + " value='" + strInnerQty + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
//                          + " onblur='Calculate(" + iRow + ");CalculateCBMnWeight(" + iRow + ")' " 
//                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
//                break;
//            case 6:  // MasterQty 
//                sHTML = "<input type='text' name='txtSampleInvoice_MasterQty_" + (iRow) + "' id='txtSampleInvoice_MasterQty_" + (iRow) + "'  "
//                          + " value='" + strMasterQty + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
//                          + " onblur='Calculate(" + iRow + ");CalculateCBMnWeight(" + iRow + ")' " 
//                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
//                break;
            case 5:  // Price
                sHTML = "<input type='text' name='txtSampleInvoice_UnitPrice_" + (iRow) + "' id='txtSampleInvoice_UnitPrice_" + (iRow) + "'  "
                          + " value='" + strPrice + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
                          + " onblur='Calculate(" + iRow + ");' " + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + "/>";
                break;
            case 6:  // Amount
                sHTML = "<input type='text' name='txtSampleInvoice_Amount_" + (iRow) + "' id='txtSampleInvoice_Amount_" + (iRow) + "'  "
                          + " value='" + strAmount + "' class='InputNoBorder questext2'  "
                          + " style='background-color: transparent; text-align: right; width:99%;' onblur='checkMoney(this,0)'  readonly />";
                break;

            case 7:  // CBM 
                sHTML = "<input type='text' name='txtSampleInvoice_CBM_" + (iRow) + "' id='txtSampleInvoice_CBM_" + (iRow) + "'  "
                          + " value='" + strCBM + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'   "
                          + " onblur='CalculateCBMnWeight(" + iRow + ")'  " + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + "/>";
                break;
            case 8:  // NetWeight                
                sHTML = "<input type='text' name='txtSampleInvoice_NetWeight_" + (iRow) + "' id='txtSampleInvoice_NetWeight_" + (iRow) + "'  "
                          + " value='" + strNetWeight + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  readonly  />";
                break;
            case 9:  // GrossWeight
                sHTML = "<input type='text' name='txtSampleInvoice_GrossWeight_" + (iRow) + "' id='txtSampleInvoice_GrossWeight_" + (iRow) + "'  "
                          + " value='" + strGrossWeight + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
                          + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " />";
                break;
            case 10:  // Remove 
                sHTML = "<input type='checkbox' id='chkSampleInvoice_ItemRemove_" + (iRow) + "' name='chkSampleInvoice_ItemRemove_" + (iRow) + "'  "
                          + " value='" + sRowID + '|' + strItemCode + "' " + ((SampleInvoiceAddItem_Mode > 0 && iStatus == 0) ? '' : ' disabled ') + " />";
                break;
            default: // Sr No
                switch (ItemStatus) {
                    case "65":
                        strStatusValue = "icon_close";
                        break;
                    case "50":
                        strStatusValue = "icon_cross";
                        break;
                    case "20":
                        strStatusValue = "icon_hold";
                        break;
                    case "0":
                        strStatusValue = "icon_open";
                        break;
                    default:
                        strStatusValue = "";
                        break;
                }
                sHTML = "&nbsp;" + (iRow) + ".&nbsp;"
                //sHTML += "<img style='cursor: pointer' src=jRootPath + '/sysimages/" + strStatusValue + "_black.gif' />"
                sHTML += "<input type='hidden' name='hdSampleInvoice_ItemID_" + iRow + "' id='hdSampleInvoice_ItemID_" + iRow + "' value='" + strItemID + "' />"
                        + "<input type='hidden' name='hdSampleInvoice_RefId_" + iRow + "' id='hdSampleInvoice_RefId_" + iRow + "' value='" + strRefID + "' />"
                        + "<input type='hidden' name='hdSampleInvoice_Type_" + iRow + "' id='hdSampleInvoice_Type_" + iRow + "' value='" + stype + "' />"
                        + "<input type='hidden' name='hdSampleInvoice_ColorID_" + (iRow) + "' id='hdSampleInvoice_ColorID_" + (iRow) + "' value='" + strColorID + "' />"
                        + "<input type='hidden' name='hdSampleInvoice_POItemDtl_" + iRow + "' id='hdSampleInvoice_POItemDtl_" + iRow + "' value='" + sRowID + "' />";
        } // switch

        objCell.innerHTML = sHTML;
        objCell.nowrap;

        sAlign = ((i == 0 || i == 10) ? "center" : "left");
        iwidth = ((i == 0) ? "2%" : (i == 2) ? "35%" : "7%");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }   // for
    objRow.setAttribute("onclick", "SampleInvoiceAddItem_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Swap Rows =====================================================================
function SampleInvoiceAddItem_SwapRow(i, j) {

    SwapValueByID('txtSampleInvoice_ItemCode', '', i, j);
    SwapValueByID('hdSampleInvoice_ItemID', '', i, j);
    SwapValueByID('hdSampleInvoice_RefId', '', i, j);
    SwapValueByID('hdSampleInvoice_Type', '', i, j);

    SwapValueByID('txtSampleInvoice_Particulars', '', i, j);
    SwapValueByID('txtSampleInvoice_Color', '', i, j);
    SwapValueByID('hdSampleInvoice_ColorID', '', i, j);
    SwapValueByID('txtSampleInvoice_Qty', '', i, j);

//    SwapValueByID('txtSampleInvoice_InnerQty', '', i, j);
//    SwapValueByID('txtSampleInvoice_MasterQty', '', i, j);

    SwapValueByID('txtSampleInvoice_UnitPrice', '', i, j);
    SwapValueByID('txtSampleInvoice_Amount', '', i, j);

    SwapValueByID('txtSampleInvoice_CBM', '', i, j);
    SwapValueByID('txtSampleInvoice_GrossWeight', '', i, j);
    SwapValueByID('txtSampleInvoice_NetWeight', '', i, j);
    SwapValueByID('chkSampleInvoice_ItemRemove', 'chk', i, j);
    SwapValueByID('chkSampleInvoice_ItemRemove', '', i, j);
}

// ============= Save Item =====================================================================
function SampleInvoiceAddItem_Save() {
    var i, str = '', strFldSep = "!~|";
    for (i = SampleInvoiceAddItem_Heading_Rows; i < SampleInvoiceAddItem_Records; i++) 
    {
            str += (IsBlank(str) ? "" : "|~!")
                + GetValueByID('hdSampleInvoice_ItemID_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_ItemCode_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_Particulars_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_UnitPrice_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_Qty_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_Amount_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_CBM_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_GrossWeight_' + i)
                + strFldSep + GetValueByID('hdSampleInvoice_ColorID_' + i)
                + strFldSep + GetValueByID('txtSampleInvoice_NetWeight_' + i)
                + strFldSep + GetValueByID('hdSampleInvoice_Type_' + i)
                + strFldSep + GetValueByID('chkSampleInvoice_ItemRemove_' + i, 'nchk')
                + strFldSep + GetValueByID('hdSampleInvoice_POItemDtl_' + i)
                + strFldSep + GetValueByID('hdSampleInvoice_RefId_' + i)
            //  + strFldSep + GetValueByID('txtSampleInvoice_InnerQty_' + i)
            //  + strFldSep + GetValueByID('txtSampleInvoice_MasterQty_' + i)

           //===For Removing inner Qty and Master Qty ============
                + strFldSep + (0)
                + strFldSep + (0)
        }
    SetValueByID('hdItemDtl', '', str);
    return true;
}

// ============= Add Item =====================================================================
function AddFromItem(ItemID_colorID) {
    var strMsg = '', CompanyID = '', CustomerID = '', VendorID = '', sItemID, sColorID, sType, xarr;

    if (AjaxObj == null) return;

    xarr = ItemID_colorID.split('|');  
    if (GetObjectByID('hdCompanyID') != null) CompanyID = GetValueByID('hdCompanyID', '');
    if (GetObjectByID('hdCustomerID') != null) CustomerID = GetValueByID('hdCustomerID', '');
    if (GetObjectByID('hdVendorID') != null) VendorID = GetValueByID('hdVendorID', '');

    strMsg = SampleInvoiceEntry.AddSelectedItem(xarr[0], xarr[1], CompanyID, CustomerID, VendorID,((xarr.length > 2) ? xarr[2] : 0), false).value;

    if (strMsg == null) return;

    xarr = strMsg.split('|');

        for (i = SampleInvoiceAddItem_Heading_Rows; i < SampleInvoiceAddItem_Records; i++) {

        // Validate Duplicacy

        if (allTrim(GetValueByID('hdSampleInvoice_ItemID_' + i)) == allTrim(xarr[0]) && allTrim(GetValueByID('hdSampleInvoice_ColorID_' + i)) == allTrim(xarr[1])) {
            SampleInvoiceAddItem_SetIndex(i)
            return;
        }
    }

    xarr = ItemID_colorID.split('|');  
    strMsg = SampleInvoiceEntry.AddSelectedItem(xarr[0], xarr[1], CompanyID, CustomerID, VendorID, ((xarr.length > 2) ? xarr[2] : 0), true).value;
   
    eval(strMsg);
    SampleInvoiceAddItem_SetIndex(SampleInvoiceAddItem_Records - 1);
    
}

// ============= Delete Rows =====================================================================
function callItemDelete() {
    var jRemove, retVal;
    var j, str = '';
    retVal = false;
    
    for (j = SampleInvoiceAddItem_Heading_Rows; j < SampleInvoiceAddItem_Records; j++) {
        jRemove = GetValueByID('chkSampleInvoice_ItemRemove_' + j, 'chk');
        if (jRemove && GetValueByID('chkSampleInvoice_ItemRemove_' + j, '').substr(0, 3) != 'New') {
            retVal = true;
            str += (IsBlank(str) ? "" : "|~!")
                 + GetValueByID('chkSampleInvoice_ItemRemove_' + j, '')
        }
        if (jRemove && GetValueByID('chkSampleInvoice_ItemRemove_' + j, '').substr(0, 3) == 'New') {
            removeItem(j);        
            j = j - 1;
            SampleInvoiceAddItem_Records = SampleInvoiceAddItem_Records - 1;
        }
    }
    SetValueByID('hdItemDtl', '', str);
    return retVal;
}

function removeItem(iListIndex) {
    var iRow;
    var i;

    for (i = iListIndex; i < SampleInvoiceAddItem_Records - 1; i++) {
        SampleInvoiceAddItem_SwapRow(i, i + 1);
    }
    SampleInvoiceAddItem_DeleteRow(SampleInvoiceAddItem_Records - 1);
}
function SampleInvoiceAddItem_DeleteRow(iIndex) {
    if (iIndex > SampleInvoiceAddItem_Records) return;
    tblSampleInvoiceAddItem.deleteRow(iIndex);
}
// ============= Calculate =====================================================================
function Calculate(Lindex) {
    checkMoney(this, 0);
    if (GetObjectByID('txtSampleInvoice_Qty_' + Lindex, '') == null || GetObjectByID('txtSampleInvoice_UnitPrice_' + Lindex, '') == null || GetObjectByID('txtSampleInvoice_Amount_' + Lindex, '') == null) return;
    if (GetObjectByID('txtSampleInvoice_UnitPrice_' + Lindex, '').length > 1) {
        if (GetValueByID('txtSampleInvoice_Qty_' + Lindex - 1, '') != 0) {
            SetValueByID('txtSampleInvoice_Amount_' + Lindex - 1, '', getNumeric(GetValueByID('txtSampleInvoice_Qty_' + Lindex - 1, '')) * getNumeric(GetValueByID('txtSampleInvoice_UnitPrice_' + Lindex - 1, '')));
        }
    }
    else {
        SetValueByID('txtSampleInvoice_Amount_' + Lindex, '', getNumeric(GetValueByID('txtSampleInvoice_Qty_' + Lindex, '')) * getNumeric(GetValueByID('txtSampleInvoice_UnitPrice_' + Lindex, '')));
    }
}
function CalculateCBMnWeight(Lindex) {
    var strTemp = '';
    var arrL;

    checkMoney(this, 0);
    if (GetObjectByID('txtSampleInvoice_Qty_' + Lindex, '') == null || GetObjectByID('txtSampleInvoice_CBM_' + Lindex, '') == null || GetObjectByID('txtSampleInvoice_NetWeight_' + Lindex, '') == null || GetObjectByID('hdSampleInvoice_ItemID_' + Lindex, '') == null) return;
    if (GetObjectByID('txtSampleInvoice_NetWeight_' + Lindex, '').length > 1 || GetObjectByID('txtSampleInvoice_CBM_' + Lindex, '').length > 1) {
        if (GetValueByID('txtSampleInvoice_Qty_' + Lindex - 1, '') != 0) {
            SetValueByID('txtSampleInvoice_NetWeight_' + Lindex - 1, '', roundfloat(getNumeric(GetValueByID('txtSampleInvoice_CBM_' + Lindex - 1, '')) * getNumeric(GetValueByID('txtSampleInvoice_Qty_' + Lindex - 1, '')), 3));
        }
    }
    else {

        SetValueByID('txtSampleInvoice_NetWeight_' + Lindex, '', roundfloat(getNumeric(GetValueByID('txtSampleInvoice_CBM_' + Lindex, '')) * getNumeric(GetValueByID('txtSampleInvoice_Qty_' + Lindex, '')), 3));

    }
}
// ================================================================================================
