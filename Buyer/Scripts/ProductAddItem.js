// ============= Constants ========================================================================
//------ Constants ------//
var tblProductAddItem = null;
var ProductAddItem_Cols = 0;
var ProductAddItem_Heading_Rows = 0;
var ProductAddItem_Records = 0;
var ProductAddItem_ListIndex = -1;
var ProductAddItem_Mode = 0;
var ProductAddItem_ComposMode = 0;
var ProductAddItem_ScreenType = 0;
var ProductAddItem_OfferPricing = 0;
var ProductAddItem_CurrentIndex = 0;
//var ProductOfferAddItem_POTypeID = 0;
var POTypes = '';


function ProductAddItem_setVars(iMode, iScreenType, iCompos, sPOTypes, iOfferPricing) {
    var sHeading = "";
    ProductAddItem_Mode = iMode;
    ProductAddItem_ScreenType = iScreenType;
    ProductAddItem_ComposMode = iCompos;
    ProductAddItem_OfferPricing = iOfferPricing;
    tblProductAddItem = GetObjectByID('ProductAddItem_Table');
    POTypes = sPOTypes;
    sHeading = strHeading = "Item Descr"
    ProductAddItem_Cols=1
   // ProductAddItem_putHeading(sHeading);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ProductAddItem_SetIndex(iNewIndex) {
    if (iNewIndex >= ProductAddItem_Records) return;
    if (iNewIndex == ProductAddItem_ListIndex) return;
    ProductAddItem_ListIndex = iNewIndex;
    jsTableSelectRow(tblProductAddItem, iNewIndex, ProductAddItem_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ProductAddItem_putHeading(sHeading) {
    if (tblProductAddItem == null) return;

    var i, iCol, iwidth, objRow, objCell, aCells;

    objRow = tblProductAddItem.rows[0];
    if (objRow == undefined) {
        objRow = tblProductAddItem.insertRow(ProductAddItem_Records);
        ProductAddItem_Records++;
    }
    ProductAddItem_Heading_Rows++;

    aCells = sHeading.split("|");
    ProductAddItem_Cols = 1;

    for (i = 0, iCol = 0; i < aCells.length; i++) {
        if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue;

        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = aCells[i];

        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 4) ? "20%" : "5%") : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    return objCell;
}

function ProductAddItem_addItem(strItemID, strItemCode, strItemDescr,sRowID) {
    if (tblProductAddItem == null) return;

    var i, iCol, iRow, sHTML, sAlign, iwidth, objRow, objCell, sRowID;

    iRow = ProductAddItem_Records;
    objRow = tblProductAddItem.insertRow(iRow);
    ProductAddItem_Records++;
    
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
//    'objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
//   ' objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   // if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ProductAddItem_Heading_Rows);

    for (i = 0, iCol = 0; i < ProductAddItem_Cols; i++) {
        if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue;

        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0:  // Item Code
                sHTML = "";
                    sHTML += "<input type='text' name='txtItemCode_" + (iRow) + "' id='txtItemCode_" + (iRow) + "'  "
                          + " value='" + strItemCode + "' readonly class='TxtBox1' style='background-color: transparent; text-align: left; width:93%;' />"
                          + "<input type='hidden' name='hdItemID_" + iRow + "' id='hdItemID_" + iRow + "' "
                          + " value='" + strItemID + "' " + " "
                          + " />";
                break;
//            case 1:  // Item Descr
//                sHTML = "";
//                    sHTML += "<input type='text' name='txtItemDescr_" + (iRow) + "' id='txtItemDescr_" + (iRow) + "'  "
//                        + " value='" + strItemDescr + "' readonly class='TxtBox1' style='background-color: transparent; text-align: left; width:70px;' />";
//                break;

        } // switch
        
        objCell.innerHTML = sHTML;
        //objCell.nowrap;
        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 4) ? "20%" : "5%") : "1%");
        sAlign = ((i == 1) ? "left" : "center");
        //jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iwidth);
       // jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }    // for
    objRow.setAttribute("onclick", "ProductAddItem_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================
function ProductAddItem_DeleteRow(iIndex) {
    if (iIndex > ProductAddItem_Records) return;
    tblProductAddItem.deleteRow(iIndex);
}
// ============= Form Functionality ===============================================================
// ============= Swap Rows =====================================================================
function ProductAddItem_SwapRow(i, j) {

    SwapValueByID('ancProductOfferAddItem_ItemCode', 'html', i, j);
    SwapValueByID('txtProductOfferAddItem_Particulars', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Rate', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Qty', '', i, j);

    SwapValueByID('txtProductOfferAddItem_txtColor', '', i, j);

    SwapValueByID('ancProductOfferAddItem_SrNo', 'html', i, j);
    SwapAttributeByID('ancProductOfferAddItem_SrNo', 'anc', 'onClick', i, j);

    SwapValueByID('txtProductOfferAddItem_Finish', '', i, j);
    SwapValueByID('txtProductOfferAddItem_InnerQty', '', i, j);

    SwapValueByID('txtProductOfferAddItem_MasterQty', '', i, j);
    SwapValueByID('txtProductOfferAddItem_totValue', '', i, j);
    SwapValueByID('txtProductOfferAddItem_totCarton', '', i, j);
    SwapValueByID('txtProductOfferAddItem_CBM', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Weight', '', i, j);

    SwapValueByID('txtProductOfferAddItem_totCBM', '', i, j);
    SwapValueByID('txtProductOfferAddItem_ItemRemarks', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Composition', '', i, j);
    SwapValueByID('chkProductOfferAddItem_Remove', 'chk', i, j);

    SwapValueByID('chkProductOfferAddItem_Remove', '', i, j);

    SwapValueByID('hdProductOfferAddItem_ItemID', '', i, j);
    SwapValueByID('hdProductOfferAddItem_POItemDtl', '', i, j);
    SwapValueByID('hdProductOfferAddItem_Colorid', '', i, j);
    SwapValueByID('hdProductOfferAddItem_SrID', '', i, j);
    SwapValueByID('hdProductOfferAddItem_IsColor', '', i, j);

    SwapValueByID('hdProductOfferAddItem_Composition', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Composition', '', i, j);

    SwapValueByID('txtProductOfferAddItem_Vendor', '', i, j);
    SwapValueByID('hdProductOfferAddItem_VendorID', '', i, j);
}

// ============= Save Item =====================================================================
function ProductAddItem_Save() {
    var i, str = '', strFldSep = "!~|", sID, aVal;
    var strPrice = '', strFldSepPrice = "!~|";

    for (i = ProductAddItem_Heading_Rows; i < ProductAddItem_Records; i++) {

        str += (IsBlank(str) ? "" : "|~!")
                    + GetValueByID('hdItemID_' + i);
      
    }
    SetValueByID('hdItemDtl', '', str);
    return true;
}

// ============= Add Item =====================================================================
function AddFromItem(ItemID_colorID) {
    var strMsg = '', CompanyID = '', CustomerID = '', VendorID = '';

    if (AjaxObj == null) return;

    var xarr = ItemID_colorID.split('|');
    if (GetObjectByID('hdCompanyID') != null) CompanyID = GetValueByID('hdCompanyID', '');
    if (GetObjectByID('hdCustomerID') != null) CustomerID = GetValueByID('hdCustomerID', '');
    if (GetObjectByID('hdVendorID') != null) VendorID = GetValueByID('hdVendorID', '');


    for (i = ProductAddItem_Heading_Rows; i < ProductAddItem_Records; i++) {
        // Validate Duplicacy

        if (allTrim(GetValueByID('hdProductOfferAddItem_ItemID_' + i)) == allTrim(xarr[0]) && allTrim(GetValueByID('hdProductOfferAddItem_Colorid_' + i)) == allTrim(xarr[1])) {
            ProductAddItem_SetIndex(i);
            return;
        }
    }
    strMsg = ProductOfferEntry.AddSelectedItem(xarr[0], xarr[1], CompanyID, CustomerID, VendorID).value;
    eval(strMsg);
    ProductAddItem_SetIndex(ProductAddItem_Records - 1);
}


function ProductOfferAddItem_SetValue(jIdx) {
    var sRowID, optValue, chkValue;

    sRowID = GetValueByID('hdProductOfferAddItem_POItemDtl_' + ProductAddItem_ListIndex);
    optValue = GetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, 'chk');
    chkValue = GetValueByID('chkProductOfferAddPrice_Include_' + sRowID + '_' + jIdx, 'chk');

    if (optValue && chkValue) {
        SetValueByID('txtProductOfferAddItem_Rate_' + ProductAddItem_ListIndex, '', GetValueByID('hdProductOfferAddPrice_Price_' + sRowID + '_' + jIdx));
        ProductAddItem_Calculate(1, ProductAddItem_ListIndex, GetValueByID('txtProductOfferAddItem_Rate_' + ProductAddItem_ListIndex));
        SetValueByID('txtProductOfferAddItem_Qty_' + ProductAddItem_ListIndex, '', GetValueByID('hdProductOfferAddPrice_Qty_' + sRowID + '_' + jIdx));
        ProductAddItem_Calculate(4, ProductAddItem_ListIndex, GetValueByID('txtProductOfferAddItem_Qty_' + ProductAddItem_ListIndex));
    }

    if (!chkValue) SetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, 'chk', 0);
    SetAttributeByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, '', 'disabled', !chkValue);
}

function Item_HelpSelected() {
    var i, oTxt, jComponentID, arrIDs, str, strID, strDs;
    // ----- Fetch Selected Value ------------------------------------
    strDs = GetValueByID('hdItem_AddRowDs');
    strID = GetValueByID('hdItem_AddRowID');
    SetValueByID('hdItem_AddRowDs', '', ''); SetValueByID('hdItem_AddRowID', '', '');
    if (IsBlank(strDs) || IsBlank(strID)) return;
    // --- Check If Duplicate --------------
    for (i = ProductAddItem_Heading_Rows; i < ProductAddItem_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdItemID_' + i) == strID) {
            ProductAddItem_SetIndex(i);
            return;
        }
    }
    // --- Insert Row ----------------------
        ProductAddItem_addItem(strID,strDs,strDs,ProductAddItem_Records-1);
        
//    // --- Focus on New Row ----------------
   ProductAddItem_SetIndex(ProductAddItem_Records - 1);
}

// ================================================================================================
