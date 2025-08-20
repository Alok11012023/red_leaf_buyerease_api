// ============= Constants ========================================================================
//------ Constants ------//
var Claims_Item_QualityControl_RowIndex = 0;
var Claims_Item_QualityControl_C1Win = '';

function Claims_Item_QualityControl_setVars(iMode, iScreenType, strC1Win, strCSRowID, iRowIndex, sPODtlID, sSRID) {
    Claims_Item_QualityControl_C1Win = strC1Win;
    Claims_Item_QualityControl_RowIndex = iRowIndex;
}

function Claims_Item_QualityControl_GetValueByID(sObj, sType) {
    var sVal = '';
    if (!IsBlank(Claims_Item_QualityControl_C1Win))
        sVal = GetParentWindowValueByID(sObj, sType);
    else
        sVal = GetParentValueByID(sObj, sType);
    return sVal;
}

// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Open Help ------------------------------------------------------------------------
function PO_OpenHelp() {
    var sSearchOn = '', sCustomerItemRefString = '';

    sSearchOn = " Hdr.CustomerID='" + Claims_Item_QualityControl_GetValueByID('hdCustomerID') + "'";
    sSearchOn += " And Hdr.VendorID='" + Claims_Item_QualityControl_GetValueByID('hdVendorID') + "'";
    sCustomerItemRefString = Claims_Item_QualityControl_GetValueByID('txtClaims_ItemRef_NoValue_' + Claims_Item_QualityControl_RowIndex);

    sSearchOn += " And (Hdr.CustomerItemRef = '" + sCustomerItemRefString + "' OR Hdr.ItemBriefDescr = '" + sCustomerItemRefString + "' ) ";
    jsOpenHelp("242", "hdPO_AddRowDs", "hdPO_AddRowID", "btnPO_AddRow", sSearchOn, -1);
}
// --------------------------------------------------------------------------------------


