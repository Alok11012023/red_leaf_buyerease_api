// ============= Constants ========================================================================
//------ Constants ------//
var InspectionReportEntry_OptionID = '';
var InspectionReportEntry_QRHdrID = '';
var InspectionReportEntry_QRStatus = '00';
var InspectionReportEntry_Mode = 0;
var InspectionReportEntry_InspectionMode = 0;
var InspectionReportEntry_AQLFormula = 0;
var InspectionReportEntry_ToInspectCartonsFormula = 0;
var InspectionReportEntry_TnAMinDays = -1;
var InspectionReportEntry_TnAMaxDays = -1;
var sSep = "!~|", sValue = '', sValue2 = '';
var InspectionReportEntry_StatusAccepted = '__40__45__50__';
var InspectionReportEntry_StatusRejected = '__60__62__65__';
var InspectionReportEntry_ImgArray = '';
var InspectionReportEntry_SelectedImgIndex = -1;

function InspectionReportEntry_setVars(iMode, iScreenType, sOptionID, sQRHdrID, sQRStatus, iInspectionMode, iAQLFormula, iToInspectCartonsFormula, iTnAMinDays, iTnAMaxDays) {
    var sVal, sHelpAnchor;

    sVal = GetValueByID('hdRowID'); if (!IsBlank(sVal)) sQRHdrID = sVal;

    InspectionReportEntry_OptionID = sOptionID;
    InspectionReportEntry_QRHdrID = sQRHdrID;
    InspectionReportEntry_QRStatus = sQRStatus;
    InspectionReportEntry_Mode = iMode;
    InspectionReportEntry_InspectionMode = iInspectionMode;
    InspectionReportEntry_AQLFormula = iAQLFormula;
    InspectionReportEntry_ToInspectCartonsFormula = iToInspectCartonsFormula;
    InspectionReportEntry_TnAMinDays = iTnAMinDays;
    InspectionReportEntry_TnAMaxDays = iTnAMaxDays;

}
// ================================================================================================

// ============= Vendor's Acceptance ==============================================================
function SendIntimation2Vendor() {
    var sUrl, sVal;
    sVal = '__20__' + InspectionReportEntry_StatusAccepted + InspectionReportEntry_StatusRejected;
    if (sVal.indexOf('_' + InspectionReportEntry_QRStatus + '_') < 0) return;

    sUrl = jRootPath +'/QR/QRInspectionIntimation.aspx?OptionID=' + InspectionReportEntry_OptionID + '&QRHdrID=' + InspectionReportEntry_QRHdrID + '&btnPostBack=btnRefresh';
    jsC1Window_Show(sUrl, 'Send Intimation', 1, false, true, 800, 440);
}
function ShowVendorAcceptancePrompt() {
    var sVal;
    sVal = '__20__' + InspectionReportEntry_StatusAccepted + InspectionReportEntry_StatusRejected;
    if (sVal.indexOf('_' + InspectionReportEntry_QRStatus + '_') < 0) return;

    sVal = 'OptionID=' + InspectionReportEntry_OptionID + '&QRHdrID=' + InspectionReportEntry_QRHdrID + '&btnPostBack=btnRefresh';
    OpenFormParamEx(jRootPath + '/QRInspectionReview.aspx', sVal, "", "", 0);
}
function SaveVendorAcceptance() {
    if (AjaxObj == null) return;

    var sRtnVal, sVal;

    sVal = '__20__' + InspectionReportEntry_StatusAccepted + InspectionReportEntry_StatusRejected;
    if (sVal.indexOf('_' + InspectionReportEntry_QRStatus + '_') < 0) return;

    // Save Values
    sRtnVal = AjaxObj.SaveVendorAcceptanceViaAjax(InspectionReportEntry_QRHdrID, GetValueByID('txtVendorAcceptanceComment'));
    if (sRtnVal == null || sRtnVal.value == null) return;
    if(!IsBlank(sRtnVal.value)) 
    { alert(sRtnVal.value); return; }

    // Refresh Page
    SetValueByID('hdIntimateVendorAcceptance', '', 1);
    SetAttributeByID('btnRefresh', '', 'click', '');
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function OpenPOItemHelp(sQRPOItemHdrID) {
    var sParam;
    sParam = "OptionID=" + InspectionReportEntry_OptionID + "&QRHdrID=" + InspectionReportEntry_QRHdrID + "";
    if (sQRPOItemHdrID != null && sQRPOItemHdrID != undefined && !IsBlank(sQRPOItemHdrID)) {
        sParam += "&QRPOItemHdrID=" + sQRPOItemHdrID + "";
    }
    OpenFormParamEx(jRootPath + '/QR/QRPOItemListHelp.aspx', sParam, '', '', 0);
}
function OpenQRItemDtl(iRow, sBookmark, sRecType) { //sRectype = 0000
    if (!GetValueByID('chkIncludePOItem_' + iRow, 'chk')) {
        alert(((sCap_51_610 != null && sCap_51_610 != undefined && !IsBlank(sCap_51_610)) ? sCap_51_610 : "Item has been marked for DELETION!\n\nCannot work on Details"));
        return;
    }
    var sQRHdrID = GetValueByID('hdQRPOItemHdrID_' + iRow);
    if (IsBlank(sQRHdrID)) return;

    SaveDataNow(0);
    sBookmark = strTrans(sBookmark, '####', '');
    sRecType = strTrans(sRecType, '@@@@', ''); 
    OpenFormParamEx(jRootPath + '/QR/InspectionReportItemDetail.aspx', 'OptionID=' + InspectionReportEntry_OptionID + '&QRPOItemHdrID=' + sQRHdrID + '&QRHdrID=' + InspectionReportEntry_QRHdrID + '&RecType=' + sRecType + '' + sBookmark, '', '');
    _jsIsUpdating = false;
}

function OpenQRItemDtlViaHTML(iRow, sBookmark, sRecType) { //sRectype = 0000
    var sQRHdrID = GetValueByID('hdQRPOItemHdrID_' + iRow);
    if (IsBlank(sQRHdrID)) return;
            
    sBookmark = strTrans(sBookmark, '####', '');
    sRecType = strTrans(sRecType, '@@@@', '');
    OpenFormParamEx(jRootPath + '/QR/InspectionReportItemDetailViaHTML.aspx', 'OptionID=' + InspectionReportEntry_OptionID + '&QRPOItemHdrID=' + sQRHdrID + '&QRHdrID=' + InspectionReportEntry_QRHdrID + '&RecType=' + sRecType + '' + sBookmark, '', '');  
}
// ================================================================================================

// ============= Auto Fill ========================================================================
function AutoFillField(execFx) {
    var chkVal, sFillFld, sFillFrom, iLength, i, oFillFld, oFillFrom;

    switch (execFx) {
        case 0:     // Quanty Inspected
            chkVal = GetValueByID('chkAutoFillInspectedQty', 'chk');
            sFillFld = 'txtInspectedQty'; sFillFrom = 'txtToInspectQty'; iLength = iQRItemHdrCount;
            break;
        case 1:     // Cartons Inspected
            chkVal = GetValueByID('chkAutoFillCarton', 'chk');
            sFillFld = 'txtCartonsInspected'; sFillFrom = 'txtToInspectCartons'; iLength = iQRItemHdrCount;
            break;
        case 2:        // Accepted Qty
            chkVal = GetValueByID('chkAutoFillAcceptedQty', 'chk');
            sFillFld = 'txtAcceptedQty'; sFillFrom = 'txtAvailableQty'; iLength = iQRItemDtlCount;
            break;
        default: return;
    }
    if (IsBlank(sFillFld) || IsBlank(sFillFrom)) return;

    for (i = 0; i < iLength; i++) {
        oFillFld = GetObjectByID(sFillFld + '_' + i); oFillFrom = GetObjectByID(sFillFrom + '_' + i);
        if (oFillFld == null || oFillFrom == null) continue;
        if (chkVal) oFillFld.value = oFillFrom.value;
        if (execFx == 2 && getNumeric(GetValueByID('hdSizeBreakUP_' + i)) + getNumeric(GetValueByID('hdShipToBreakUP_' + i)) > 0) {
            oFillFld.readOnly = true;
            AutoFillSizeField(chkVal, GetValueByID('hdPOItemDtlRowID_' + i), i);
        }
        else oFillFld.readOnly = chkVal;

        if(execFx == 2) OnAcceptedQtyChanged(i, 2);
    }

    switch (execFx) {
        case 0:     // Quantity Inspected
            CalculateInspectedQtyTotal();
            break;
        case 1:     // Cartons Inspected
            CalculateCartonTotal(4);
            break;
        default:        // Accepted Qty
            CalculateQuantityTotal(0);
        break;
    }
}
// ================================================================================================

// ============= Quantity Break-up ================================================================
function SetAllIncludeItem(Value2Set) {
    SetArrayValueByID('chkIncludePOItem', 'chk', Value2Set, iQRItemDtlCount, true);
    CalculateQuantityTotal(1);    
}
function OnAvailableQtyChanged(iRow, iCalledFrom) {
    var i, iVal, iAutoFillAcceptedQty;

    iAutoFillAcceptedQty = GetValueByID('chkAutoFillAcceptedQty', 'nchk');
    
    // Valudate Numeric Value
    iVal = getNumeric(GetValueByID('txtAvailableQty_' + iRow));
    SetValueByID('txtAvailableQty_' + iRow, '', iVal);

    // Validate Available Qty versus Balance
    iVal = getNumeric(GetValueByID('hdOrderQty_' + iRow));
    iVal -= getNumeric(GetValueByID('hdEarlierInspected_' + iRow));
    iVal -= getNumeric(GetValueByID('txtAvailableQty_' + iRow));
    SetAttributeByID('txtAvailableQty_' + iRow, '', 'color', (iVal < 0) ? 'red' : '');

    // Work On Accepted Qty
    if (iAutoFillAcceptedQty > 0) {
        // Auto Fill Accepted Qty
        iVal = getNumeric(GetValueByID('txtAvailableQty_' + iRow));
        SetValueByID('txtAcceptedQty_' + iRow, '', iVal);
        OnAcceptedQtyChanged(iRow, 2);
    }
    else {
        // Validate Accepted Qty versus Available Qty
        iVal = getNumeric(GetValueByID('txtAvailableQty_' + iRow));
        iVal -= getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
        SetAttributeByID('txtAcceptedQty_' + iRow, '', 'color', (iVal < 0) ? 'red' : '');
    }

    // Calculate Totals
    if (iCalledFrom < 2) CalculateQuantityTotal(1);    
}

function OnAcceptedQtyChanged(iRow, iCalledFrom) {
    var i, oTxt, iVal, iAutoFillAcceptedQty;

    iAutoFillAcceptedQty = GetValueByID('chkAutoFillAcceptedQty', 'nchk');
    if (iAutoFillAcceptedQty > 0 && iCalledFrom < 1) return;

    // Valudate Numeric Value
    iVal = getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
    SetValueByID('txtAcceptedQty_' + iRow, '', iVal);

    // Validate Accepted Qty versus Available Qty
    iVal = getNumeric(GetValueByID('txtAvailableQty_' + iRow));
    iVal -= getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
    SetAttributeByID('txtAcceptedQty_' + iRow, '', 'color', (iVal < 0) ? 'red' : '');

    // Balance to Inspect
    iVal = getNumeric(GetValueByID('hdOrderQty_' + iRow));
    iVal -= getNumeric(GetValueByID('hdEarlierInspected_' + iRow));
    iVal -= getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
    if (iVal < 0) iVal = 0;
    SetValueByID('txtBalToInspectQty_' + iRow, '', iVal);
    SetAttributeByID('txtBalToInspectQty_' + iRow, '', 'color', (iVal > 0 && !GetValueByID('chkFurtherInspectionReqd_' + iRow, 'chk')) ? 'red' : '');


    // Calculate Carton Packed Qty
    CalculateCartonPackedQty(iRow);

    // Calculate Totals
    if (iCalledFrom < 2) CalculateQuantityTotal(0);
}

function OnShortStockQtyChanged(iRow, iCalledFrom) {
    var iVal;

    // Validate Numeric Value
    iVal = getNumeric(GetValueByID('txtShortStockQty_' + iRow));
    SetValueByID('txtShortStockQty_' + iRow, '', iVal);

    // Calculate Totals
    if (iCalledFrom < 2) CalculateShortStockQtyTotal();
}

// ---- Calculate Available & Accepted Qty -----------------------
function CalculateQuantityTotal(iAll) {     /* iAll => 0: Accepted Only; 1: Available as well as Accepted; */
    var i = 0, iVal, iTAvailableQty = 0, iTAcceptedQty = 0, iSAvailableQty = 0, iSAcceptedQty = 0, iGroupID;

    while (i < iQRItemDtlCount) {
        iGroupID = getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i));
        iSAvailableQty = 0; iSAcceptedQty = 0;
        while (i < iQRItemDtlCount && getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i)) == iGroupID) {
            if (!GetValueByID('chkIncludePOItem_' + i, 'chk')) { i++; continue; }

            if(iAll > 0) iVal = getNumeric(GetValueByID('txtAvailableQty_' + i)); iSAvailableQty += iVal; iTAvailableQty += iVal;
            iVal = getNumeric(GetValueByID('txtAcceptedQty_' + i)); iSAcceptedQty += iVal; iTAcceptedQty += iVal;
            i++;
        }
        if (iAll > 0) {
            SetValueByID('txtItemHeaderAvailableQty_' + iGroupID, '', iSAvailableQty);
            CalculateToInspectCartons(iGroupID);
        }
        SetValueByID('txtItemHeaderAcceptedQty_' + iGroupID, '', iSAcceptedQty);
    }
    if (iAll > 0) {      // If Avaiable Qty is calculated
        SetValueByID('txtTotalAvailableQty', '', iTAvailableQty);
        GetSampleSizeQty(0);
        CalculateCartonTotal(2);
        CalculateShortStockQtyTotal();
        if (InspectionReportEntry_InspectionMode > 1) CalculateCartonPacked2Total();
    }
    SetValueByID('txtTotalAcceptedQty', '', iTAcceptedQty);
    _jsRecDirty = true;
}
// ---------------------------------------------------------------

// ---- Calculate Available Short Qty Total ----------------------
function CalculateShortStockQtyTotal() {
    var i = 0, iVal, iTotalShortStockQty = 0, iSTotalShortStockQty = 0, iGroupID;

    while (i < iQRItemDtlCount) {
        iGroupID = getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i));
        iSTotalShortStockQty = 0;
        while (i < iQRItemDtlCount && getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i)) == iGroupID) {
            if (GetValueByID('chkIncludePOItem_' + i, 'chk')) {
                iVal = getNumeric(GetValueByID('txtShortStockQty_' + i)); 
                iSTotalShortStockQty += iVal; iTotalShortStockQty += iVal;
            }
            i++;
        }
        SetValueByID('txtItemHeaderShortStockQty_' + iGroupID, '', iSTotalShortStockQty);
    }
    SetValueByID('txtTotalShortStockQty', '', iTotalShortStockQty);
    _jsRecDirty = true;
}
// ---------------------------------------------------------------
// ================================================================================================

// ============= Copy Order Quantity ==============================================================
function CopyPOQty() {
    var sShipToList;
    sShipToList = GetValueByID('hdShipToList');
    if (!IsBlank(sShipToList)) {
        var sUrl = jRootPath +'/QR/InspectionEntryPortSelect.aspx?ShipToList='+ sShipToList +'&hdSaveField=hdShipToList&btnPostBack=btnSaveShipToList';
        jsC1Window_Show(sUrl, 'Select Port', 1, false, true, 600, 400);
	}
    else{
        CopyPOQtyNow();
    }
}
function CopyPOQtyNow() {
    var i, iVal;

    for (i = 0; i < iQRItemDtlCount; i++) {
    if(getNumeric(GetValueByID('hdSizeBreakUP_' + i)) + getNumeric(GetValueByID('hdShipToBreakUP_' + i)) > 0) {
            CopyPOSizeQty(GetValueByID('hdPOItemDtlRowID_' + i), i);
        }
        else {
            iVal = getNumeric(GetValueByID('hdOrderQty_' + i)) - getNumeric(GetValueByID('hdEarlierInspected_' + i));
            if(iVal < 0) iVal = 0;
            SetValueByID('txtAvailableQty_' + i, '', iVal);
        }
        OnAvailableQtyChanged(i, 2);
    }

    CalculateQuantityTotal(1);
}
// ================================================================================================

// ============= Quantity Break-up ================================================================
function ShowShipToSizeBreakup(sPOItemDtlID, iRow, iAct) {
    var objTRSzRow;
    objTRSzRow = GetObjectByID('trSzRow_' + sPOItemDtlID + '_' + iRow);
    if (objTRSzRow == null) return;

    if (iAct < 0) iAct = (objTRSzRow.style.display == 'none' ? 1 : 0);
    objTRSzRow.style.display = (iAct > 0 ? '' : 'none');

    SetAttributeByID('tdSzHd_' + sPOItemDtlID + '_' + iRow, '', 'backgroundColor', (iAct > 0 ? 'silver' : 'transparent'));
    if (iAct > 0) SetAttributeByID('txtSzAvailableQty_' + sPOItemDtlID + '_' + iRow + '_0_0', '', 'focus', '');
}

function FillSizeQty(sPOItemDtlID, iRow, iType) {                       //iType= 0: Available Qty; 1: Accepted Qty
    var objSzAvailQty, objSzAcceptQty, iAutoFillAcceptedQty, iTOrderQty, iOrderQty, iTSzAvailQty, iTSzAcptQty, iAvailVal, iAcptVal, iSzAvailRatio, iSzAcptRatio, iSz, iSizeLength, sSuffix;
    sSuffix = "_" + sPOItemDtlID + "_" + iRow;
    
    // -- Check & Set Values --------------------------------------------------
    objSzAvailQty = GetObjectByID('txtHdrSzAvailableQty' + sSuffix);
    objSzAcceptQty = GetObjectByID('txtHdrSzAcceptedQty' + sSuffix);
    if (objSzAvailQty == null || objSzAcceptQty == null) return;
    iAutoFillAcceptedQty = GetValueByID('chkAutoFillAcceptedQty', 'nchk');
    objSzAvailQty.value = getNumeric(objSzAvailQty.value);
    if (iAutoFillAcceptedQty == 1)
        objSzAcceptQty.value = getNumeric(objSzAvailQty.value);
    else objSzAcceptQty.value = getNumeric(objSzAcceptQty.value);
    // ------------------------------------------------------------------------

    // -- Set Attritute -------------------------------------------------------
    iTOrderQty = getNumeric(GetValueByID('hdOrderQty_' + iRow, ''));
    iTSzAvailQty = getNumeric(objSzAvailQty.value);
    iTSzAcptQty = getNumeric(objSzAcceptQty.value);
    objSzAvailQty.style.color = (getNumeric(iTSzAvailQty) > iTOrderQty - getNumeric(GetValueByID('hdEarlierInspected_' + iRow))) ? 'red' : '';
    objSzAcceptQty.style.color = (getNumeric(iTSzAcptQty) > getNumeric(iTSzAvailQty)) ? 'red' : '';
    // ------------------------------------------------------------------------

    if (iTOrderQty < 1) return;

    iSzAvailRatio = 0; iSzAcptRatio = 0;
    iTSzAvailQty = getNumeric(objSzAvailQty.value);
    iTSzAcptQty = getNumeric(objSzAcceptQty.value);
    if (iTSzAvailQty > 0) iSzAvailRatio = (iTSzAvailQty / iTOrderQty);
    if (iTSzAcptQty > 0) iSzAcptRatio = (iTSzAcptQty / iTOrderQty);

    iSizeLength = getNumeric(GetValueByID('hdSizeCount_' + sPOItemDtlID + '_' + iRow));
    iSizeLength = ((iSizeLength < 1) ? 1 : iSizeLength);

    // -- Set Size - Wise Ratio Qty ------------------------------------------- 
    
    for (iSz = 0; iSz < iSizeLength; iSz++) {
        sSuffix = '_' + sPOItemDtlID + '_' + iRow + '_0_' + iSz;
        iOrderQty = getNumeric(GetValueByID('txtSzOrderQty' + sSuffix));
        if (iType < 1) {
            iAvailVal = (iOrderQty * iSzAvailRatio);
            SetValueByID('txtSzAvailableQty' + sSuffix, '', getNumeric(iAvailVal));
            SetAttributeByID('txtSzAvailableQty' + sSuffix, '', 'textDecoration', ((iAvailVal != getInteger(iAvailVal)) ? 'line-through' : ''));
        }
        else {iAvailVal = getNumeric(GetValueByID('txtSzAvailableQty' + sSuffix, ''));}

        if (iAutoFillAcceptedQty == 1 || iType > 0) {
            iAcptVal = (iOrderQty * iSzAcptRatio);
            SetValueByID('txtSzAcceptedQty' + sSuffix, '', getNumeric(iAcptVal));
            SetAttributeByID('txtSzAcceptedQty' + sSuffix, '', 'textDecoration', ((iAcptVal != getInteger(iAcptVal)) ? 'line-through' : ''));
        }
        else {iAcptVal =getNumeric(GetValueByID('txtSzAcceptedQty' + sSuffix, '')); }

        SetAttributeByID('txtSzAvailableQty' + sSuffix, '', 'color', ((getNumeric(iAvailVal) > iOrderQty - getNumeric(GetValueByID('txtSzInspEarlier_' + sSuffix))) ? 'red' : ''));
        SetAttributeByID('txtSzAcceptedQty' + sSuffix, '', 'color', ((getNumeric(iAcptVal) > getNumeric(iAvailVal)) ? 'red' : ''));  
    }
    // ------------------------------------------------------------------------

    // -- Set Total -----------------------------------------------------------
    SetValueByID('txtAvailableQty_' + iRow, '', getNumeric(objSzAvailQty.value));
    SetValueByID('txtAcceptedQty_' + iRow, '', getNumeric(objSzAcceptQty.value));
    // ------------------------------------------------------------------------

    // -- Call On Change Function ---------------------------------------------
    switch (iType) {
        case 0:         // Available Qty
            OnAvailableQtyChanged(iRow, 1);
            break;
        case 1:         // Accepted Qty
            OnAcceptedQtyChanged(iRow, 1);
            break;
    }
    // ------------------------------------------------------------------------
}

function CheckSizeQty(sPOItemDtlID, iRow, iShpIdx, iSzIdx, iType) {
    var iShp, iSz, iShipToLength, iSizeLength, iAutoFillAcceptedQty = 0, iTSzAvailQty = 0, iTSzAcceptQty = 0, iTSzAvailShortQty = 0, sSuffix = '';
    var objSzAvailQty, objSzAcceptQty;
    
    iAutoFillAcceptedQty = GetValueByID('chkAutoFillAcceptedQty', 'nchk');

    if (iShpIdx == undefined || iShpIdx == null) iShpIdx = 0; iShpIdx = getNumeric(iShpIdx);
    if (iSzIdx == undefined || iSzIdx == null) iSzIdx = 0; iSzIdx = getNumeric(iSzIdx);

    sSuffix = '_' + sPOItemDtlID + '_' + iRow + '_' + iShpIdx + '_' + iSzIdx;

    objSzAvailQty = GetObjectByID('txtSzAvailableQty' + sSuffix);
    objSzAcceptQty = GetObjectByID('txtSzAcceptedQty' + sSuffix);
    if (objSzAvailQty == null || objSzAcceptQty == null) return;

    objSzAvailQty.value = getNumeric(objSzAvailQty.value);
    if (iAutoFillAcceptedQty == 1)
        objSzAcceptQty.value = getNumeric(objSzAvailQty.value);
    else objSzAcceptQty.value = getNumeric(objSzAcceptQty.value);
    SetValueByID('txtSzShortStockQty' + sSuffix, '', getNumeric(GetValueByID('txtSzShortStockQty' + sSuffix)));


    objSzAvailQty.style.color = (getNumeric(objSzAvailQty.value) > getNumeric(GetValueByID('txtSzOrderQty' + sSuffix)) - getNumeric(GetValueByID('txtSzInspEarlier' + sSuffix))) ? 'red' : '';
    objSzAcceptQty.style.color = (getNumeric(objSzAcceptQty.value) > getNumeric(objSzAvailQty.value)) ? 'red' : '';

    iShipToLength = getNumeric(GetValueByID('hdShipCount_' + sPOItemDtlID + '_' + iRow));
    iSizeLength = getNumeric(GetValueByID('hdSizeCount_' + sPOItemDtlID + '_' + iRow));
    iShipToLength = ((iShipToLength < 1) ? 1 : iShipToLength);
    iSizeLength = ((iSizeLength < 1) ? 1 : iSizeLength);

    for (iShp = 0; iShp < iShipToLength; iShp++) {
        for (iSz = 0; iSz < iSizeLength; iSz++) {
            sSuffix = '_' + sPOItemDtlID + '_' + iRow + '_' + iShp + '_' + iSz;
            iTSzAvailQty += getNumeric(GetValueByID('txtSzAvailableQty' + sSuffix));
            iTSzAcceptQty += getNumeric(GetValueByID('txtSzAcceptedQty' + sSuffix));
            iTSzAvailShortQty += getNumeric(GetValueByID('txtSzShortStockQty' + sSuffix));
        }
    }

    SetValueByID('txtAvailableQty_' + iRow, '', iTSzAvailQty);
    SetValueByID('txtAcceptedQty_' + iRow, '', iTSzAcceptQty);
    SetValueByID('txtShortStockQty_' + iRow, '', iTSzAvailShortQty);
    SetValueByID('txtHdrSzAvailableQty_' + sPOItemDtlID + '_' + iRow, '', iTSzAvailQty);
    SetValueByID('txtHdrSzAcceptedQty_' + sPOItemDtlID + '_' + iRow, '', iTSzAcceptQty);
  
    switch (iType) {
        case 0:         // Available Qty
            OnAvailableQtyChanged(iRow, 1);
            break;
        case 1:         // Accepted Qty
            OnAcceptedQtyChanged(iRow, 1);
            break;
        case 2:         // Short Stock Qty
            OnShortStockQtyChanged(iRow, 1);
            break;
    }
}
function AutoFillSizeField(chkVal, sPOItemDtlID, iRow) {
    var iShp, iSz, iAcptQty, iAvailQty, iShipToLength, iSizeLength, sFillFld, sFillFrom;
    
    sFillFld = 'txtSzAcceptedQty_' + sPOItemDtlID + '_' + iRow;
    sFillFrom = 'txtSzAvailableQty_' + sPOItemDtlID + '_' + iRow;

    iShipToLength = getNumeric(GetValueByID('hdShipCount_' + sPOItemDtlID + '_' + iRow));
    iSizeLength = getNumeric(GetValueByID('hdSizeCount_' + sPOItemDtlID + '_' + iRow));
    iShipToLength = ((iShipToLength < 1) ? 1 : iShipToLength);
    iSizeLength = ((iSizeLength < 1) ? 1 : iSizeLength);
    iAvailQty = 0; iAcptQty = 0;
    for (iShp = 0; iShp < iShipToLength; iShp++) {
        for (iSz = 0; iSz < iSizeLength; iSz++) {
            oFillFld = GetObjectByID(sFillFld + '_' + iShp + '_' + iSz); oFillFrom = GetObjectByID(sFillFrom + '_' + iShp + '_' + iSz);
            if (oFillFld == null || oFillFrom == null) continue;
            if (chkVal) oFillFld.value = oFillFrom.value;
            oFillFld.readOnly = chkVal;
            oFillFld.style.color = (getNumeric(oFillFld.value) > getNumeric(oFillFrom.value)) ? 'red' : '';
            iAvailQty += getNumeric(oFillFrom.value); iAcptQty += getNumeric(oFillFld.value);
        }
    }

    SetValueByID('txtHdrSzAvailableQty_' + sPOItemDtlID + '_' + iRow, '', iAvailQty);
    SetValueByID('txtHdrSzAcceptedQty_' + sPOItemDtlID + '_' + iRow, '', iAcptQty);

    SetAttributeByID('txtHdrSzAcceptedQty_' + sPOItemDtlID + '_' + iRow, '', 'readOnly', chkVal);
    SetAttributeByID('txtHdrSzAcceptedQty_' + sPOItemDtlID + '_' + iRow, '', 'color', ((getNumeric(iAcptQty) > getNumeric(iAvailQty)) ? 'red' : ''));
}

function CopyPOSizeQty(sPOItemDtlID, iRow) {
    var iShp, iSz, iShipToLength, iSizeLength, iVal, sShipToList = '', sShipTo, sSet = false, iAutoFillAcceptedQty = 0, sSuffix = '', iTSzAvailQty = 0, iTSzAcceptQty = 0;

    iAutoFillAcceptedQty = GetValueByID('chkAutoFillAcceptedQty', 'nchk');
    sShipToList = GetValueByID('hdShipToList');

    iShipToLength = getNumeric(GetValueByID('hdShipCount_' + sPOItemDtlID + '_' + iRow));
    iSizeLength = getNumeric(GetValueByID('hdSizeCount_' + sPOItemDtlID + '_' + iRow));
    iShipToLength = ((iShipToLength < 1) ? 1 : iShipToLength);
    iSizeLength = ((iSizeLength < 1) ? 1 : iSizeLength);

    for (iShp = 0; iShp < iShipToLength; iShp++) {
        for (iSz = 0; iSz < iSizeLength; iSz++) {

            sSuffix = sPOItemDtlID + '_' + iRow + '_' + iShp + '_' + iSz;
            sShipTo = GetValueByID('hdSzShipToID_' + sSuffix);

            sSet = true; if (!IsBlank(sShipTo) && sShipToList.indexOf(sShipTo + '~0') > 0) sSet = false;
            
            if (!sSet) iVal = 0;
            else iVal = getNumeric(GetValueByID('txtSzOrderQty_' + sSuffix)) - getNumeric(GetValueByID('txtSzInspEarlier_' + sSuffix));

            if(iVal < 0) iVal = 0;
            SetValueByID('txtSzAvailableQty_' + sSuffix, '', iVal);
            SetAttributeByID('txtSzAvailableQty_' + sSuffix, '', 'color', '');

            if (iAutoFillAcceptedQty > 0)
                SetValueByID('txtSzAcceptedQty_' + sSuffix, '', iVal);

            iVal = getNumeric(GetValueByID('txtSzAvailableQty_' + sSuffix));
            iVal -= getNumeric(GetValueByID('txtSzAcceptedQty_' + sSuffix));
            SetAttributeByID('txtSzAcceptedQty_' + sSuffix, '', 'color', (iVal < 0) ? 'red' : '');

            iTSzAvailQty += getNumeric(GetValueByID('txtSzAvailableQty_' + sSuffix));
            iTSzAcceptQty += getNumeric(GetValueByID('txtSzAcceptedQty_' + sSuffix));
        }
    }

    SetValueByID('txtAvailableQty_' + iRow, '', iTSzAvailQty);
    SetValueByID('txtAcceptedQty_' + iRow, '', iTSzAcceptQty);
    SetValueByID('txtHdrSzAvailableQty_' + sPOItemDtlID + '_' + iRow, '', iTSzAvailQty);
    SetValueByID('txtHdrSzAcceptedQty_' + sPOItemDtlID + '_' + iRow, '', iTSzAcceptQty);
}
// ================================================================================================

// ============= Further Inspection Required ======================================================
function SetAllFurtherInspectionReqd(Value2Set) {
    var i;
    
    for(i = 0; i < iQRItemDtlCount; i++) {
        SetValueByID('chkFurtherInspectionReqd_' + i, 'chk', Value2Set);
        SetFurtherInspectionReqd(i);
    }
}

function SetFurtherInspectionReqd(iRow) {
    SetCheckBoxByID('chkFurtherInspectionReqd_' + iRow, 'hdFurtherInspectionReqd_' + iRow, false);

    var oTxt = GetObjectByID('txtBalToInspectQty_' + iRow);
    if (oTxt != null) 
        oTxt.style.color = (getNumeric(oTxt.value) > 0 && !GetValueByID('chkFurtherInspectionReqd_' + iRow, 'chk')) ? 'red' : '';
}
// ================================================================================================

// ============= Get Sample Size Code =============================================================
// ------------- Change AQL Formula ------------------------------
function ChangeAQLFormula(iAQLFormula) {
    var i, sVal;

    // Set Value in Hidden Field
    SetRadioLabelByID('rdAQLFormula', 'hdAQLFormula', iAQLFormula);
    InspectionReportEntry_AQLFormula = iAQLFormula;

    // Show Sample Size Code at the desired level
    // Report Level - Sample Size, Defects Allowed, Total Defects Found
    sVal = ((iAQLFormula > 0) ? 'hidden' : '');
    SetAttributeByID('txtSampleSizeCodeDescr', '', 'visibility', sVal);

    SetAttributeByID('txtCriticalDefectsAllowed', '', 'visibility', sVal);
    SetAttributeByID('txtMajorDefectsAllowed', '', 'visibility', sVal);
    SetAttributeByID('txtMinorDefectsAllowed', '', 'visibility', sVal);

    SetAttributeByID('txtTotalCritical', '', 'visibility', sVal);
    SetAttributeByID('txtTotalMajor', '', 'visibility', sVal);
    SetAttributeByID('txtTotalMinor', '', 'visibility', sVal);


    // Item Level - Sample Size
    sVal = ((iAQLFormula < 1) ? 'hidden' : '');
    for (i = 0; i < iQRItemHdrCount; i++) {
        SetAttributeByID('txtItemSampleSizeCodeDescr_' + i, '', 'visibility', sVal);
    }
    GetSampleSizeQty(1);
}
// ---------------------------------------------------------------

// ---- Calculate Sample Size Code and Defects Allowed -----------
function GetSampleSizeQty(iForce) {
    switch (InspectionReportEntry_AQLFormula) {
        case 0:         // Report Level
            GetSampleSizeQty0(iForce);
            break;
        case 1:         // Row Level
            GetSampleSizeQty1(iForce);
            break;
        case 2:         // User Selected
            break;
    }
    _jsRecDirty = true;
}
// ---------------------------------------------------------------

// ---- Load Sample Size Values ----------------------------------
function LoadSampleSizeValues(iRow, iForce) {
    if(AjaxObj == null) return;
    var sRtnVal = '', arr, iAvailableQty, sAvailableQty, sAvailableQty2, sSampleCodeID, sSampleSizeCodeDescr, sSampleSizeCodeQty, sCriticalDefectsAllowed, sMajorDefectsAllowed, sMinorDefectsAllowed;

    // Initialize Variables
    if (iRow < 0) {
        sAvailableQty = 'txtTotalAvailableQty'; sAvailableQty2 = 'txtTotalAvailableQty2';
        sSampleCodeID = 'hdSampleCodeID'; sSampleSizeCodeDescr = 'txtSampleSizeCodeDescr'; sSampleSizeCodeQty = 'txtSampleSizeCodeQty';
        sCriticalDefectsAllowed = 'txtCriticalDefectsAllowed'; sMajorDefectsAllowed = 'txtMajorDefectsAllowed'; sMinorDefectsAllowed = 'txtMinorDefectsAllowed';
    }
    else {
        sAvailableQty = 'txtItemHeaderAvailableQty_' + iRow; sAvailableQty2 = 'txtItemHeaderAvailableQty2_' + iRow;
        sSampleCodeID = 'hdItemSampleCodeID_' + iRow; sSampleSizeCodeDescr = 'txtItemSampleSizeCodeDescr_' + iRow; sSampleSizeCodeQty = 'txtToInspectQty_' + iRow;
        sCriticalDefectsAllowed = 'hdItemCriticalDefectsAllowed_' + iRow; sMajorDefectsAllowed = 'hdItemMajorDefectsAllowed_' + iRow; sMinorDefectsAllowed = 'hdItemMinorDefectsAllowed_' + iRow;
    }

    // Check If Changed
    iAvailableQty = getNumeric(GetValueByID(sAvailableQty));
    if (iForce < 1) if (getNumeric(GetValueByID(sAvailableQty2)) == iAvailableQty) return;
    SetValueByID(sAvailableQty2, '', iAvailableQty);

    // Load Values
    sRtnVal = AjaxObj.GetQRSampleSizeAndDefects(GetValueByID('cboInspectionLvl'), GetValueByID('cboQLMajor'), GetValueByID('cboQLMinor'), iAvailableQty);
    if (sRtnVal == null || sRtnVal.value == null) return;

    // Populate Values
    arr = sRtnVal.value.split('|');
    SetValueByID(sSampleSizeCodeDescr, '', arr[0]);
    if (arr.length > 1) SetValueByID(sSampleCodeID, '', arr[1]);
    if (arr.length > 2) SetValueByID(sSampleSizeCodeQty, '', getNumeric(arr[2]));
    if (arr.length > 3) SetValueByID(sMajorDefectsAllowed, '', getNumeric(arr[3]));
    if (arr.length > 4) SetValueByID(sMinorDefectsAllowed, '', getNumeric(arr[4]));
    if (arr.length > 5) SetValueByID(sCriticalDefectsAllowed, '', getNumeric(arr[5]));
}
// ---------------------------------------------------------------

// ---- Calculate at REPORT LEVEL --------------------------------
function GetSampleSizeQty0(iForce) {
    if (InspectionReportEntry_AQLFormula > 0) return;
    var i, iVal, iVal2, iAutoFillInspectedQty, iTotalToInspectQty = 0, iCalcTotalToInspectQty = 0, iTotalAvailableQty = 0, iCalcToInspectQty, iAvailableQty = 0;
    var iTotalCritical = 0, iTotalMajor = 0, iTotalMinor = 0;


    // Load AQL Values
    LoadSampleSizeValues(-1, iForce);

    // Calculate Item wise Values - on PRO_RATA basis
    iAutoFillInspectedQty = GetValueByID('chkAutoFillInspectedQty', 'nchk');
    iTotalToInspectQty = getInteger(GetValueByID('txtSampleSizeCodeQty'));
    iTotalAvailableQty = getNumeric(GetValueByID('txtTotalAvailableQty'));

    for (i = 0; i < iQRItemHdrCount; i++) {

        // Calculate To Inspect Qty
        iVal = getInteger(GetValueByID('txtItemHeaderAvailableQty_' + i));
        if (i < iQRItemHdrCount) {
            iCalcToInspectQty = 0;
            if (iTotalAvailableQty > 0) iCalcToInspectQty = (iVal * iTotalToInspectQty) / iTotalAvailableQty;
            iCalcToInspectQty = getInteger(roundfloat(iCalcToInspectQty,0));
            iCalcToInspectQty = (iCalcToInspectQty > 0) ? iCalcToInspectQty : 1;
            iCalcTotalToInspectQty += iCalcToInspectQty;
        }
        else {
            iCalcToInspectQty = iTotalToInspectQty - iCalcTotalToInspectQty;
            if (iCalcToInspectQty < 0) iCalcToInspectQty = 0;
        }
        SetValueByID('txtToInspectQty_' + i, '', iCalcToInspectQty);
        
        // Calculate "To-Inspect-Caronts"
        CalculateToInspectCartons(i);

        // AutoFill Inspected Qty
        if (iAutoFillInspectedQty > 0)
            SetValueByID('txtInspectedQty_' + i, '', iCalcToInspectQty);

        // Show Critical Defect
        iVal = getInteger(GetValueByID('hdItemCriticalDefect_' + i)); iTotalCritical += iVal;
        SetValueByID('txtAncCriticalDefect_' + i, '', iVal);
        SetAttributeByID('txtAncCriticalDefect_' + i, '', 'color', '');
        
        // Show Major Defect
        iVal = getInteger(GetValueByID('hdItemMajorDefect_' + i)); iTotalMajor += iVal;
        SetValueByID('txtAncMajorDefect_' + i, '', iVal);
        SetAttributeByID('txtAncMajorDefect_' + i, '', 'color', '');

        // Show Minor Defect
        iVal = getInteger(GetValueByID('hdItemMinorDefect_' + i)); iTotalMinor += iVal;
        SetValueByID('txtAncMinorDefect_' + i, '', iVal);
        SetAttributeByID('txtAncMinorDefect_' + i, '', 'color', '');

    }
    CalculateInspectedQtyTotal();
    CalculateCartonTotal(0);

    // Show Critical Defect
    iVal2 = getInteger(GetValueByID('txtCriticalDefectsAllowed'));
    SetValueByID('txtTotalCritical', '', iTotalCritical);
    SetAttributeByID('txtTotalCritical', '', 'color', (iTotalCritical > iVal2) ? '#ef5518' : '');

    // Show Major Defect
    iVal2 = getInteger(GetValueByID('txtMajorDefectsAllowed'));
    SetValueByID('txtTotalMajor', '', iTotalMajor);
    SetAttributeByID('txtTotalMajor', '', 'color', (iTotalMajor > iVal2) ? '#ef5518' : '');

    // Show Minor Defect
    iVal2 = getInteger(GetValueByID('txtMinorDefectsAllowed'));
    SetValueByID('txtTotalMinor', '', iTotalMinor);
    SetAttributeByID('txtTotalMinor', '', 'color', (iTotalMinor > iVal2) ? '#ef5518' : '');
}
// ---------------------------------------------------------------

// ---- Calculate at ITEM LEVEL ----------------------------------
function GetSampleSizeQty1(iForce) {
    if (InspectionReportEntry_AQLFormula != 1) return;

    var i, iVal, iVal2, iAutoFillInspectedQty, iTotalToInspectQty = 0;

    iAutoFillInspectedQty = GetValueByID('chkAutoFillInspectedQty', 'nchk');

    for (i = 0; i < iQRItemHdrCount; i++) {
        LoadSampleSizeValues(i, iForce);

        // Calculate "To-Inspect-Caronts"
        CalculateToInspectCartons(i);

        // Work on Inspected Qty
        iVal = getNumeric(GetValueByID('txtToInspectQty_' + i));
        iTotalToInspectQty += iVal;
        if (iAutoFillInspectedQty > 0)
            SetValueByID('txtInspectedQty_' + i, '', iVal);

        // Show Critical Defect
        iVal = getInteger(GetValueByID('hdItemCriticalDefect_' + i));
        iVal2 = getInteger(GetValueByID('hdItemCriticalDefectsAllowed_' + i));
        SetValueByID('txtAncCriticalDefect_' + i, '', iVal + '/' + iVal2);
        SetAttributeByID('txtAncCriticalDefect_' + i, '', 'color', (iVal > iVal2) ? '#ef5518' : '');

        // Show Major Defect
        iVal = getInteger(GetValueByID('hdItemMajorDefect_' + i));
        iVal2 = getInteger(GetValueByID('hdItemMajorDefectsAllowed_' + i));
        SetValueByID('txtAncMajorDefect_' + i, '', iVal + '/' + iVal2);
        SetAttributeByID('txtAncMajorDefect_' + i, '', 'color', (iVal > iVal2) ? '#ef5518' : '');

        // Show Minor Defect
        iVal = getInteger(GetValueByID('hdItemMinorDefect_' + i));
        iVal2 = getInteger(GetValueByID('hdItemMinorDefectsAllowed_' + i));
        SetValueByID('txtAncMinorDefect_' + i, '', iVal + '/' + iVal2);
        SetAttributeByID('txtAncMinorDefect_' + i, '', 'color', (iVal > iVal2) ? '#ef5518' : '');

    }

    SetValueByID('txtSampleSizeCodeQty', '', iTotalToInspectQty);
    CalculateInspectedQtyTotal();
    CalculateCartonTotal(1);
}
// ---------------------------------------------------------------

// ---- Calculate Inspeted Qty Total -----------------------------
function CalculateInspectedQtyTotal() {
    var i, iVal, iVal2, iTotalInspectedQty = 0;
    for (i = 0; i < iQRItemHdrCount; i++) {
        iVal = getInteger(GetValueByID('txtInspectedQty_' + i));
        SetValueByID('txtInspectedQty_' + i, '', iVal);
        iTotalInspectedQty += iVal;

        iVal2 = getInteger(GetValueByID('txtToInspectQty_' + i));
        SetAttributeByID('txtInspectedQty_' + i, '', 'color', (iVal < iVal2) ? '#ef5518' : '');
    }
    SetValueByID('txtTotalInspectedQty', '', iTotalInspectedQty);
    _jsRecDirty = true;
}
// ---------------------------------------------------------------

// ================================================================================================

// ============= Carton Calculation ===============================================================
// ---- Calculate To Inspect Cartons -----------------------------
function CalculateToInspectCartons(iRow) {
    if (InspectionReportEntry_ToInspectCartonsFormula == 9) return;

    var iToInspectCartons = 0, iVal, iAutoFillCarton;

    iAutoFillCarton = GetValueByID('chkAutoFillCarton', 'nchk');

    switch (InspectionReportEntry_ToInspectCartonsFormula)
    {
        case 0:         // Square root of To-Inspect-Qty
            iToInspectCartons = Math.sqrt(getNumeric(GetValueByID('txtToInspectQty_'+ iRow)));
            break;
        case 1:         // Square Root of Available-Cartons
            iToInspectCartons = Math.sqrt(getNumeric(GetValueByID('txtCartonsPacked_' + iRow)));
            break;
        case 3:         // Double of Square Root of Available-Cartons
            iToInspectCartons = 2 * Math.sqrt(getNumeric(GetValueByID('txtCartonsPacked_' + iRow)));
            break;
        case 2:         // (To-Inspect Qty) * (Cartons Packed) / (Available QTY)
            iVal = getNumeric(GetValueByID('txtItemHeaderAvailableQty_' + iRow));
            if(iVal > 0)
                iToInspectCartons = (getNumeric(GetValueByID('txtToInspectQty_' + iRow)) * getNumeric(GetValueByID('txtCartonsPacked_' + iRow))) / iVal;
            break;
    }
    iToInspectCartons = getInteger(roundfloat(iToInspectCartons, 0));
    iToInspectCartons = (iToInspectCartons > 0) ? iToInspectCartons : 1;
    SetValueByID('txtToInspectCartons_' + iRow, '', iToInspectCartons);
    if(iAutoFillCarton > 0)
        SetValueByID('txtCartonsInspected_' + iRow, '', iToInspectCartons);
}
// ---------------------------------------------------------------

// ---- Calculate Inspeted Qty Total -----------------------------
function CalculateCartonTotal(iCalledFrom) {    /* iCalledFrom => 0/1: "To-Inspect-Quantity' Modified; 2: Available Quantity Modified; 3: Cartons Packed Modified; 4: Cartons Inspected Modified; */
    var i, iVal, iVal2, iTotalPacked = 0, iTotalToInspect = 0, iTotalInspected = 0;
    for (i = 0; i < iQRItemHdrCount; i++) {

        iVal = getInteger(GetValueByID('txtCartonsPacked_' + i));
        iTotalPacked += iVal;
        SetValueByID('txtCartonsPacked_' + i, '', iVal);

        if (iCalledFrom == 3) CalculateToInspectCartons(i);

        iVal2 = getInteger(roundfloat(GetValueByID('txtToInspectCartons_' + i), 0));
        iVal2 = (iVal2 > 0) ? iVal2 : 1;
        iTotalToInspect += iVal2;

        iVal = getInteger(GetValueByID('txtCartonsInspected_' + i));
        iTotalInspected += iVal;
        SetValueByID('txtCartonsInspected_' + i, '', iVal);
        SetAttributeByID('txtCartonsInspected_' + i, '', 'color', (iVal < iVal2) ? '#ef5518' : '');
    }

    SetValueByID('txtTotalCartonsPacked', '', iTotalPacked);
    SetValueByID('txtTotalToInspectCartons', '', iTotalToInspect);
    SetValueByID('txtTotalInspectedCartons', '', iTotalInspected);
    _jsRecDirty = true;
}

function CalculateCartonPacked2Total() {
    var i = 0, iVal, iSCartonsPacked = 0, iGroupID;
    while (i < iQRItemDtlCount) {
        iGroupID = getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i));
        iSCartonsPacked = 0;
        while (i < iQRItemDtlCount && getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i)) == iGroupID) {
            if (GetValueByID('chkIncludePOItem_' + i, 'chk')) {
                iVal = getNumeric(GetValueByID('txtCartonsPacked2_' + i));
                iSCartonsPacked += iVal;
            }
            i++;
        }
        SetValueByID('txtCartonsPacked_' + iGroupID, '', iSCartonsPacked);
    }
    _jsRecDirty = true;
}

function OnChangeCartonsPacked2(iGroupID, iCalledFrom) {
    var i = 0, iVal, iSCartonsPacked = 0;
    for (i = 0; i < iQRItemDtlCount; i++) {
        if (getNumeric(GetValueByID('hdQLinkedHeaderIndex_' + i)) == iGroupID && GetValueByID('chkIncludePOItem_' + i, 'chk')) {
            iVal = getNumeric(GetValueByID('txtCartonsPacked2_' + i));
            SetValueByID('txtCartonsPacked2_' + i, '', iVal);
            iSCartonsPacked += iVal;
        }
    }
    SetValueByID('txtCartonsPacked_' + iGroupID, '', iSCartonsPacked);
    if(iCalledFrom < 2) CalculateCartonTotal(3);
    _jsRecDirty = true;
}

function CalculateCartonPackedQty(iRow) {
    var iAcptQty, iPOMstPackQty, iVal, iGroupID, objTxt;
    iAcptQty = getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
    iPOMstPackQty = getNumeric(GetValueByID('hdPOMstPackQty_' + iRow));
    if (iAcptQty < 1 || iPOMstPackQty < 1) return;
    
    iVal = (iAcptQty / iPOMstPackQty);
    if (iVal != Math.floor(iVal)) { iVal = Math.floor(iVal) + 1; }
    else { iVal = Math.floor(iVal); }

    iGroupID = getInteger(GetValueByID('hdQLinkedHeaderIndex_' + iRow));
    objTxt = GetObjectByID('txtCartonsPacked2_' + iRow);
    if (objTxt != null && objTxt != undefined) {
        objTxt.value = iVal;
        OnChangeCartonsPacked2(iGroupID, 0);
        return;
    }

    objTxt = GetObjectByID('txtCartonsPacked_' + iGroupID);
    if (objTxt != null && objTxt != undefined) {
        objTxt.value = iVal;
        CalculateCartonTotal(3);
    }

}
// ---------------------------------------------------------------
// ================================================================================================

// ============= Get Data =========================================================================
// ---- Get Report Header ----------------------------------------
function GetData_Header() {
    var sSaveStr = '', sSep = "!~|";

    // Inspection Time
    sSaveStr = GetValueByID('txtInspectionDate')
        + sSep + GetValueByID('txtArrivalTime')
        + sSep + GetValueByID('txtInspStartTime')
        + sSep + GetValueByID('txtCompleteTime');

    // Team
    sSaveStr += sSep + GetValueByID('cboVendorAddress')
        + sSep + GetValueByID('txtVenContact')
        + sSep + GetValueByID('cboInspectorId');

    // Reserve
    sSaveStr += sSep + sSep + sSep;

    // 10 - Inspection Parameters
    sSaveStr += sSep + InspectionReportEntry_AQLFormula
        + sSep + GetValueByID('cboInspectionLvl')
        + sSep + GetValueByID('cboQLMajor')
        + sSep + GetValueByID('cboQLMinor')
        + sSep + GetValueByID('cboTypeInspection')
        + sSep + GetValueByID('cboInspectionPlan')
        + sSep + GetValueByID('cboSamplePlan');

    // Reserve
    sSaveStr += sSep + sSep + sSep;

    // 20 - Quantity
    sSaveStr += sSep + GetValueByID('chkAutoFillAcceptedQty', 'nchk')
        + sSep + getNumeric(GetValueByID('txtTotalAvailableQty'))
        + sSep + getNumeric(GetValueByID('txtTotalAcceptedQty'))
        + sSep + getNumeric(GetValueByID('txtTotalShortStockQty'));

    // Reserve
    sSaveStr += sSep + sSep + sSep + sSep + sSep + sSep;

    // 30 Workmanship
    sSaveStr += sSep + GetValueByID('chkAutoFillInspectedQty', 'nchk')
        + sSep + GetValueByID('txtSampleSizeCodeDescr')
        + sSep + GetValueByID('hdSampleCodeID')
        + sSep + getNumeric(GetValueByID('txtSampleSizeCodeQty'))
        + sSep + getNumeric(GetValueByID('txtTotalInspectedQty')); ;

    // Reserve
    sSaveStr += sSep + sSep + sSep + sSep + sSep;

    // 40 - Defects
    sSaveStr += sSep + getNumeric(GetValueByID('txtTotalCritical'))
        + sSep + getNumeric(GetValueByID('txtCriticalDefectsAllowed'))
        + sSep + getNumeric(GetValueByID('txtTotalMajor'))
        + sSep + getNumeric(GetValueByID('txtMajorDefectsAllowed'))
        + sSep + getNumeric(GetValueByID('txtTotalMinor'))
        + sSep + getNumeric(GetValueByID('txtMinorDefectsAllowed'));

    // Reserve
    sSaveStr += sSep + sSep + sSep + sSep;

    // 50 - Cartons
    sSaveStr += sSep + GetValueByID('chkAutoFillCarton', 'nchk')
        + sSep + getNumeric(GetValueByID('txtTotalCartonsPacked'))
        + sSep + getNumeric(GetValueByID('txtTotalToInspectCartons'))
        + sSep + getNumeric(GetValueByID('txtTotalInspectedCartons'));
    
    // 60 - Production Status
    sSaveStr += sSep + GetValueByID('txtProductionStatusDate')
        + sSep + GetValueByID('txtPStatus_Remark');

    return sSaveStr;
}
// ---------------------------------------------------------------

// ---- Get PO QA Status Values ----------------------------------
function GetData_POQAStatus() {
    var sSaveStr = '', sNewVal, sSep = "!~|";

    sNewVal = GetValueByID('cboPOQAStatus');
    if (GetValueByID('hdPOQAStatusID') == sNewVal) return '';

    arr = GetValueByID('hdChangeReason').split('|');

    // POStatusDirty; POQAStatusID; POQAStatusDescr; POQAStatusChangeID; POQAStatusChangeDescr
    sSaveStr = '1' + sSep + sNewVal + sSep + GetValueByID('cboPOQAStatus', 'cbo')
        + sSep + arr[0] + sSep + (arr.length > 1 ? arr[1] : '');


    return sSaveStr;
}
// ---------------------------------------------------------------

// ---- Get Item Details -----------------------------------------
function GetData_ItemDetail() {
    var i = 0, i0 = 0, sSaveStr = '', sSep = "!~|";
    intUnSelectedCount = 0;
    for (i = 0; i < iQRItemDtlCount; i++) {
        i0 = getInteger(GetValueByID('hdQLinkedHeaderIndex_' + i));
        if (!GetValueByID('chkIncludePOItem_' + i, 'chk')) intUnSelectedCount++;

        sSaveStr += ((sSaveStr == '') ? "" : "|~!")
            + GetValueByID('hdItemRowID_' + i)
            + sSep + GetValueByID('hdQRPOItemHdrID_' + i)
            + sSep + GetValueByID('chkIncludePOItem_' + i,'nchk');

         //Quantity
         sSaveStr += sSep + getNumeric(GetValueByID('txtAvailableQty_' + i))
		    + sSep + getNumeric(GetValueByID('txtAcceptedQty_' + i))
		    + sSep + getNumeric(GetValueByID('txtBalToInspectQty_' + i))
            + sSep + GetValueByID('chkFurtherInspectionReqd_' + i, 'nchk')
            + sSep + getNumeric(GetValueByID('txtShortStockQty_' + i));

         // Reserve
         sSaveStr += sSep + sSep;

         // 10 - Workmanship
         sSaveStr += sSep + GetValueByID('txtItemSampleSizeCodeDescr_' + i0)
            + sSep + GetValueByID('hdItemSampleCodeID_' + i0)
            + sSep + getNumeric(GetValueByID('txtToInspectQty_' + i0))
            + sSep + getNumeric(GetValueByID('txtInspectedQty_' + i0));
           
         // Reserve
         sSaveStr += sSep + sSep + sSep + sSep + sSep + sSep;

         // 20 - Defects
         sSaveStr += sSep + getNumeric(GetValueByID('hdItemCriticalDefect_' + i0))
            + sSep + getNumeric(GetValueByID('hdItemCriticalDefectsAllowed_' + i0))
            + sSep + getNumeric(GetValueByID('hdItemMajorDefect_' + i0))
            + sSep + getNumeric(GetValueByID('hdItemMajorDefectsAllowed_' + i0))
            + sSep + getNumeric(GetValueByID('hdItemMinorDefect_' + i0))
            + sSep + getNumeric(GetValueByID('hdItemMinorDefectsAllowed_' + i0));

         // Reserve
         sSaveStr += sSep + sSep + sSep + sSep;

         // 30 - Cartons
         sSaveStr += sSep + getNumeric(GetValueByID('txtCartonsPacked_' + i0))
            + sSep + getNumeric(GetValueByID('txtToInspectCartons_' + i0))
            + sSep + getNumeric(GetValueByID('txtCartonsInspected_' + i0))
            + sSep + getNumeric(GetValueByID('txtCartonsPacked2_' + i));
         
         // Reserve
         sSaveStr += sSep + sSep + sSep + sSep + sSep + sSep;
         
         // 40 - ShipTo and/or Size Details
         sSaveStr += sSep + GetData_SizeBreakup(GetValueByID('hdPOItemDtlRowID_' + i), i)
            + sSep + getNumeric(GetValueByID('hdSizeBreakUP_' + i))
            + sSep + getNumeric(GetValueByID('hdShipToBreakUP_' + i));

         sSaveStr += sSep + sSep;

         // 45 - PO Details
         sSaveStr += sSep + GetValueByID('hdPOItemDtlRowID_' + i)
            + sSep + GetValueByID('hdPOTnARowID_' + i)
            + sSep + GetValueByID('hdPOTnAEstimatedDt_' + i);
     }

    return sSaveStr;
}
// ---------------------------------------------------------------

// ---- Get ShipTo and/or Size Details ---------------------------
function GetData_SizeBreakup(sPOItemDtlID, iRow) {
    var iShp, iSz, iShipToLength, iSizeLength, sSuffix, str = '';

    iShipToLength = getNumeric(GetValueByID('hdShipCount_' + sPOItemDtlID + '_' + iRow));
    iSizeLength = getNumeric(GetValueByID('hdSizeCount_' + sPOItemDtlID + '_' + iRow));
    iShipToLength = ((iShipToLength < 1) ? 1 : iShipToLength);
    iSizeLength = ((iSizeLength < 1) ? 1 : iSizeLength);

    for (iShp = 0; iShp < iShipToLength; iShp++) {
        for (iSz = 0; iSz < iSizeLength; iSz++) {

            sSuffix = sPOItemDtlID + '_' + iRow + '_' + iShp + '_' + iSz;

            str += (IsBlank(str) ? '' : "|") + GetValueByID('hdSzShipToID_' + sSuffix)
                + '~' + GetValueByID('hdSzSizeID_' + sSuffix)
                + '~' + getNumeric(GetValueByID('txtSzAvailableQty_' + sSuffix))
                + '~' + getNumeric(GetValueByID('txtSzAcceptedQty_' + sSuffix))
                + '~' + getNumeric(GetValueByID('txtSzShortStockQty_' + sSuffix));
        }   // Size
    }   // Ship To
    return str;
}
// ---------------------------------------------------------------
// ================================================================================================

// ============= Validation =======================================================================
// ---- Check Quantity Deviations --------------------------------
function ValidateData_ItemDetail(sStatus) {
    var i = 0, i0 = 0, sVal, bVal, sInspDt, sActivityDs, sApplicableStatus,
        IsEarlierTnAPending = false, IsPO_OnHold = false, IsEarlierTnATarget = false, IsCrossTnALimit = false,
        sAvailableQtyMoreThanPOQty = '', sAcceptedQtyMoreThanAvailableQty = '', sShortInspection = '', sZeroAcceptedQty = '', 
        sInspectedQtyLessThanToInspectQty = '', sInspectedCartonLessThanToInspectCarton = '',
        sDefect0MoreThenAllowed = '', sDefect1MoreThenAllowed = '', sDefect2MoreThenAllowed = '', sCompareDt = '', sSetLimitValue = '';
    var sVal1 = '', sAvailableQtyMoreThanPOQty1 = '', sAcceptedQtyMoreThanAvailableQty1 = '', sZeroAcceptedQty1 ='',
        sShortInspection1 = '', sInspectedQtyLessThanToInspectQty1 = '', sInspectedCartonLessThanToInspectCarton1 ='',
        sDefect0MoreThenAllowed1 = '', sDefect1MoreThenAllowed1 = '', sDefect2MoreThenAllowed1 ='';

    
    sActivityDs = GetValueByID('hdActivityDescr');
    sInspDt = GetValueByID('txtInspectionDate');
    // ------ Calculate TnA Actual Date Limit -----------
    if (!IsBlank(sInspDt) && (InspectionReportEntry_TnAMinDays > -1 || InspectionReportEntry_TnAMaxDays > -1)) {
        // Min Limit
        if (InspectionReportEntry_TnAMinDays > -1) {
            sCompareDt = jsDateAdd("", 0 - InspectionReportEntry_TnAMinDays, 0, 0);
            if (compareDateV5(sInspDt, sCompareDt, 0) < 0) { sSetLimitValue = sCompareDt; }
        }
        // Max Limit
        if (IsBlank(sSetLimitValue) && (InspectionReportEntry_TnAMaxDays > -1)) {
            sCompareDt = jsDateAdd("", InspectionReportEntry_TnAMaxDays, 0, 0);
            if (compareDateV5(sInspDt, sCompareDt, 0) > 0) { sSetLimitValue = sCompareDt; }
        }
    }
    // --------------------------------------------------

    // ---- Check Item Values ---------------------------
    for (i = 0; i < iQRItemDtlCount; i++) {
        if (!GetValueByID('chkIncludePOItem_' + i, 'chk')) continue;
        i0 = getInteger(GetValueByID('hdQLinkedHeaderIndex_' + i));

        // Earlier Planned Activities are not completed
        if (getNumeric(GetValueByID('hdTarget_' + i)) > 0) IsEarlierTnAPending = true;

        // PO + [Item] -> Cancel; Close Or On Hold
        if (getNumeric(GetValueByID('hdPOStatus_' + i)) > 0) IsPO_OnHold = true;

        // Inspection Date is more than TnA End Date
        sVal = GetValueByID('hdTnAEndDt_' + i);
        if (!IsBlank(sVal) && compareDateV5(sInspDt, sVal, 0) > 0) IsEarlierTnATarget = true;

        // Inspection Date not in POTnA Limit
        if (!IsBlank(sSetLimitValue) && !GetValueByID('chkFurtherInspectionReqd_' + i, 'chk')) IsCrossTnALimit = true;

        // Available quantity is more than PO Quantity. 
        if (getNumeric(GetValueByID('txtAvailableQty_' + i)) > getNumeric(GetValueByID('hdOrderQty_' + i)) - getNumeric(GetValueByID('hdEarlierInspected_' + i))) {
            sAvailableQtyMoreThanPOQty = sCap_51_623_base + '\n';
            sAvailableQtyMoreThanPOQty1 = sCap_51_623_second + '\n';
        }

        // Accepted Quantity is more than Available Quantity. 
        if (getNumeric(GetValueByID('txtAcceptedQty_' + i)) > getNumeric(GetValueByID('txtAvailableQty_' + i))) {
            sAcceptedQtyMoreThanAvailableQty = sCap_51_624_base + '\n';
            sAcceptedQtyMoreThanAvailableQty1 = sCap_51_624_second + '\n';
        }

        // ZERO Accepted Quantity 
        if (getNumeric(GetValueByID('txtAcceptedQty_' + i)) <= 0) {
            sZeroAcceptedQty = sCap_51_625_base + '\n';
            sZeroAcceptedQty1 = sCap_51_625_second + '\n';
        }

        // The item has balance to Inspect, though Further Inspection Required is not checked.
        if (getNumeric(GetValueByID('txtBalToInspectQty_' + i)) > 0 && !GetValueByID('chkFurtherInspectionReqd_' + i, 'chk')) {
            sShortInspection = sCap_51_626_base + '\n';
            sShortInspection1 = sCap_51_626_second + '\n';
        }

        //  Quantity inspected is less than the quantity that was required to be Inspected.
        if (getNumeric(GetValueByID('txtInspectedQty_' + i0)) < getNumeric(GetValueByID('txtToInspectQty_' + i0))) {
            sInspectedQtyLessThanToInspectQty = sCap_51_627_base + '\n';
            sInspectedQtyLessThanToInspectQty1 = sCap_51_627_second + '\n';
        }

        //  Cartons inspected are less than cartons that were required to be Inspected.
        if (getNumeric(GetValueByID('txtCartonsInspected_' + i0)) < getNumeric(GetValueByID('txtToInspectCartons_' + i0))) {
            sInspectedCartonLessThanToInspectCarton = sCap_51_628_base + '\n';
            sInspectedCartonLessThanToInspectCarton1 = sCap_51_628_second + '\n';
        }

        //  Defects Found More Then Defect Allowed
        if (InspectionReportEntry_AQLFormula > 0) {
            if (getNumeric(GetValueByID('hdItemCriticalDefect_' + i0)) > getNumeric(GetValueByID('hdItemCriticalDefectsAllowed_' + i0))) {
                sDefect0MoreThenAllowed = sCap_51_629_base + '\n';
                sDefect0MoreThenAllowed1 = sCap_51_629_second + '\n';
            }
            if (getNumeric(GetValueByID('hdItemMajorDefect_' + i0)) > getNumeric(GetValueByID('hdItemMajorDefectsAllowed_' + i0))) {
                sDefect1MoreThenAllowed = sCap_51_630_base + '\n';
                sDefect1MoreThenAllowed1 = sCap_51_630_second + '\n';
            }
            if (getNumeric(GetValueByID('hdItemMinorDefect_' + i0)) > getNumeric(GetValueByID('hdItemMinorDefectsAllowed_' + i0))) {
                sDefect2MoreThenAllowed = sCap_51_631_base + '\n';
                sDefect2MoreThenAllowed1 = sCap_51_631_second + '\n';
            }
        }
    }
    // --------------------------------------------------

    // ---- Check Report Values -------------------------
    //  Defects Found More Then Defect Allowed
    if (InspectionReportEntry_AQLFormula < 1) {
        if (getNumeric(GetValueByID('txtTotalCritical')) > getNumeric(GetValueByID('txtCriticalDefectsAllowed'))) {
            sDefect0MoreThenAllowed = sCap_51_629_base + '\n';
            sDefect0MoreThenAllowed1 = sCap_51_629_second + '\n';
        }
        if (getNumeric(GetValueByID('txtTotalMajor')) > getNumeric(GetValueByID('txtMajorDefectsAllowed'))) {
            sDefect1MoreThenAllowed = sCap_51_630_base + '\n';
            sDefect1MoreThenAllowed1 = sCap_51_630_second + '\n';
        }
        if (getNumeric(GetValueByID('txtTotalMinor')) > getNumeric(GetValueByID('txtMinorDefectsAllowed'))) {
            sDefect2MoreThenAllowed = sCap_51_631_base + '\n';
            sDefect2MoreThenAllowed1 = sCap_51_631_second + '\n';
        }
    }
    // --------------------------------------------------

    // ---- Alert if TnA Target is Earlier --------------
    sApplicableStatus = "__10__30__";
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0 && IsEarlierTnATarget) {
        sValue = sCap_51_612_base + " " + sInspDt + "'.\n\n" + sCap_51_613_base;
        sValue2 = sCap_51_612_second + " " + sInspDt + "'.\n\n" + sCap_51_613_second;

        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        alert(sVal);
        return false;
    }
    // --------------------------------------------------

    // ---- Alert on Earlier Activity Pending -----------
    sApplicableStatus = InspectionReportEntry_StatusAccepted; //  + InspectionReportEntry_StatusRejected;
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0 && IsEarlierTnAPending) {
        sValue = sCap_51_616_base + " " + sActivityDs + ' ' + sCap_51_617_base + '\n' + sCap_51_618_base + '\n\n' + sCap_51_619_base;
        sValue2 = sCap_51_616_second + " " + sActivityDs + ' ' + sCap_51_617_second + '\n' + sCap_51_618_second + '\n\n' + sCap_51_619_second;

        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        alert(sVal);
        return false;
    }
    // --------------------------------------------------

    // ---- Alert on PO Item Status ---------------------
    sApplicableStatus = InspectionReportEntry_StatusAccepted;
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0 && IsPO_OnHold) {
        alert(sCap_51_620);
        return false;
    }
    // --------------------------------------------------

    // ---- Alert if No Comments ------------------------
    sApplicableStatus = "__20__45__50__60__62__65__" + (!IsBlank(sZeroAcceptedQty) ? "40__" : "");
    bVal = InspectionReportEntryComments_HasComments();
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0 && !bVal) {
        sValue = sCap_51_621_base + " " + GetValueByID('cboStatus', 'cbo')
            + (sZeroAcceptedQty ? " " + sCap_51_622_base : "") + "?";

        sValue2 = sCap_51_621_second + " " + GetValueByID('cboStatus', 'cbo')
            + (sZeroAcceptedQty ? " " + sCap_51_622_second : "") + "?";

        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        alert(sVal);
        return false;
    }
    // --------------------------------------------------

    // ---- Alert on Actual Date Limit ------------------
    sApplicableStatus = InspectionReportEntry_StatusAccepted;
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0 && !IsBlank(sSetLimitValue) && IsCrossTnALimit) {
        // Set Date
        SetValueByID('txtInspectionDate', '', sSetLimitValue);
        SetValueByID('hdInspectionDate', '', sSetLimitValue);
        SetAttributeByID('txtInspectionDate', '', 'fontWeight', 'Bold');

        sValue = sCap_51_800_base + ' ' + ((InspectionReportEntry_TnAMinDays > -1) ? sCap_51_801_base + ' ' + InspectionReportEntry_TnAMinDays : '')
            + ((InspectionReportEntry_TnAMinDays > -1 && InspectionReportEntry_TnAMaxDays > -1) ? ' ' + sCap_51_802_base + ' ' : '')
            + ((InspectionReportEntry_TnAMaxDays > -1) ? sCap_51_568_base + ' ' + InspectionReportEntry_TnAMaxDays : '')
            + ' ' + sCap_51_803_base;

        sValue2 = sCap_51_800_second + ' ' + ((InspectionReportEntry_TnAMinDays > -1) ? sCap_51_801_second + ' ' + InspectionReportEntry_TnAMinDays : '')
            + ((InspectionReportEntry_TnAMinDays > -1 && InspectionReportEntry_TnAMaxDays > -1) ? ' ' + sCap_51_802_second + ' ' : '')
            + ((InspectionReportEntry_TnAMaxDays > -1) ? sCap_51_568_second + ' ' + InspectionReportEntry_TnAMaxDays : '')
            + ' ' + sCap_51_803_second;

        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        alert(sVal);
        return false;
    }
    // --------------------------------------------------
     
    // ---- ** WARNING ** -------------------------------
    sVal = "";
    sVal1 = '';
    sVal += sAvailableQtyMoreThanPOQty;
    sVal += sAcceptedQtyMoreThanAvailableQty;

    sVal1 += sAvailableQtyMoreThanPOQty1;
    sVal1 += sAcceptedQtyMoreThanAvailableQty1;

    sApplicableStatus = InspectionReportEntry_StatusAccepted + InspectionReportEntry_StatusRejected;
    if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0) {
            sVal += sInspectedQtyLessThanToInspectQty;
            sVal += sInspectedCartonLessThanToInspectCarton;

            sVal1 += sInspectedQtyLessThanToInspectQty1;
            sVal1 += sInspectedCartonLessThanToInspectCarton1;

        }

        sApplicableStatus = InspectionReportEntry_StatusAccepted;
        if (sApplicableStatus.indexOf('_' + sStatus + '_') >= 0) {
        sVal += sZeroAcceptedQty;
        sVal += sShortInspection;
        sVal += sDefect0MoreThenAllowed + sDefect1MoreThenAllowed + sDefect2MoreThenAllowed;

        sVal1 += sZeroAcceptedQty1;
        sVal1 += sShortInspection1;
        sVal1 += sDefect0MoreThenAllowed1 + sDefect1MoreThenAllowed1 + sDefect2MoreThenAllowed1;

    }

    if (!IsBlank(sVal)) {
        sValue = sCap_51_555_base + "\n\n" + sVal + "\n" + sCap_51_556_base;
        sValue2 = sCap_51_555_second + "\n\n" + sVal1 + "\n" + sCap_51_556_second;
        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        if(!confirm(sVal)) return false;
    }
   // ---------------------------------------------------

    return true;
} 
// ---------------------------------------------------------------
// ================================================================================================

// ============= Save =============================================================================
// ---- Check if PO QA Status Changed ----------------------------
function CheckIfPOQAStatusChanged() {
    var oNew, sOld, arr;
    oNew = GetObjectByID('cboPOQAStatus');
    sOld = GetValueByID('hdPOQAStatusID');
    if (oNew == null) return true;
    if (allTrim(oNew.value) == allTrim(sOld)) return true;

    arr = GetValueByID('hdChangeReason').split('|');
    jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=365&OptionID=' + InspectionReportEntry_OptionID + '&CancelID=' + arr[0] + '&CancelDs=' + (arr.length > 1 ? arr[1] : 0) + '&ReturnField=hdChangeReason&PostActionButton=btnSaveDataNow', sCap_00_220, 1, false, false, 400, 300);
    return false;
}
// ---------------------------------------------------------------
var intUnSelectedCount = 0;
// ---- Save Data via AJAX ---------------------------------------
function SaveDataNow(iCalledFrom) {
    if (AjaxObj == null || InspectionReportEntry_Mode < 1) return;
    if (!_jsRecDirty && iCalledFrom < 1) return;

    var sVal = '', sStatus, sInspDt, sRtnVal = '', sHdrStr = '', sItemStr = '', sPOSQAtatusStr = '', sStatusStr = '', sQRParamStr = '', sQRPStatusStr = '', sCommentStr = '';

    // ---- Get Data ------------------------------------
    sStatus = GetValueByID('cboStatus');
    sInspDt = GetValueByID('txtInspectionDate');
    sHdrStr = GetData_Header();
    sItemStr = GetData_ItemDetail();
    if (iCalledFrom > 0) {
        sQRParamStr = GetValueByID('hdQRParam_SaveData');
        sQRPStatusStr = GetValueByID('hdQRPStatus_SaveData');
        sCommentStr = InspectionReportEntryComments_SaveComments();
        sPOSQAtatusStr = GetData_POQAStatus();
        sStatusStr = sStatus + sSep + InspectionReportEntry_QRStatus;
    }
    // --------------------------------------------------

    // ---- Promt If Any Item Removed -------------------
    if (intUnSelectedCount > 0) {
        if (!confirm(intUnSelectedCount + ' ' + sCap_51_554)) return;
    }
    // --------------------------------------------------   

    // ---- Save Now ------------------------------------
    if (_jsIsUpdating) return;
     _jsIsUpdating = true;
    sRtnVal = AjaxObj.InspectionReportEntry_SaveViaAJAX(InspectionReportEntry_QRHdrID, InspectionReportEntry_AQLFormula, sInspDt,
        sHdrStr, sItemStr, sPOSQAtatusStr, sStatusStr, sQRParamStr, sCommentStr, GetValueByID('hdQRPOItemHdrIDNotToUpdate'), sQRPStatusStr);
    if (sRtnVal == null || sRtnVal.value == null)
        sVal = sCap_51_558;
    else sVal = sRtnVal.value;
    // --------------------------------------------------

    // ---- Post Save -----------------------------------
    jsErrorCode2Msg(sVal);
    
    // Refresh Nav
    SetParentValueByID('hdRowID', '', InspectionReportEntry_QRHdrID);
    setTimeout("SetParentAttributeByID('btnRefreshFromChild', '', 'click', '')", 1000);
    _jsRecDirty = false;

    // Refresh ME
    if (IsBlank(sVal)) {
        if (iCalledFrom > 0 || intUnSelectedCount > 0)
            SetAttributeByID('btnSubmit', '', 'click', '');
    }
    // --------------------------------------------------
   
}
// ---------------------------------------------------------------

// ---- Save Data ------------------------------------------------
function SaveData() {
    if (AjaxObj == null ||InspectionReportEntry_Mode < 1 || _jsIsUpdating) return;
    var sVal = "", iVal = 0, sStatus, iDeviationMode = 0;

    // ---- Fetch Status --------------------------------
    sStatus = GetValueByID('cboStatus');
    // --------------------------------------------------

    // ---- Validate Data -------------------------------
    if (!ValidateData_ItemDetail(sStatus)) return;
    // --------------------------------------------------

    // ---- Validate UDP --------------------------------
    sVal = ""; iVal = 0;
    if (getNumeric(sStatus) > 0) {
        if (InspectionReportEntry_StatusAccepted.indexOf('_' + sStatus + '_') >= 0) iVal = 1;
        else if (InspectionReportEntry_StatusRejected.indexOf('_' + sStatus + '_') >= 0) iVal = 7;
    }
    if (QRParam_SaveData) sVal = QRParam_SaveData(iVal);
    if (!IsBlank(sVal)) {
        sValue = sCap_51_614_base + '\n\n' + sVal + '\n\n' + sCap_51_615_base + ' ' + GetValueByID('cboStatus', 'cbo') + '.';
        sValue2 = sCap_51_614_second + '\n\n' + sVal + '\n\n' + sCap_51_615_second + ' ' + GetValueByID('cboStatus', 'cbo') + '.';
        sVal = sValue + (sValue != sValue2 ? '\n\n' + sValue2 : '');
        alert(sVal);
        return;
    }
    // --------------------------------------------------

    // ---- Validate Production Status ------------------
    sVal = "";
    QRPStatus_SaveData();
    // --------------------------------------------------
    
    // -- Change Status ---------------------------------
    // If Making a Plan(0), ask and change to Plan Ready(10)		
    //    if (getNumeric(sStatus) == 0 && confirm("Do you want to change the status to 'PLAN READY'?")) 
    //    { sStatus = '10'; SetValueByID('cboStatus', '', sStatus); }
    // --------------------------------------------------
    
    // -- Change Status ---------------------------------
    // If Making a Plan(0), ask and change to Plan Ready(10)
    if (InspectionReportEntry_StatusAccepted.indexOf('_' + sStatus + '_') >= 0) {
        sVal = AjaxObj.InspectionReportEntry_GetDeviationModeViaAJAX(InspectionReportEntry_QRHdrID, InspectionReportEntry_OptionID);
        if (sVal == null || sVal.value == null || IsBlank(sVal.value))
            iDeviationMode = 0;
        else iDeviationMode = getInteger(sVal.value);

        if (iDeviationMode == -1) {
            alert(sCap_51_611);
            sStatus = '30'; SetValueByID('cboStatus', '', sStatus); 
        }
        else if (iDeviationMode == 9) {
            if(confirm(sCap_51_552)) 
                sStatus = '65'; 
            else sStatus = '30';
            SetValueByID('cboStatus', '', sStatus); 
        }
    }
    // --------------------------------------------------

    // ---- Check if PO QA Status Changed ---------------
    if (!CheckIfPOQAStatusChanged()) return;
    // --------------------------------------------------

    // ---- Save Now ------------------------------------
    SaveDataNow(1);
    // --------------------------------------------------

}
// ---------------------------------------------------------------
// ================================================================================================
