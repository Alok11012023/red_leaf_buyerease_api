var POLogisticDetails_OptionID = '';
var POLogisticDetails_POMode = 0;
var POLogisticDetails_TnaTargetDate_21 = 0;
var POLogisticDetails_TnaTargetDate_31 = 0;
var POLogisticDetails_CustomerID = '';
var POLogisticDetails_VendorID = '';

function POLogisticDetails_setVars(sOptionID, iPOMode, iTnaTargetDate_21, iTnaTargetDate_31, sCustomerID, sVendorID) {
    POLogisticDetails_OptionID = sOptionID;
    POLogisticDetails_POMode = iPOMode;
    POLogisticDetails_TnaTargetDate_21 = iTnaTargetDate_21;
    POLogisticDetails_TnaTargetDate_31 = iTnaTargetDate_31;
    if (sCustomerID.indexOf('|') >= 0) sCustomerID = '';
    POLogisticDetails_CustomerID = sCustomerID;
    SetAttributeByID("spnLCCustomerBank", "html", 'visibility', IsBlank(sCustomerID) ? 'hidden':'');

    if (sVendorID.indexOf('|') >= 0) sVendorID = '';
    POLogisticDetails_VendorID = sVendorID;
    SetAttributeByID("spnPIVendorBank", "html", 'visibility', IsBlank(sVendorID) ? 'hidden' : '');
}
//========= PO Verified ON =======================================//
function POVerifiedON_OnClickCheckRow(iRow) {
    SetDateCell(iRow, "POVerifiedON", "POVerifiedON", 1);
}
//================================================================//

//========= PI Details ===========================================//
function PIDetails_OnClickCheckRow(iRow) {
    SetDateCell(iRow, "PIReceivedON", "PIDetails", 12);
    SetDateCell(iRow, "PIDate", "PIDetails", 13);
    SetDateCell(iRow, "PINo", "PIDetails", 14);
    SetDateCell(iRow, "PIModifiedON", "PIDetails", 15);
    SetDateCell(iRow, "PISentON", "PIDetails", 16);
    SetHelpCell(iRow, "PIVendorBank", "PIDetails", 18);
}
function PIReceivedON_OnChange(iRow) {
    var dtRow, sShow;

    dtRow = GetObjectByID('txtPIReceivedON_' + iRow);
    if(dtRow == null) return;
    ValidatingDateField(dtRow, 0, 'hdPIReceivedON_' + iRow, 0, 0);

    sShow = IsBlank(dtRow.value) ? 'hidden' : '';
    SetAttributeByID("spnPIDate_" + iRow, "html", 'visibility', sShow);
    SetAttributeByID("spnPINo_" + iRow, "", 'visibility', sShow);
    SetAttributeByID("spnPIModifiedON_" + iRow, "html", 'visibility', sShow);
    SetAttributeByID("spnPISentON_" + iRow, "html", 'visibility', sShow);
}
//================================================================//


//========= LC Details ===========================================//
function LCDetails_OnClickCheckRow(iRow) {
    SetBooleanCell(iRow, "LCNotRequired", "LCDetails", 22);
    SetDateCell(iRow, "LCExpectedON", "LCDetails", 23);
    SetDateCell(iRow, "LCReceivedON", "LCDetails", 24);
    SetDateCell(iRow, "LCNo", "LCDetails", 25);
    SetDateCell(iRow, "LCDate", "LCDetails", 26);
    SetDateCell(iRow, "LCExpiryON", "LCDetails", 27);
    SetHelpCell(iRow, "LCCustomerBank", "LCDetails", 28);
}

function LCNotRequired_OnClick(iRow) {
    var dtRow, sShow;
    sShow = GetValueByID('txtLCNotRequired_' + iRow, 'chk') ? 'hidden' : '';
    SetAttributeByID("spnLCExpectedON_" + iRow, "", 'visibility', sShow);
    SetAttributeByID("spnLCReceivedON_" + iRow, "html", 'visibility', sShow);
    LCReceivedON_OnChange(iRow);
}

function LCReceivedON_OnChange(iRow) {
    var dtRow, sShow;
    dtRow = GetObjectByID('txtLCReceivedON_' + iRow);
    if (dtRow == null) return;
    ValidatingDateField(dtRow, 0, 'hdLCReceivedON_' + iRow, 0, 0);

    sShow = (GetValueByID('txtLCNotRequired_' + iRow, 'chk') || IsBlank(dtRow.value)) ? 'hidden' : '';
    SetAttributeByID("spnLCNo_" + iRow, "", 'visibility', sShow);
    SetAttributeByID("spnLCDate_" + iRow, "html", 'visibility', sShow);
    SetAttributeByID("spnLCExpiryON_" + iRow, "html", 'visibility', sShow);
}
//================================================================//

//========= Term Details =========================================//
function TermDetails_OnClickCheckRow(iRow) {
    SetHelpCell(iRow, "TermPrice", "TermDetails", 32);
    SetHelpCell(iRow, "TermPayment", "TermDetails", 33);
    SetHelpCell(iRow, "TermShipment", "TermDetails", 34);
}
//================================================================//

//========= Delivery Dates =======================================//
function DeliveryDates_OnClickCheckRow(iIdx) {
    SetDateCell(iIdx, "DeliveryDt", "DeliveryDates", 101);
    SetDateCell(iIdx, "ConfirmDelDt", "DeliveryDates", 102);
    SetDateCell(iIdx, "ShipTargetDt", "DeliveryDates", 103);
    SetDateCell(iIdx, "ExFactory", "DeliveryDates", 104);
    SetDateCell(iIdx, "MaxTnAEndDt", "DeliveryDates", 105);
    SetDateCell(iIdx, "ETDDate", "DeliveryDates", 106);
    SetDateCell(iIdx, "InDCDate", "DeliveryDates", 107);
    SetDateCell(iIdx, "InStoreDate", "DeliveryDates", 108);
}

function DeliveryDate_OnChange(iIdx) {
	var dtRow, sDelDt, sDelDt2, oConDelDt;
	    
    dtRow = GetObjectByID('txtDeliveryDt_' + iIdx);
	if (dtRow == null || dtRow.readOnly) return;
    ValidatingDateField(dtRow, 0, 'hdDeliveryDt_' + iIdx, 0, 1);
    
    sDelDt = GetValueByID('hdDeliveryDt_' + iIdx);
    sDelDt2 = GetValueByID('hdDeliveryDt2_' + iIdx);

    if (allTrim(sDelDt2) == allTrim(sDelDt)) return;
    SetValueByID('hdDeliveryDt2_' + iIdx, '', sDelDt);

    oConDelDt = GetObjectByID('txtConfirmDelDt_' + iIdx);
    if (!IsBlank(sDelDt) && oConDelDt != null && IsBlank(oConDelDt.value) && !oConDelDt.readOnly){
    	oConDelDt.value = sDelDt;
    	SetValueByID('hdConfirmDelDt_' + iIdx, '', oConDelDt.value);
    	ConfirmDelDt_OnChange(iIdx);
    }
}

function ConfirmDelDt_OnChange(iIdx){
    var dtRow, oShipDt, sConDelDt, sConDelDt2, sCompareWith, iType, iTnaTargetDate;

    dtRow = GetObjectByID('txtConfirmDelDt_' + iIdx);
    if (dtRow == null || dtRow.readOnly) return;
    ValidatingDateField(dtRow, 0, 'hdConfirmDelDt_' + iIdx, 0, 1);

    sConDelDt = GetValueByID('hdConfirmDelDt_' + iIdx);
    sConDelDt2 = GetValueByID('hdConfirmDelDt2_' + iIdx);
        
    if (allTrim(sConDelDt2) == allTrim(sConDelDt)) return;
    SetValueByID('hdConfirmDelDt2_' + iIdx, '', sConDelDt);

    // ------ Compare With TnA End Date ------------------------------------------
    iTnaTargetDate = ((getInteger(GetValueByID('hdPOTypeID_' + iIdx)) < 50) ? POLogisticDetails_TnaTargetDate_21 : POLogisticDetails_TnaTargetDate_31);
    if (iTnaTargetDate < 2)
    {
        sCompareWith = GetValueByID('txtMaxTnAEndDt_' + iIdx);
        if (!IsBlank(sCompareWith)) {
            iType = compareDateV5(dtRow.value, sCompareWith, 0);
            if (iType < 0) {
                dtRow.value = sCompareWith;
                SetValueByID('hdConfirmDelDt_' + iIdx, '', dtRow.value);
                SetValueByID('hdConfirmDelDt2_' + iIdx, '', dtRow.value);
            }
            dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');
        }
    }
    // ---------------------------------------------------------------------------

    // ------ Compare With PO Receipt Date ---------------------------------------
    sCompareWith = GetValueByID('hdPOReceiptDt_' + iIdx);
    if (!IsBlank(sCompareWith)) {
        iType = compareDateV5(dtRow.value, sCompareWith, 0);
        if (iType < 0) {
            dtRow.value = sCompareWith;
            SetValueByID('hdConfirmDelDt_' + iIdx, '', dtRow.value);
            SetValueByID('hdConfirmDelDt2_' + iIdx, '', dtRow.value);
        }
        dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');
    }
    // ---------------------------------------------------------------------------

    // ------ Set Ship Target Date -----------------------------------------------
    oShipDt = GetObjectByID('txtShipTargetDt_' + iIdx);
    if (!IsBlank(dtRow.value) && oShipDt != null && !oShipDt.readOnly) 
    {
        iType = getInteger(GetValueByID('hdPaddingDays_' + iIdx));
        oShipDt.value = jsDateAdd(dtRow.value, 0 - iType, 0, 0);
     	SetValueByID('hdShipTargetDt_' + iIdx, '', oShipDt.value);
        ShipTargetDt_OnChange(iIdx);
    }
    // ---------------------------------------------------------------------------

    //-------------------------to calculate order Qty is Divisibale to Master QTy
    function CalcMasterQty(jCalledFrom) {
        var intRemainder = 0, jMQty;
        //jMQty = getNumeric(GetValueByID('txtOrderQty')) / getNumeric(GetValueByID('txtOQty'));
        intRemainder = (getNumeric(GetValueByID('txtOrderQty')) % getNumeric(GetValueByID('txtOQty')))
        if (!intRemainder == 0)
            alert('Order Qty is not divisible to Master Qty')
    }
}

function POETDDate_OnChange(iIdx) {
    var iType, iTnaTargetDate, dtRow, sETDDate, sETDDate2, sCompareWith;
    dtRow = GetObjectByID('txtETDDate_' + iIdx);
    if (dtRow == null || dtRow.readOnly) return;
    ValidatingDateField(dtRow, 0, 'hdETDDate_' + iIdx, 0, 1);

    sETDDate = GetValueByID('hdETDDate_' + iIdx);
    sETDDate2 = GetValueByID('hdETDDate2_' + iIdx);

    if (allTrim(sETDDate2) == allTrim(sETDDate)) return;
    SetValueByID('hdETDDate2_' + iIdx, '', sETDDate);

    // ------ Compare With TnA End Date ------------------------------------------
    iTnaTargetDate = ((getInteger(GetValueByID('hdPOTypeID_' + iIdx)) < 50) ? POLogisticDetails_TnaTargetDate_21 : POLogisticDetails_TnaTargetDate_31);
    if (iTnaTargetDate < 2) {
        sCompareWith = GetValueByID('txtMaxTnAEndDt_' + iIdx);
        if (!IsBlank(sCompareWith)) {
            iType = compareDateV5(dtRow.value, sCompareWith, 0);
            if (iType < 0) {
                dtRow.value = sCompareWith;
                SetValueByID('hdETDDate_' + iIdx, '', dtRow.value);
                SetValueByID('hdETDDate2_' + iIdx, '', dtRow.value);
            }
            dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');
        }
    }
    // ---------------------------------------------------------------------------
}

function ShipTargetDt_OnChange(iIdx){
    var dtRow, sShipDate, sShipDate2, iDays, oExFactory;
    dtRow = GetObjectByID('txtShipTargetDt_' + iIdx);
    if (dtRow == null || dtRow.readOnly) return;
    ValidatingDateField(dtRow, 0, 'hdShipTargetDt_' + iIdx, 0, 1);

    sShipDate = GetValueByID('hdShipTargetDt_' + iIdx);
    sShipDate2 = GetValueByID('hdShipTargetDt2_' + iIdx);

    if (allTrim(sShipDate2) == allTrim(sShipDate)) return;
    SetValueByID('hdShipTargetDt2_' + iIdx, '', sShipDate);

    // ------ Set Ex Factory Date ------------------------------------------------
    oExFactory = GetObjectByID('txtExFactory_' + iIdx);
    if (!IsBlank(dtRow.value) && oExFactory != null && !oExFactory.readOnly) {
        iDays = getInteger(GetValueByID('hdShipTermDays_' + iIdx));
        oExFactory.value = jsDateAdd(dtRow.value, 0 - iDays, 0, 0);
        SetValueByID('hdExFactory_' + iIdx, '', oExFactory.value);
    }
    // ---------------------------------------------------------------------------
}
//================================================================//

//========= Extensions ============================================//
function Extensions_OnClickCheckRow(iIdx) {
    SetDateCell(iIdx, "ExtendedDt", "Extensions", 111);
    SetDateCell(iIdx, "ExExFactoryDt", "Extensions", 112);
    SetDateCell(iIdx, "ExReason", "Extensions", 113);
}

function ExtendedDt_OnChange(iIdx)
{
    var iType, dtRow;
    dtRow = GetObjectByID('txtExtendedDt_' + iIdx);
    if (dtRow == null || dtRow.readOnly) return false;
    ValidatingDateField(dtRow, 0, 'hdExtendedDt_' + iIdx, 0, 0);

    // ------ Compare With Latest Delivery Date ----------------------------------
    iType = compareDateV5(dtRow.value, GetValueByID('hdLatestDelDt_' + iIdx), 0);
    if (iType < 0) {
        dtRow.value = GetValueByID('hdLatestDelDt_' + iIdx);
        SetValueByID('hdExtendedDt_' + iIdx, '', dtRow.value);
    }
    dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');
    if (iType < 0) return false;
    // ---------------------------------------------------------------------------

    // ------ Compare With Extended Limit ----------------------------------------
    iType = compareDateV5(GetValueByID('hdMaxExtendedDt_' + iIdx), dtRow.value, 0);
    if (iType < 0) {
        dtRow.value = GetValueByID('hdMaxExtendedDt_' + iIdx);
        SetValueByID('hdExtendedDt_' + iIdx, '', dtRow.value);
    }
    dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');    
    // ---------------------------------------------------------------------------
    return (iType >= 0);
}

function ExExFactory_OnChange(iIdx) {
    var iType, dtRow, oExFactoryDt;
    dtRow = GetObjectByID('txtExExFactoryDt_' + iIdx);
    if (dtRow == null || dtRow.readOnly) return false;
    ValidatingDateField(dtRow, 0, 'hdExExFactoryDt_' + iIdx, 0, 1);

    oExFactoryDt = GetObjectByID('txtExFactory_' + iIdx);
    if (oExFactoryDt == null) return false;
    iType = compareDateV5(dtRow.value, oExFactoryDt.value, 0);
    if (iType < 0) {
        dtRow.value = oExFactoryDt.value;
        SetValueByID('hdExExFactoryDt_' + iIdx, '', dtRow.value);
    }
    dtRow.style.fontWeight = ((iType < 0) ? 'Bold' : '');
    return (iType >= 0);
}
//================================================================//

//========= Commission ===========================================//
function Commission_OnClickCheckRow(iIdx) {

    SetDateCell(iIdx, "CboCAmtType", "Commission", 0, 'CboCAmtType', 'cbo');
    SetDateCell(iIdx, "CboVAmtType", "Commission", 0, 'CboCAmtType','cbo');

    SetDateCell(iIdx, "CommissionCustomerPage", "Commission", 121, 'CboCAmtType');
    SetDateCell(iIdx, "CommissionVendorPage", "Commission", 122, 'CboVAmtType');
}

function GetCommissionPercentage() {
//    if (document.Form1.chkCommission == null) return;

//    var i;
//    if (document.Form1.chkCommission.length == null) {
//        if (document.Form1.chkCommission.checked && !document.Form1.chkCommission.disabled) {
//            if (document.Form1.txtCommissionCustomerPage != null && !document.Form1.txtCommissionCustomerPage.readOnly)
//                document.Form1.txtCommissionCustomerPage.value = POWizard.GetCommissionPage('01', document.Form1.hdCommCustomerID.value, document.Form1.hdCommDeptID.value, document.Form1.hdCommProductID.value).value;
//            if (document.Form1.txtCommissionVendorPage != null && !document.Form1.txtCommissionVendorPage.readOnly)
//                document.Form1.txtCommissionVendorPage.value = POWizard.GetCommissionPage('02', document.Form1.hdCommVendorID.value, '', document.Form1.hdCommProductID.value).value;
//        }
//    }
//    else {
//        for (i = 0; i < document.Form1.chkCommission.length; i++) {
//            if (document.Form1.chkCommission[i].checked && !document.Form1.chkCommission[i].disabled) {
//                if (document.Form1.txtCommissionCustomerPage[i] != null && !document.Form1.txtCommissionCustomerPage[i].readOnly)
//                    document.Form1.txtCommissionCustomerPage[i].value = POWizard.GetCommissionPage('01', document.Form1.hdCommCustomerID[i].value, document.Form1.hdCommDeptID[i].value, document.Form1.hdCommProductID[i].value).value;
//                if (document.Form1.txtCommissionVendorPage[i] != null && !document.Form1.txtCommissionVendorPage[i].readOnly)
//                    document.Form1.txtCommissionVendorPage[i].value = POWizard.GetCommissionPage('02', document.Form1.hdCommVendorID[i].value, '', document.Form1.hdCommProductID[i].value).value;
//            }
//        }
//    }
}
//================================================================//

//========= Voyage ===============================================//
function Voyage_OnClickCheckRow(iIdx) {
    SetHelpCell(iIdx, "ShipVia", "Voyage", 131);
    SetHelpCell(iIdx, "PortOfLoad", "Voyage", 132);
    SetHelpCell(iIdx, "PortOfDischarge", "Voyage", 133);
    SetDateCell(iIdx, "Destination", "Voyage", 134);
}

function Voyage_OnChangePortOfDischarge(iIDx) {
    var sFromField, sToField, sHD, sHD2;
    sHD = 'hdPortOfDischargeID';
    sHD2 = 'hdPortOfDischargeID2';
    sFromField = 'txtPortOfDischarge';
    sToField = 'txtDestination';
    if (iIDx != null && iIDx >= 0) {
        sHD += "_" + iIDx; sHD2 += "_" + iIDx;
        sFromField += "_" + iIDx; sToField += "_" + iIDx;
    }
    if (allTrim(GetValueByID(sHD2)) == allTrim(GetValueByID(sHD))) return;
    SetValueByID(sHD2, '', GetValueByID(sHD));
    SetValueByID(sToField, '', GetValueByID(sFromField));
}
//================================================================//

//========= Item Header ===============================================//
function ItemHeader_OnClickCheckRow(iIdx) {
    SetAttributeByID('cboItemRepeat_' + iIdx, '', 'disabled', !GetValueByID('chkItemHeader_' + iIdx, 'chk'));
    if (GetValueByID('cboItemRepeat', 'vcbo') > -1 && GetValueByID('chkItemHeader_' + iIdx, 'chk'))
        SetValueByID('cboItemRepeat_' + iIdx, 'cboidx', GetValueByID('cboItemRepeat', 'cboidx'));
}

function OnChangeHeader_ItemRepeat() {    
    var IsChecked, i, iLength;
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    if (iLength == 0) return;
    if(GetValueByID('cboItemRepeat', 'vcbo') < 0) return;
    for (i = 0; i < iLength; i++) {
        if (GetAttributeByID('chkItemHeader_' + i, 'chk', 'disabled') || !GetValueByID('chkItemHeader_' + i, 'chk')) continue;
        SetValueByID('cboItemRepeat_' + i, 'vcbo', GetValueByID('cboItemRepeat', 'vcbo'));
    }
}

//================================================================//

//========= Check All ============================================//
function OnClickCheckALL(sChk, iType) {
    if (IsBlank(sChk)) return;
    var IsChecked, i, iLength;
    IsChecked = GetValueByID('chk' + sChk, 'chk');
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    if (iLength == 0) return;

    for (i = 0; i < iLength; i++) { 
        if (GetAttributeByID('chk' + sChk + '_' + i, 'chk', 'disabled')) continue;
        SetValueByID('chk' + sChk + '_' + i, 'chk', IsChecked);
        
            switch (iType) {
                case 1:             // PO Verified ON
                    POVerifiedON_OnClickCheckRow(i); 
                    break;
                case 11:             // PI Details
                    PIDetails_OnClickCheckRow(i); 
                    break;
                case 21:             // PI Details
                    LCDetails_OnClickCheckRow(i); 
                    break;
                case 31:             // Term Details
                    TermDetails_OnClickCheckRow(i); 
                    break;
                case 100:             // Delivery Dates
                    DeliveryDates_OnClickCheckRow(i);
                    break;
                case 110:             // Extensions
                    Extensions_OnClickCheckRow(i);
                    break;
                case 120:             // Commission
                    Commission_OnClickCheckRow(i);
                    break;
                case 130:             // Voyage
                    Voyage_OnClickCheckRow(i);
                    break;
                case 150:             // Item Header
                    ItemHeader_OnClickCheckRow(i);
                    break;
                case 200:             // POItemDtl Generate TnA
                    break;
                case 201:             // POItemDtl Add Activity
                    break;
                case 202:             // POItemDtl Revise TnA
                    break;
            }   // switch
    }   // for
}
//================================================================//

//========= Set One Row Date =====================================//
function OnChangeHeader(sDt, sChk, sDataType, iType,cbo) {
    var dtHdr, hdHdr2, i, j;

    iLength = getInteger(GetValueByID('hdCheckBoxCount'));

    dtHdr = GetObjectByID('txt' + sDt);
    hdHdr2 = GetObjectByID('hd' + sDt + '2');
    if (dtHdr == null) return;
    if (iType == 121 || iType == 122) {
        if (cbo == undefined || GetValueByID(cbo, 'vcbo') == '0' && !IsBlank(dtHdr.value))
            checkPercentage(dtHdr);
    }

    if (sDataType == 'D') ValidatingDateField(dtHdr, 0, 'hd' + sDt, 0, 0);

    if (hdHdr2 != null) {
        if (sDataType == 'B') {
            hdHdr2.value = (dtHdr.checked) ? '1' : '0';
        }
        else {
            if (allTrim(dtHdr.value) == allTrim(hdHdr2.value)) return;
            hdHdr2.value = dtHdr.value;
        }
    }
   
    if(iType == 133){Voyage_OnChangePortOfDischarge();}

    for (i = 0; i < iLength; i++) {       
        if (sDataType == 'B')
            SetBooleanCell(i, sDt, sChk, iType);
        else if (sDataType == 'H')
            SetHelpCell(i, sDt, sChk, iType);
        else
            SetDateCell(i, sDt, sChk, iType, cbo); 
    }// for
}
//================================================================//

//========= Set One Row Date =====================================//
function SetDateCell(iIdx, sDt, sChk, iType, cbo, controlType) {
    var dtRow, imgRow, IsChecked, sHdrVal;
    if (controlType == undefined || controlType != 'cbo')
        dtRow = GetObjectByID('txt' + sDt + '_' + iIdx, '');
    else
        dtRow = GetObjectByID('' + sDt + '_' + iIdx, '');

    if (dtRow == null) return;
    if (iType == 121 || iType == 122) {
        if (cbo == undefined || GetValueByID(cbo + '_' + iIdx, 'vcbo') == '0' && !IsBlank(dtRow.value))
        checkPercentage(dtRow);
    }

    IsChecked = GetValueByID('chk' + sChk + '_' + iIdx, 'chk');
    if (controlType == undefined || controlType != 'cbo')
        sHdrVal = GetValueByID('txt' + sDt);
    else
        sHdrVal = GetValueByID('' + sDt,'vcbo');

    if (IsChecked && !dtRow.readOnly && !IsBlank(sHdrVal)) {
        dtRow.value = sHdrVal; SetValueByID('hd' + sDt + '_' + iIdx, '', sHdrVal);
    }
    if (iType == 121 || iType == 122) {
        if (cbo == undefined || GetValueByID(cbo + '_' + iIdx, 'vcbo') == '0' && !IsBlank(dtRow.value))
            checkPercentage(dtRow);
    }

    dtRow.disabled = !IsChecked || dtRow.readOnly;
   
    imgRow = GetObjectByID('img_txt' + sDt + '_' + iIdx);
    if (imgRow != null)
    { imgRow.disabled = dtRow.disabled; imgRow.src = jRootPath + (dtRow.disabled ? '/sysImages/blank.gif' : '/images/CalendarIcon.gif'); }

    if (dtRow.disabled) return;

    switch (iType) {
        case 1:             // PO Verified ON
            // Post Change - Call On Blur
            break;
        case 12:             // PI Received ON
            PIReceivedON_OnChange(iIdx);
            break;
        case 24:             // LC Received ON
            LCReceivedON_OnChange(iIdx);
            break;
        case 101:             // Delivery Date
            DeliveryDate_OnChange(iIdx);
            break;
        case 102:             // Confirm Delivery Date
            ConfirmDelDt_OnChange(iIdx);
            break;
        case 103:             // Ship Target Date
            ShipTargetDt_OnChange(iIdx);
            break;
        case 106:             // ETD Date
            POETDDate_OnChange(iIdx);
            break;
        case 111:             // Extensions Extended Date
            ExtendedDt_OnChange(iIdx);
            break;
        case 112:             // Extensions ExFactory Date
            ExExFactory_OnChange(iIdx);
            break;
        case 113:             // Extensions Remarks
            break;
        case 121:             // Commission Customer Page
            break;
        case 122:             // Commission Vendor Page
            break;
        case 134:             // Voyage Destination
            break;
    }   // switch
}

function SetBooleanCell(iIdx, sDt, sChk, iType) {
    var dtRow, dtHdr, imgRow, IsChecked, sHdrVal;
    
    dtRow = GetObjectByID('txt' + sDt + '_' + iIdx, '');
    if (dtRow == null) return;

    IsChecked = GetValueByID('chk' + sChk + '_' + iIdx, 'chk');
    sHdrVal = GetValueByID('txt' + sDt, 'chk');

    if (IsChecked) {
        dtRow.checked = sHdrVal;
    }

    dtRow.disabled = !IsChecked;
    switch (iType) {
        case 22:             // LC Not Required
            LCNotRequired_OnClick(iIdx);
            break;
    }   // switch
}

function SetHelpCell(iIdx, sDt, sChk, iType) {
    var dtRowID, dtRowVal, dtHdr, IsChecked, sHdrID, sHdrVal;
    
    dtRowID = GetObjectByID('hd' + sDt + 'ID_' + iIdx, '');
    dtRowVal = GetObjectByID('txt' + sDt + '_' + iIdx, '');
    if (dtRowID == null || dtRowVal == null) return;

    IsChecked = GetValueByID('chk' + sChk + '_' + iIdx, 'chk');

    sHdrID = GetValueByID('hd' + sDt + 'ID', '');
    sHdrVal = GetValueByID('txt' + sDt, '');

    if (IsChecked && !IsBlank(sHdrID)) {
        dtRowID.value = sHdrID;
        dtRowVal.value = sHdrVal;
    }

    dtRowVal.disabled = !IsChecked;
    SetAttributeByID("img" + sDt + "_" + iIdx, "html", 'visibility', (!IsChecked ? 'hidden' : ''));

    if (dtRowVal.disabled) return;

    switch (iType) {
        case 18:             // Vendor Bank
            break;
        case 28:             // Customer Bank
            break;
        case 32:             // Price Term
            break;
        case 33:             // Payment Term
            break;
        case 34:             // Shipment Term
            break;
        case 131:             // Ship Via
            break;
        case 132:             // Port of Loading
            break;
        case 133:             // Port of Discharge
            Voyage_OnChangePortOfDischarge(iIdx);
            break;
    }   // switch
}
//================================================================//

//=================== Help Repated ===============================//
function OpenBankHelpHeader(sFld, sAssoID) {
    if (IsBlank(sFld) || IsBlank(sAssoID)) return;
    jsOpenHelp("265", "txt" + sFld + "", "hd" + sFld + "ID", "btn" + sFld + "", "AssoID = '" + sAssoID + "' ");
}
function OpenBankHelpRow(sFld, iRow, sAssoID) {
    if (IsBlank(sFld) || IsBlank(sAssoID)) return;

    jsOpenHelp("265", "txt" + sFld + "_" + iRow, "hd" + sFld + "ID_" + iRow, "", "AssoID = '" + sAssoID + "' ");
}

function OpenHelpHeader(sHelpID, sFld) {
    if (IsBlank(sHelpID) || IsBlank(sFld)) return;
    jsOpenHelp(sHelpID, "txt" + sFld + "", "hd" + sFld + "ID", "btn" + sFld + "", "");
}

function OpenHelpRow(sHelpID, sFld, iRow) {
    if (IsBlank(sHelpID) || IsBlank(sFld)) return;
    jsOpenHelp(sHelpID, "txt" + sFld + "_" + iRow, "hd" + sFld + "ID_" + iRow, "", "");
}
//================================================================//

//========= Add Acitivity ========================================//
function SelectActivity() {
    if (!SavePOItemDtl('POItemDtlActivity', 'New Activity')) return;
    jsOpenHelp('228', '', 'hdActivityDetails', 'btnAddActivity_OnSelected');
}

function SelectedAnActivity() {
    var sActID = GetValueByID('hdActivityDetails');
    if (IsBlank(sActID)) return;
    SetValueByID('hdActivityDetails', '', '');
    jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=' + POLogisticDetails_OptionID + '&EntryMode=60&ParamInfo=' + sActID + '&ReturnField=hdActivityDetails&PostActionButton=btnUpAddActivity', 'Add Activity...', 1, false, false, 650, 300);
}
//================================================================//

//========= Generate TnA =========================================//
function SelectTnADates() {
    if (!SavePOItemDtl('POItemDtlTnA', 'Generate TnA')) return;
    SetValueByID('hdSaveTnA','','');
    jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=' + POLogisticDetails_OptionID + '&EntryMode=55&POItemHdrRowID=&ParamInfo=&ReturnField=hdSaveTnA&PostActionButton=btnUpTnA', 'Generate TnA', 1, false, false, 500, 300);
}

//function SaveTnA_OnSelected() {
//    var i, iLength, ichkCount, sStr = '', sFldSep = '!~|', sDateArr, sTnAStartDt, sTnAEndDt, sLatestDelDt;
//    
//    SetValueByID('hdBulkActionParameter', '', '');
//    sDateArr = GetValueByID('hdSaveTnA').split('!~|');
//    if (sDateArr.length < 2) return false;
//    sTnAStartDt = sDateArr[0];
//    sTnAEndDt = sDateArr[1];

//    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
//    if (iLength == 0) return false;

//    for (i = 0; i < iLength; i++) {
//        SetAttributeByID('chkPOItemDtlTnA_' + i, '', 'backgroundColor', '');
//        if (GetValueByID('chkPOItemDtlTnA_' + i, 'chk') && !GetAttributeByID('chkPOItemDtlTnA_' + i, '', 'disabled')) {
//            sLatestDelDt = GetValueByID('hdLatestDelDt_' + i, '');
//            if (compareDateV5(sLatestDelDt, sTnAEndDt, 0) < 0) {
//                SetAttributeByID('chkPOItemDtlTnA_' + i, '', 'backgroundColor', 'red');
//                alert('TnA cannot be generated beyond the latest Delivery date, which is ' + sLatestDelDt);
//                return false;
//            }

//            sStr += ((IsBlank(sStr)) ? '' : '|~!') + GetValueByID('hdPORowID_' + i);
//            sStr += sFldSep + GetValueByID('hdPORef_' + i);
//            sStr += sFldSep + GetValueByID('hdPOItemHdrRowID_' + i);
//            sStr += sFldSep + GetValueByID('hdPOItemHdrItemRef_' + i);
//            sStr += sFldSep + GetValueByID('hdPOItemDtlRowID_' + i);
//            sStr += sFldSep + GetValueByID('hdPOItemDtlItemRef_' + i);
//            sStr += sFldSep + sFldSep + sFldSep + sFldSep;
//        }
//    } //for

//    if (IsBlank(sStr)) {
//        alert('Select Item first for which the TnA is to be generated');
//        return false;
//    }

//    SetValueByID('hdBulkActionParameter', '', sStr);
//    SetAttributeByID('btnUpTnA', '', 'click', '');
//    return true;
//}
//================================================================//

//===================Revise TnA ==================================//
function SelectReviseTnA() {
    if (!CheckIfSelected('POItemDtlReviseTnA')) {
        alert('SELECT Item first from where the Revise TnA needs..');
        return;
    }
    jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=' + POLogisticDetails_OptionID + '&EntryMode=52&POItemHdrRowID=&ParamInfo=' + GetValueByID('hdRevisedTnAEndDt') + '&ReturnField=hdRevisedTnAEndDt&PostActionButton=btnSaveRevisedTnA_OnSelected', 'Revise TnA', 1, false, false, 300, 200);
}

  function SaveRevisedTnA_OnSelected() {
	var i, iLength, iTnaTargetDate, sCompareValue, sRevisedTnAEndDt, sStr = '', sFldSep = '!~|';
    SetValueByID('hdBulkActionParameter', '', '');

    sRevisedTnAEndDt = GetValueByID('hdRevisedTnAEndDt');
    if (IsBlank(sRevisedTnAEndDt)) return false;
 
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    if (iLength == 0) return false;
    
    for (i = 0; i < iLength; i++)
	 {
	    SetAttributeByID('chkPOItemDtlReviseTnA_' + i, '', 'backgroundColor', '');
	    if (GetValueByID('chkPOItemDtlReviseTnA_' + i, 'chk') && !GetAttributeByID('chkPOItemDtlReviseTnA_' + i, '', 'disabled')) {
	        sCompareValue = GetValueByID('hdCurrentEndDt_' + i);
	        if (compareDateV5(sRevisedTnAEndDt, sCompareValue, 0) <= 0) 
            {
                SetAttributeByID('chkPOItemDtlReviseTnA_' + i, '', 'backgroundColor', 'red');
                alert('Revised TnA should be later than the earlier TnA End Date, which is ' + sRevisedTnAEndDt);
                return false;
            }
            
            iTnaTargetDate = ((getInteger(GetValueByID('hdPOTypeID_' + i)) < 50) ? POLogisticDetails_TnaTargetDate_21 : POLogisticDetails_TnaTargetDate_31);
            if (iTnaTargetDate < 2) {
                sCompareValue = GetValueByID('hdTnALatestDelDt_' + i);
                if (compareDateV5(sCompareValue, sRevisedTnAEndDt, 0) < 0) {
                    SetAttributeByID('chkPOItemDtlReviseTnA_' + i, '', 'backgroundColor', 'red');
                    alert('TnA cannot be revised beyond the latest Delivery date, which is ' + sCompareValue);
                    return false;
                }
            }
            else if (iTnaTargetDate == 2) {
                sCompareValue = GetValueByID('hdTnAPOETDDt_' + i);
                if (compareDateV5(sCompareValue, sRevisedTnAEndDt, 0) < 0) {
                    SetAttributeByID('chkPOItemDtlReviseTnA_' + i, '', 'backgroundColor', 'red');
                    alert('TnA cannot be revised beyond the ETD date, which is ' + sCompareValue);
                    return false;
                }
            }

            sStr += ((IsBlank(sStr)) ? '' : '|~!') + GetValueByID('hdPORowID_' + i);
            sStr += sFldSep + GetValueByID('hdPORef_' + i);
            sStr += sFldSep + GetValueByID('hdPOItemHdrRowID_' + i);
            sStr += sFldSep + GetValueByID('hdPOItemHdrItemRef_' + i);
            sStr += sFldSep + GetValueByID('hdPOItemDtlRowID_' + i);
            sStr += sFldSep + GetValueByID('hdPOItemDtlItemRef_' + i);
            sStr += sFldSep + sFldSep + sFldSep + sFldSep;
		}
    } // for

    if (IsBlank(sStr)) {
        alert('SELECT Item first for which the TnA is to be revised');
        return false;
    }

    SetValueByID('hdBulkActionParameter', '', sStr);
    SetAttributeByID('btnUpReviseTnA', '', 'click', '');
    return true;
}
//================================================================//

//=================== Saving =====================================//
function CheckIfSelected(sDt) {
    var i, iLength;
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    for (i = 0; i < iLength; i++) {
        if (GetValueByID('chk' + sDt + '_' + i, 'chk')){
            return true;
            break;
        }
    }
    return false;
}

function SaveDetails() {
    SetValueByID("hdBulkActionParameter", "", "");
    if (getInteger(GetValueByID('hdCheckBoxCount')) < 1) return true;

    switch(POLogisticDetails_POMode)
    {
        case 0:
            return SaveLsticDetails();
        case 1:
            return SaveDateDetails();      
    }
    return true;
}

function SavePOItemDtl(sDt, sName) {
    if(POLogisticDetails_POMode != 10) return false;

    SetValueByID('hdBulkActionParameter', '', '');
    var i, iLength, sStartDate, sEndDate, sStr = '', sFldSep = '!~|', sSep = String.fromCharCode(7);
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    if (iLength < 1) return false;

    for (i = 0; i < iLength; i++) {
        if (!GetValueByID('chk' + sDt + '_' + i, 'chk')) continue;

        sStr += ((IsBlank(sStr)) ? '' : '|~!') + GetValueByID('hdPORowID_' + i);
        sStr += sFldSep + GetValueByID('hdPORef_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemHdrRowID_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemHdrItemRef_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemDtlRowID_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemDtlItemRef_' + i);
        sStr += sFldSep + GetValueByID('hdPOMRTeam_' + i);
        sStr += sFldSep + GetValueByID('hdPOTypeID_' + i);
        sStr += sFldSep + sFldSep;

        sDate = GetValueByID('hdTnAGenerate_POEntryDt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_POReceiptDt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_BuyerPODt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_SystemDt_' + i)
            + sSep + sSep + sSep + sSep + sSep + sSep;

        sDate += sSep + GetValueByID('hdTnAGenerate_21_DeliveryDt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_22_ConfirmDelDt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_23_ShipTargetDt_' + i)
            + sSep + GetValueByID('hdTnAGenerate_25_ETD_' + i)
            + sSep + GetValueByID('hdTnAGenerate_23_ExFactoryDt_' + i)
            + sSep + sSep + sSep + sSep + sSep + sSep;

        sStr += sFldSep + sDate;
        sStr += sFldSep + GetValueByID('hdTnALatestDelDt_' + i);
        sStr += sFldSep + GetValueByID('hdTnAPOETDDt_' + i);
    } // for

    if (IsBlank(sStr)) {
        alert('SELECT Item first from where the ' + sName + ' needs to be updated..');
        return false;
    }
    SetValueByID('hdBulkActionParameter', '', sStr);
    SetAttributeByID('btnBulkUpdate', '', 'click', '');
    return true;
}

function SaveDateDetails() {
    var i, iLength, iExCount, sStr = '', sFldSep = '!~|';
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    iExCount = 0;
    for (i = 0; i < iLength; i++) {
        if ((!GetValueByID('chkDeliveryDates_' + i, 'chk')) && (!GetValueByID('chkExtensions_' + i, 'chk')) && (!GetValueByID('chkCommission_' + i, 'chk')) && (!GetValueByID('chkVoyage_' + i, 'chk')) && (!GetValueByID('chkItemHeader_' + i, 'chk'))) continue;
        sStr += ((IsBlank(sStr)) ? '' : '|~!') + GetValueByID('hdPORowID_' + i);
        sStr += sFldSep + GetValueByID('hdPORef_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemHdrRowID_' + i);
        sStr += sFldSep + GetValueByID('hdPOItemHdrItemRef_' + i);
        sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;

        // Delivery Dates - 10
        sStr += sFldSep + GetValueByID('chkDeliveryDates_' + i, 'nchk');
        sStr += sFldSep + GetValueByID('txtDeliveryDt_' + i);
        sStr += sFldSep + GetValueByID('txtConfirmDelDt_' + i);
        sStr += sFldSep + GetValueByID('txtShipTargetDt_' + i);
        sStr += sFldSep + GetValueByID('txtExFactory_' + i);
        sStr += sFldSep + GetValueByID('txtMaxTnAEndDt_' + i);
        sStr += sFldSep + GetValueByID('txtETDDate_' + i);
        sStr += sFldSep + GetValueByID('txtInDCDate_' + i);
        sStr += sFldSep + GetValueByID('txtInStoreDate_' + i);
        sStr += sFldSep;

        // Extensions - 20
        if (GetValueByID('chkExtensions_' + i, 'chk')){
            if ((IsBlank(GetValueByID('txtExtendedDt_' + i, '')) && IsBlank(GetValueByID('txtExExFactoryDt_' + i, ''))) || IsBlank(GetValueByID('txtExReason_' + i, ''))) {
                SetAttributeByID('txtExtendedDt_' + i, '', 'select', '');
                alert('Either Extended Date, Ex-factory Date or Reason is blank.');
                return false;
            }

            if (IsBlank(GetValueByID('txtExtendedDt_' + i, ''))) {
                SetValueByID('txtExtendedDt_' + i, '', GetValueByID('hdLatestDelDt_' + i));
                SetValueByID('hdExtendedDt_' + i, '', GetValueByID('txtExtendedDt_' + i));
                if(!ExtendedDt_OnChange(i)){
                    SetAttributeByID('txtExtendedDt_' + i, '', 'select', '');
                    alert('Extended Date has some deviations.Please review.');
                    return false;
                }
            }

            if (IsBlank(GetValueByID('txtExExFactoryDt_' + i, ''))) {
                SetValueByID('txtExExFactoryDt_' + i, '', GetValueByID('txtExtendedDt_' + i));
                SetValueByID('hdExExFactoryDt_' + i, '', GetValueByID('txtExExFactoryDt_' + i));
                if (!ExExFactory_OnChange(i)) {
                    SetAttributeByID('txtExExFactoryDt_' + i, '', 'select', '');
                    alert('Ex-factory Date has some deviations.Please review.');
                    return false;
                }
            }

            if (compareDateV5(GetValueByID('txtExtendedDt_' + i, ''), GetValueByID('hdLatestDelDt_' + i), 0) <= 0 && compareDateV5(GetValueByID('txtExExFactoryDt_' + i, ''), GetValueByID('txtExFactory_' + i), 0) <= 0) {
                alert('Please extend atleast one of the dates, either delivery date or ex-factory date.');
                SetAttributeByID('txtExtendedDt_' + i, '', 'select', '');
                return false;
            }
        }
             
        sStr += sFldSep + GetValueByID('chkExtensions_' + i, 'nchk');
        sStr += sFldSep + GetValueByID('txtExtendedDt_' + i, '');
        sStr += sFldSep + GetValueByID('txtExExFactoryDt_' + i, '');
        sStr += sFldSep + GetValueByID('txtExReason_' + i, '');
        sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;

        // Commission - 30
        sStr += sFldSep + GetValueByID('chkCommission_' + i, 'nchk');
        sStr += sFldSep + GetValueByID('txtCommissionCustomerPage_' + i);
        sStr += sFldSep + GetValueByID('txtCommissionVendorPage_' + i);
        sStr += sFldSep + GetValueByID('hdCboCAmtType_' + i);
        sStr += sFldSep + GetValueByID('hdCboVAmtType_' + i);
        sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;

        // Voyage - 40
        sStr += sFldSep + GetValueByID('chkVoyage_' + i, 'nchk');
        sStr += sFldSep + GetValueByID('hdShipViaID_' + i);
        sStr += sFldSep + GetValueByID('hdPortOfLoadID_' + i);
        sStr += sFldSep + GetValueByID('hdPortOfDischargeID_' + i);
        sStr += sFldSep + GetValueByID('txtDestination_' + i);
        sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;

        // Item Header - 50
        sStr += sFldSep + GetValueByID('chkItemHeader_' + i, 'nchk');
        sStr += sFldSep + GetValueByID('cboItemRepeat_' + i,'vcbo');
        sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;

    } // for
    if (IsBlank(sStr)) {
        alert('Does not select any Delivery Dates, Extensions, Commission, Voyage or Item Header.');
        return false;
    }
    SetValueByID('hdBulkActionParameter', '', sStr);
    SetAttributeByID('btnBulkUpdate', '', 'click', '');
    return true;
}

function SaveLsticDetails() {
    var i, iLength, sStr = '', sFldSep = '!~|';
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    for (i = 0; i < iLength; i++) {
        if (GetValueByID('chkLCDetails_' + i, 'chk') || GetValueByID('chkPIDetails_' + i, 'chk') || GetValueByID('chkPOVerifiedON_' + i, 'chk') || GetValueByID('chkTermDetails_' + i, 'chk')) {
            sStr += ((IsBlank(sStr)) ? '' : '|~!') + GetValueByID('hdPORowID_' + i);
            sStr += sFldSep + GetValueByID('hdPORef_' + i);
            sStr += sFldSep + GetValueByID('hdPOTypeID_' + i) + sFldSep + sFldSep;

            
            // PO Verified ON - 5
            sStr += sFldSep + GetValueByID('txtPOVerifiedON_' + i);
            sStr += sFldSep + GetValueByID('hdCustomer_' + i);
            sStr += sFldSep + GetValueByID('hdVendor_' + i);
            sStr += sFldSep + sFldSep;

            // PI Details - 10
            sStr += sFldSep + GetValueByID('txtPIReceivedON_' + i);
            sStr += sFldSep + GetValueByID('txtPIDate_' + i);
            sStr += sFldSep + GetValueByID('txtPINo_' + i);
            sStr += sFldSep + GetValueByID('txtPIModifiedON_' + i);
            sStr += sFldSep + GetValueByID('txtPISentON_' + i);
            sStr += sFldSep + GetValueByID('hdPIVendorBankID_' + i);
            sStr += sFldSep + GetValueByID('hdPIHdrID_' + i);
            sStr += sFldSep + GetValueByID('hdPINo2_' + i);
            sStr += sFldSep + sFldSep;

            // LC Details - 20
            sStr += sFldSep + GetValueByID('txtLCNotRequired_' + i, 'nchk');
            sStr += sFldSep + GetValueByID('txtLCExpectedON_' + i);
            sStr += sFldSep + GetValueByID('txtLCReceivedON_' + i);
            sStr += sFldSep + GetValueByID('txtLCNo_' + i);
            sStr += sFldSep + GetValueByID('txtLCDate_' + i);
            sStr += sFldSep + GetValueByID('txtLCExpiryON_' + i);
            sStr += sFldSep + GetValueByID('hdLCCustomerBankID_' + i);
            sStr += sFldSep + sFldSep + sFldSep;

            // Term Details - 30
            sStr += sFldSep + GetValueByID('hdTermPriceID_' + i);
            sStr += sFldSep + GetValueByID('hdTermPaymentID_' + i);
            sStr += sFldSep + GetValueByID('hdTermShipmentID_' + i);
            sStr += sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep + sFldSep;
        }
    }  // for

    if (IsBlank(sStr)) {
        alert('Does not select any PO Verified ON, PI Details, LC Details or Term Details.');
        return false;
    }
    SetValueByID("hdBulkActionParameter", "", sStr);
    SetAttributeByID('btnBulkUpdate', '', 'click', '');
    return true;
}

function ResetCommissionType(cbo, forAll, txt) {
    var i, iLength;
    iLength = getInteger(GetValueByID('hdCheckBoxCount'));
    if (GetValueByID(cbo, 'vcbo') == '0' && !IsBlank(GetValueByID(txt,'')))
        checkPercentage(GetObjectByID(txt,''));

    if (forAll) {
        for (i = 0; i < iLength; i++) {
            if (GetValueByID('chkCommission_' + i, 'chk') && GetValueByID(cbo, 'vcbo') !='') {
                SetValueByID(cbo + '_' + i, 'cboidx', getNumeric(GetValueByID(cbo, 'cboidx')) - 1);
                SetValueByID('hd' + cbo + '_' + i, '', GetValueByID(cbo, 'vcbo'));
                if (GetValueByID(cbo, 'vcbo') == '0' )
                    checkPercentage(GetObjectByID(txt + '_' + i, ''));
            }
        }
    }
    else {
        SetValueByID('hd' + cbo, '', GetValueByID(cbo, 'vcbo'));
    }
}

function SetCommType(cbo, txt) {
    SetValueByID('hd' + cbo, '', GetValueByID(cbo, 'vcbo'));
    if(GetValueByID(cbo, 'vcbo') =='0')
        checkPercentage(GetObjectByID(txt, ''));
}

function validateCommission(iIdx, cbo, txt) {
    if(GetValueByID(cbo + iIdx,'vcbo') == '0' || GetValueByID(cbo + iIdx,'vcbo') == '')
        checkPercentage(txt);
}
//================================================================//
