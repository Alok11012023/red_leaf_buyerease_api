//======================================= TnA Calendar ============================================================
//--------------------------------------- Check Start Target Date -------------------------------------------------

function CheckStartTargetDate(jTxtStartTarget, jHdStartTarget, jTxtTarget, jIdx, jCalledFrom, jBlnTarget,sDBTable , sDBFieldName, sPRowId, iMust) {
    var sDateVal, sDateObj, sDeliveryTargetLimit = '', bVal = false;
    var objStartTarget, objHdStartTarget, objTarget;

    objStartTarget = GetValueObj(jTxtStartTarget);
    objHdStartTarget = GetValueObj(jHdStartTarget);

    objTarget = GetValueObj(jTxtTarget);

    if (objStartTarget == null || jBlnTarget == 0) return true;

    // --- Initialize Variables from HTC ----------------------------------------
    sDateVal = objStartTarget.value;
    if (jCalledFrom > 0 && GetValue(jHdStartTarget, jIdx) == sDateVal) return true;
    // --------------------------------------------------------------------------

    // --- Check Target Date Against Cap ----------------------------------------
    sDateVal = objStartTarget.value;
    sDeliveryTargetLimit = objTarget.value;
    if (!IsBlank(sDateVal) && !IsBlank(sDeliveryTargetLimit) && compareDate(sDateVal, sDeliveryTargetLimit, 0) > 0) {
        alert('Cannot Target to Start Activity beyond ' + sDeliveryTargetLimit);
        sDateVal = '';
    }
    // --------------------------------------------------------------------------

    // --- Check Target Date is Not Blank ---------------------------------------
//    if (IsBlank(sDateVal)) {
//        sDateVal = GetValue(jHdStartTarget, jIdx);
//        objStartTarget.value = sDateVal;
//        if (jCalledFrom > 0) return true;
//        else return false;
//    }
    //SetValueIndex(jHdStartTarget, jIdx, sDateVal);
    // --------------------------------------------------------------------------

    // --- Check Target Date is Valid Date --------------------------------------

    ValidateDateFieldAndSave(objStartTarget, 0, jHdStartTarget, jIdx, sDBTable, sDBFieldName, sPRowId, iMust);

    // --------------------------------------------------------------------------
    // ******* Target Date has changed and It is Valid **********

    // --- Force Reason for change ----------------------------------------------
    //               bVal = CheckIfTargetChanged(jIdx);
    //               ForceReasonIfTargetChanged(jIdx, bVal);
    // --------------------------------------------------------------------------

    // --- Check for Holiday ----------------------------------------------------
    //                var sHoliday = TnACalendar.CheckIfHoliday(sDateVal, -1).value;
    //                sDateObj = GetJSObject(document.all.tdStartTargetHoliday, jIdx-1);
    //            	if(sDateObj != null) sDateObj.innerHTML = sHoliday;
    //                sDateObj = GetJSObject(document.all.trStartTargetHoliday, jIdx-1);
    //            	if(sDateObj != null) sDateObj.style.display = (IsBlank(sHoliday) ? "none" : "");
    // --------------------------------------------------------------------------

    return true;
}
//-----------------------------------------------------------------------------------------------------------------

function CheckIfTargetChanged(jIdx) {
//    //                <%
//    //                    If Not blnMaintainTargetRevisionLog Then Response.Write("return false;" & vbNewLine)
//    //                %>
//    var siDateVal, siDateVal2, siDateObj, biVal, siActivityType;
//    siActivityType = getNumeric(GetJSValue(document.Form1.hdActivityType, jIdx - 1));

//    // --- Check if Target is Revised -------------------------------------------
//    siDateVal = GetJSValue(document.Form1.txtTarget, jIdx - 1);
//    siDateVal2 = GetJSValue(document.Form1.hdOriginalEstimatedDt, jIdx - 1);

//    biVal = !IsBlank(siDateVal2) && allTrim(siDateVal) != allTrim(siDateVal2);
//    // --------------------------------------------------------------------------

//    // --- Check if Start Target is Revised -------------------------------------
//    if (!biVal && '23'.indexOf(siActivityType) >= 0) {
//        siDateVal = GetJSValue(document.Form1.txtStartTarget, jIdx - 1);
//        siDateVal2 = GetJSValue(document.Form1.hdOriginalStartEstimatedDt, jIdx - 1);

//        biVal = !IsBlank(siDateVal2) && allTrim(siDateVal) != allTrim(siDateVal2);
//    }
//    // --------------------------------------------------------------------------
//    return biVal;
}

//function ForceReasonIfTargetChanged(jIdx, bVal) {

//    // --- Force Reason for change ----------------------------------------------
//    var siDateObj = GetJSObject(document.all.trEstimatedDtRevisionRemarks, jIdx - 1);
//    if (siDateObj != null) {
//        siDateObj.style.display = (bVal ? "" : "none");
//        // if(bVal) siDateObj.focus();
//    }
//    // --------------------------------------------------------------------------
//}

function CheckTargetDate(jTxtTarget, jHdTarget, sDeliveryTargetCaption, sDeliveryTargetLimit, jIdx, jCalledFrom, jBlnTarget, sDBTable, sDBFieldName, sPRowId, iMust) {
    var sDateVal, sDateObj,  bVal = false;
    var objTxtTarget, valTxtTarget, objHdTarget;

    objTxtTarget = GetValueObj(jTxtTarget);
    valTxtTarget = objTxtTarget.value;

    objHdTarget = GetValueObj(jHdTarget);

    if (objTxtTarget == null || jBlnTarget == 0) return true;

    // --- Initialize Variables from HTC ----------------------------------------
    sDateVal = valTxtTarget;
    if (jCalledFrom > 0 && GetValue(jHdTarget, jIdx) == sDateVal) return true;
    // --------------------------------------------------------------------------
  
    // --- Check Target Date Against Cap ----------------------------------------
    sDateVal = valTxtTarget;
    if (!IsBlank(sDateVal) && !IsBlank(sDeliveryTargetLimit) && compareDate(sDateVal, sDeliveryTargetLimit, 0) > 0) {

        alert('Cannot Target Activity beyond ' + sDeliveryTargetCaption);
        sDateVal = ''; // SetJSValue(document.Form1.txtTarget, jIdx-1, sDateVal);
    }
    // --------------------------------------------------------------------------

    // --- Check Target Date is Not Blank ---------------------------------------

//    if (IsBlank(sDateVal)) {
//        sDateVal = GetValue(jHdTarget, jIdx);
//        objTxtTarget.value = sDateVal;
//        if (jCalledFrom > 0) return true;
//        else return false;
//    }
    //SetJSValue(document.Form1.hdTarget, jIdx - 1, sDateVal);
    // --------------------------------------------------------------------------

    // --- Check Target Date is Valid Date --------------------------------------

    ValidateDateFieldAndSave(objTxtTarget, 0, jHdTarget, jIdx, sDBTable, sDBFieldName, sPRowId, iMust);
    
    // --------------------------------------------------------------------------

    // ******* Target Date has changed and It is Valid **********

    // --- Force Reason for change ----------------------------------------------
    //               bVal = CheckIfTargetChanged(jIdx);
    //               ForceReasonIfTargetChanged(jIdx, bVal);
    // --------------------------------------------------------------------------

    // --- Check for Holiday ----------------------------------------------------
    //                var sHoliday = TnACalendar.CheckIfHoliday(sDateVal, -1).value;
    //                sDateObj = GetJSObject(document.all.tdTargetHoliday, jIdx-1);
    //            	if(sDateObj != null) sDateObj.innerHTML = sHoliday;
    //                sDateObj = GetJSObject(document.all.trTargetHoliday, jIdx-1);
    //            	if(sDateObj != null) sDateObj.style.display = (IsBlank(sHoliday) ? "none" : "");
    // --------------------------------------------------------------------------

    return true;
}


function CheckStartActualDate(jTxtStartActual, jHdStartActual, jTxtActual, jIdx, jRepId, jCalledFrom, jBlnActual, sDBTable, sDBFieldName, sPRowId, iMust) {

    var objTxtStartActual, valTxtStartActual, objTxtActual, valTxtActual;

    if ("__217__217PO__016__".indexOf("_" + jRepId + "_") < 1)  return false;

    objTxtStartActual = GetValueObj(jTxtStartActual);
    valTxtStartActual = objTxtStartActual.value;

    objTxtActual = GetValueObj(jTxtActual);
    valTxtActual = objTxtActual.value;

    if (objTxtStartActual == null || jBlnActual == 0) return true;

    if ("__217__217PO__".indexOf("_" + jRepId + "_") > 0) {
        if (objTxtStartActual.style.visibility == 'hidden') return true;

        //checkDate(document.Form1.txtStartActual, 0, 1);
        if (!IsBlank(valTxtActual)) {
            if (compareDate(valTxtStartActual, valTxtActual, 0) > 0) {
                if (jCalledFrom == 0) alert('Cannot Target Activity beyond ' + valTxtActual);
                objTxtStartActual.value = valTxtActual;
                objTxtStartActual.focus();
                return false;
            }
        }
    }
    ValidateDateFieldAndSave(objTxtStartActual, 0, jHdStartActual, jIdx, sDBTable, sDBFieldName, sPRowId, iMust);
    return true;
}

function CheckActualDate(jTxtActual, jHdTxtActual, jIdx, jCalledFrom, sDBTable, sDBFieldName, sPRowId, iMust) {
    
    var objTxtActual, valTxtActual;

    objTxtActual = GetValueObj(jTxtActual);
    valTxtActual = objTxtActual.value;

    if (objTxtActual == null) return true;

    ValidateDateFieldAndSave(objTxtActual, 0, jHdTxtActual, jIdx, sDBTable, sDBFieldName, sPRowId, iMust);
//        document.Form1.chkActual.checked = !IsBlank(document.Form1.txtActual.value);
    
    return true;
}

function CheckPlanDate(jTxtPlanDate, jHdPlanDate, jIdx, jBlnTarget, sDBTable, sDBFieldName, sPRowId, iMust) {
    var sDateVal, sDateObj, bVal = false;

    var objTxtPlanDate, valTxtPlanDate;

    objTxtPlanDate = GetValueObj(jTxtPlanDate);
    valTxtPlanDate = objTxtPlanDate.value;

    if (objTxtPlanDate == null || jBlnTarget == 0 ) return true;

    // --- Check Plan Date is Valid Date ----------------------------------------
    ValidateDateFieldAndSave(objTxtPlanDate, 0, jHdPlanDate, jIdx, sDBTable, sDBFieldName, sPRowId, iMust);
    // --------------------------------------------------------------------------

   
    // --- Check for Holiday ----------------------------------------------------
//    var sHoliday = TnACalendar.CheckIfHoliday(sDateVal, -1).value;
//    sDateObj = GetJSObject(document.all.spnPlanDateHoliday, jIdx - 1);
//    if (sDateObj != null) sDateObj.innerHTML = sHoliday;
    // --------------------------------------------------------------------------

    return true;
}
//=================================================================================================================
function ValidateDateFieldAndSave(oText, format, sHd, iHDIdx, sDBTable, sDBFieldName, sPRowId, iMust) {
    if (oText == null) return true;
    var sEarlierValue = '', sVal = '', oHD = null, sTranType = '', flagSave = 0;
    var oHD = GetValueObj(sHd);

    if (!IsBlank(sHd)) {
        oHD = eval('document.all.' + sHd + ''); //document.getElementById(sObj);
        if (oHD != null && oHD[iHDIdx] != null) oHD = oHD[iHDIdx];
    }

    if (oHD != null) sEarlierValue = oHD.value;

    sVal = oText.value;

    if (!IsBlank(oText.value)) {
        if (format < 1)
            oText.value = getDate(oText.value);
        else checkDateV5(oText, format, 0);

        if (IsBlank(oText.value)) oText.value = sEarlierValue;
    }


    if (iMust > 0 && IsBlank(oText.value)) { //Mandatory
        oText.value = GetSystemDateV5(format);
    }

    if (oText.value != sEarlierValue)
        flagSave = AjaxObj.SaveDates(oText.value, sDBTable, sDBFieldName, sPRowId).value;

    if (oHD != null) {
        oHD.value = oText.value;
       if(flagSave==0) oText.value = sEarlierValue;
    }

    return true;

}
// ------------------------------------------------------------------------------------