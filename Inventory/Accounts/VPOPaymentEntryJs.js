function OnChkSelect(obj, ID) {
    var iFlag = 0;
    if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) { iFlag = 1; SetValueByID('chkAdjuctTotalAmt', '', '1'); } else { SetValueByID('chkAdjuctTotalAmt', '', '0'); }
    var TA = GetObjectByID('txtActualPaidAmt_' + ID);
    var BalanceAmt = getNumeric(GetValueByID('hdInvoiceBalanceToPaid_' + ID));
    if (obj.checked) {

        if (BalanceAmt > 0) { SetValueByID('txtActualPaidAmt_' + ID, '', BalanceAmt); }
        else { SetValueByID('txtActualPaidAmt_' + ID, '', '0'); }
        if (iFlag > 0) { TA.readOnly = true; } else { TA.readOnly = false; }
    }
    else {
        SetValueByID('txtActualPaidAmt_' + ID, '', 0);
        TA.readOnly = true;
    }

    var GetTotal = GetTotalValue();
    SetValueByID('txtBalancedAmt', '', GetTotal);
//    SetTotalValue();
}

function ChkAllList(obj) {
    var iFlag = 0;
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) { SetValueByID('chkAdjuctTotalAmt', '', '1'); iFlag = 1; } else { SetValueByID('chkAdjuctTotalAmt', '', '0'); }
    for (var R = 0; R < MaxLength; R++) {
        var TA = GetObjectByID('txtActualPaidAmt_' + R);
        if (obj.checked) {
            SetValueByID('chkInvoice_' + R, 'nchk', 1);
            var BalanceAmt = getNumeric(GetValueByID('hdInvoiceBalanceToPaid_' + R));
            SetValueByID('txtActualPaidAmt_' + R, '', BalanceAmt);
            if (iFlag > 0) { TA.readOnly = true; } else { TA.readOnly = false; }
        }
        else {
            SetValueByID('chkInvoice_' + R, 'nchk', 0);
            SetValueByID('txtActualPaidAmt_' + R, '', '');
            TA.readOnly = true;
        }
       
    }
    var GetTotal = GetTotalValue();
    SetValueByID('txtBalancedAmt', '', GetTotal);
   // SetTotalValue();
}


function GetTotalValue() {
    var Amt = 0, TValue = 0;
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            Amt += getNumeric(GetValueByID('txtActualPaidAmt_' + R));
        }
    }
    return Amt;
}


function CalculateTotalAdjustAmt() {
    var Amt = 0, TValue = 0, iFlag = 0;
    if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) { iFlag = 1; SetValueByID('chkAdjuctTotalAmt', '', '1'); } else { SetValueByID('chkAdjuctTotalAmt', '', '0'); }

    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            var BalanceAmt = getNumeric(GetValueByID('hdInvoiceBalanceToPaid_' + R));
            SetValueByID('txtActualPaidAmt_' + R, '', BalanceAmt);
            Amt += getNumeric(GetValueByID('txtActualPaidAmt_' + R));

            var TA = GetObjectByID('txtActualPaidAmt_' + R);
            if (iFlag > 0) {
                TA.readOnly = true;
            } else { TA.readOnly = false; }
        }
      
    }
    SetValueByID('txtBalancedAmt', '', Amt);
    //SetTotalValue();
}


function ValidPayment(ID) {
    var BalanceAmt = getNumeric(GetValueByID('hdInvoiceBalanceToPaid_' + ID));
    var CNAMT = getNumeric(GetValueByID('txtActualPaidAmt_' + ID));
    if (CNAMT > BalanceAmt) {
        SetValueByID('txtActualPaidAmt_' + ID, '', BalanceAmt);
        alert('Please enter amount less than or equal to balance amount!');
        return false;
    }
    var GetTotal = GetTotalValue();
    SetValueByID('txtBalancedAmt', '', GetTotal);
   // SetTotalValue();
    return true;
}