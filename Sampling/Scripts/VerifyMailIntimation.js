
function ShowEmailBox() {
    var sSaveStr = '', sVal, sVal1;
    if (AjaxObj == null) return;
    jsC1Window_ShowWithOutUrl('C1Window1', '', 'Send Verification Mail To Buyer and Vender...', 0, false, false, 680, 250);
}

function SendSampleVerifyMail() {
    var sSaveStr = '', sVal, sVal1,sMailerData='',R=0;
    if (AjaxObj == null) return;

    if (GetValueByID('chk_VenMailID', 'chk')) {
        R = 1;
        if (IsBlank(GetValueByID('Txt_VenMail', ''))) { alert('Vendor emailid is not exists in the system!'); return; }
        sMailerData += '0';
        sMailerData += '|' + GetValueByID('hdVenID', '');
        sMailerData += '|' + GetValueByID('hdVenDS', '');
        sMailerData += '|' + GetValueByID('Txt_VenMail', '');
    }
    if (GetValueByID('chk_BuyerMailID', 'chk')) {
        if (!IsBlank(sMailerData)) { sMailerData += "~"; }
        if (IsBlank(GetValueByID('Txt_BuyerMail', ''))) { alert('Buyer emailid is not exists in the system!'); return; }
        sMailerData += '1';
        sMailerData += '|' + GetValueByID('hdBuyerID', '');
        sMailerData += '|' + GetValueByID('hdBuyerDS', '');
        sMailerData += '|' + GetValueByID('Txt_BuyerMail', '');
        R = 1;
    }
    if (R < 1) {alert('Please select any emailid!.');  return;}
    sVal = AjaxObj.SendMail(sMailerData, GetValueByID('hdHDRID', '')).value;
    sVal1 = sVal.split('!');
    SetValueByID('dvSuccessMsg', 'html', "<span style = 'padding:6px; color:" + (sVal1[1] == 1 ? "Green" : "Red;float:left;") + ";'>" + sVal1[0] + "</span>");
    if (sVal1[1] == 1) {
        SetAttributeByID('btnSendMail', '', 'display', 'none');
    }
    return;
}