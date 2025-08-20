var VPOType_ID = "";
var VPOTypeTable;
var VPO_TRIndex = 0;
var SectionTbl = "TaxesCalculation";
var PaymentModeArray;
var PaymentModeArrayStr="";

function SetVPOCalculationVar(VPOTypeID, sTaxSectionName, sPaymentModeArray, sPaymentModeArrayStr) {
    VPOType_ID = VPOTypeID;
    SectionTbl = sTaxSectionName;
    PaymentModeArray = sPaymentModeArray;
    PaymentModeArrayStr = sPaymentModeArrayStr;
    FillComboStringByID('cboPaymentMode', sPaymentModeArray, 'hdPaymentModeID', '-Select Payment Mode-');
    if (VPOTypeID == "01") {
        CalculateGoodsValue();
    }
    else if (VPOTypeID == "11") {
        CalculateGoodsValue_11();
        CommonCalculation(SectionTbl);
        
     }
    else if (VPOTypeID == "31") {
        CalculateGoodsValue_31();
        CommonCalculation(SectionTbl);
    }

}



function MRPTotalQty_11(IRowNo) {
   
    var TQty = 0;
    var VPO_MRPTBL = GetObjectByID('TBL_MRPREF_' + IRowNo);
    if (VPO_MRPTBL == null) { return TQty; }
    var VPO_MRPTBL_Index = VPO_MRPTBL.rows.length;
    if (VPO_MRPTBL_Index < 1) { return TQty; }
    for (var mrp = 0; mrp < VPO_MRPTBL_Index; mrp++) {
        var hdMRPQty = getNumeric(GetValueByID('hdMRP_MRPQty_' + IRowNo + "_" + mrp));
        TQty += hdMRPQty;
    }
 
    return TQty;
}



//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation Start:::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation Start:::::::::::::::::::::::::::::::::::::::::::::://
function CalculateGoodsValue() {
    var TValueAmt = 0, hdOrderQty = 0, hdMatPrice=0,TAmt=0;
    VPOTypeTable = GetObjectByID('VPOTable_Tbl_' + VPOType_ID);
    if (VPOTypeTable == null) {return false; }
    VPO_TRIndex = VPOTypeTable.rows.length;

    for (var m = 1; m < VPO_TRIndex; m++) {

        if (getInteger(GetValueByID('chkMat_Chk_' + m, 'nchk')) > 0) {
            hdOrderQty = getNumeric(GetValueByID('hdMatOQty_' + m));
            hdMatPrice = getNumeric(GetValueByID('hdMatPrice_' + m));

            SetValueByID('hdMatPrice_' + m, '', roundfloat(hdMatPrice, 4));

            TAmt = getNumeric(hdOrderQty) * getNumeric(hdMatPrice);
            TAmt = roundfloat(TAmt, 2);

            SetValueByID('hdMatTotalAmt_' + m, '', TAmt);
            TValueAmt += getNumeric(TAmt);
        }
    }
    TValueAmt = roundfloat(TValueAmt, 2);
    SetValueByID('txtVPOValue', '', roundfloat(TValueAmt,2));
    CommonCalculation(SectionTbl);
}
function CommonCalculation(sSectionName) {
    
    var TotalAmt = 0, TotalTax = 0, TaxCalculate = 0, AdvanceAmt = 0, DueAmt = 0,TotalWithTax=0;
    var TblObj = GetObjectByID('TBL_' + sSectionName);
    TotalAmt = getNumeric(GetValueByID('txtVPOValue'));
    AdvanceAmt = getNumeric(GetValueByID('txtAPayment'));

    if (TblObj == null) { return false; }
    var Tr_Index = TblObj.rows.length
    for (var S = 0; S < Tr_Index; S++) {
        var SecCalType = getInteger(GetValueByID('hdSecRuleType_' + sSectionName + '_' + S));
        var SecCalFormula = getNumeric(GetValueByID('SecFormula_' + sSectionName + '_' + S));
        var SecCalValue = getNumeric(GetValueByID('SecValue_' + sSectionName + '_' + S));
        if (getInteger(GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk')) > 0) {
            if (SecCalType < 1) {
                TaxCalculate = TotalAmt * SecCalFormula / 100;

                SetValueByID('SecValue_' + sSectionName + '_' + S, '', roundfloat(TaxCalculate,2));
                TotalTax += getNumeric(TaxCalculate);
            }
            else {
                SetValueByID('SecValue_' + sSectionName + '_' + S, '', roundfloat(SecCalValue, 2));
                TotalTax += getNumeric(SecCalValue);
            } 
        }
    }

    if (getInteger(GetValueByID('ChkAPayment', 'nchk')) < 1) {
        AdvanceAmt = 0;
    }
    TotalTax=roundfloat(TotalTax, 2)
    TotalWithTax = getNumeric(TotalTax) + getNumeric(TotalAmt);
    TotalWithTax = roundfloat(TotalWithTax, 2);
    SetValueByID('txtVPOTotalTax', '', TotalTax);
    SetValueByID('txtValueTotalAmount', '', TotalWithTax);
    DueAmt = getNumeric(TotalWithTax) - getNumeric(AdvanceAmt);
    SetValueByID('txtVPOAdvance', '', roundfloat(AdvanceAmt,2));
    SetValueByID('txtVPODueAmt', '', roundfloat(DueAmt,2));
}


function AdvancePaymentCalculation() {
    var DueAmt = 0;
    var TotalAmt = getNumeric(GetValueByID('txtValueTotalAmount'));
    var AdvanceAmt = getNumeric(GetValueByID('txtAPayment'));
   
    if (getInteger(GetValueByID('ChkAPayment', 'nchk')) > 0) {
        DueAmt = getNumeric(getNumeric(TotalAmt)) - getNumeric(AdvanceAmt);
        SetValueByID('txtVPOAdvance', '', AdvanceAmt);
        SetValueByID('txtVPODueAmt', '', DueAmt);
        SetValueByID('ChkAPayment', '', 1);
        
    }
    else {
      
        SetValueByID('txtVPOAdvance', '', 0);
        SetValueByID('txtVPODueAmt', '', TotalAmt);
        SetValueByID('ChkAPayment', '', 0);
    }
}

function Section_HelpSelected(sSectionName) {
    var objRow, Tr_Index, sGet_ID, sGet_Txt, ArrMain, ArrSub, Sec_ColList, Sec_Heading;
    sGet_Txt = GetValueByID('hdTxt_' + sSectionName);
    sGet_ID = GetValueByID('hdID_' + sSectionName);

    var TblObj = GetObjectByID('TBL_' + sSectionName);
    if (TblObj == null) { return false; }
    Tr_Index = TblObj.rows.length;
    ArrMain = sGet_ID.split('|');

    if (ArrMain.length < 4) {
        return false;
    }


    Sec_Heading = 1;
    Sec_ColList = 5;
    for (var d = 0; d < Tr_Index; d++) {
        if (GetValueByID('hdSecID_' + sSectionName + '_' + d) == ArrMain[0]) {
            SetValueByID('chkIn_' + sSectionName + '_' + d, 'chk', true);
            Section_SetIndex(sSectionName, d);
            return false;
        }
    }

    Section_Add(sSectionName, Sec_ColList, Sec_Heading, 0, 1, '', ArrMain[0], ArrMain[1], ArrMain[2], ArrMain[3], ArrMain[3]);

}
function Section_SetIndex(sSectionName, iNewIndex) {

    var TblObj = GetObjectByID('TBL_' + sSectionName);

    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    if (iNewIndex >= Tr_index) return;
    if (iNewIndex == Tr_index) return;

    jsTableSelectRow(TblObj, iNewIndex, 1);

}

function Section_Add(sSectionName, Sec_ColList, Sec_Heading, Sec_Mode, Sec_Included, Sec_RowID, Sec_ID, Sec_Name, Sec_RuleType, Sec_RuleValue, Sec_CalculateValue) {
    var Tr_Index, TblObj, Sec_Row, Sec_ObjCell, Sec_HTML = '', sAlign, iWidth;
    var TblObj = GetObjectByID('TBL_' + sSectionName);

    if (TblObj == null) { return false; }
    Tr_Index = TblObj.rows.length
    Sec_Row = TblObj.insertRow(Tr_Index);

    Sec_Row.setAttribute("id", Tr_Index); 	//-- assign listindex --//
    Sec_Row.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    Sec_Row.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (var S = 0; S < Sec_ColList; S++) {
        Sec_ObjCell = Sec_Row.insertCell(S); Sec_HTML = "";
        switch (S) {
            case 0: //Sr.No
                Sec_HTML = "<span class='questext2'>" + (Tr_Index + Sec_Heading) + ".&nbsp;</span>";
                Sec_HTML += "<input type='hidden' name='hdSecID_" + sSectionName + "_" + Tr_Index + "' id='hdSecID_" + sSectionName + "_" + Tr_Index + "' value='" + Sec_ID + "' />";
                Sec_HTML += "<input type='hidden' name='hdSecRuleType_" + sSectionName + "_" + Tr_Index + "' id='hdSecRuleType_" + sSectionName + "_" + Tr_Index + "' value='" + Sec_RuleType + "' />";
                Sec_HTML += "<input type='hidden' name='hdSecRowID_" + sSectionName + "_" + Tr_Index + "' id='hdSecRowID_" + sSectionName + "_" + Tr_Index + "' value='" + Sec_RowID + "' />";
                break;
            case 1: 			// Add Check Box
                Sec_HTML = "<input type='checkbox' id='chkIn_" + sSectionName + "_" + Tr_Index + "' name='chkIn_" + sSectionName + "_" + Tr_Index + "'" + ((Sec_Mode > 0) ? " disabled " : "")
                        + " " + (((getInteger(Sec_Included) == 1)) ? " checked " : "") + " value='1'  onclick=javascript:CommonCalculation('" + sSectionName + "') ) />";
                break;
            case 2:
                Sec_HTML = "<a id='SecName_" + sSectionName + "_" + Tr_Index + "' name='SecName_" + sSectionName + "_" + Tr_Index + "' class='questext2' href=javascript:SetCheckBoxByID('chkIn_" + sSectionName + "_" + Tr_Index + "') >" + Sec_Name + "</a>";
                break;
            case 3:
                Sec_HTML = "<input id='SecFormula_" + sSectionName + "_" + Tr_Index + "' name='SecFormula_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) > 0) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? "" : getNumeric(Sec_RuleValue)) + "' maxlength='10' class='InputNoBorder questext2' style='width:40px; background-color: transparent; text-align: right' type='text' />";
                if (getInteger(Sec_RuleType) < 1) {
                    Sec_HTML += "<span class='questext2'>&nbsp;%</span>";
                }
                else {
                    Sec_HTML += "<span class='questext2'>Enter Amount</span>";
                }
                break;
            case 4:
                Sec_HTML = "<input id='SecValue_" + sSectionName + "_" + Tr_Index + "' name='SecValue_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) < 1) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? getNumeric(Sec_CalculateValue) : "") + "' maxlength='10' class='InputNoBorder questext2' style='width:40px; background-color: transparent; text-align: right' type='text' />";
                break;
            default:
                Sec_HTML = "";
                break;
        }

        Sec_ObjCell.innerHTML = Sec_HTML;
        Sec_ObjCell.noWrap = "nowrap";
        iWidth = ((S == 2) ? "50%" : ((S == 0) ? "1%" : "8%"));
        sAlign = ((S == 0 || S == 1) ? "center" : ((S >= 6 && i < 9) ? "right" : "left"));

        jsTableSetCellFormat(Sec_ObjCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(Sec_ObjCell, ((S == 0) ? 1 : 0), 1, ((Tr_Index == 0) ? 1 : 0), 1);
        Sec_Row.setAttribute("onclick", "Section_SetIndex('" + sSectionName + "'," + Tr_Index + ");"); 	//-- assign listindex --//
    }

    CommonCalculation(sSectionName);
}



function Section_Save(sSectionName, Sec_Heading) {
    var Sec_Output = '', Sec_Seperate = '~';
    var TblObj = GetObjectByID('TBL_' + sSectionName);

    if (TblObj == null) { return false; }
    var Tr_Index = TblObj.rows.length
    for (var S = 0; S < Tr_Index; S++) {
        Sec_Output += (IsBlank(Sec_Output) ? "" : "|")
		    + GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk')
		    + Sec_Seperate + GetValueByID('hdSecRowID_' + sSectionName + '_' + S)
		    + Sec_Seperate + GetValueByID('hdSecID_' + sSectionName + '_' + S)
            + Sec_Seperate + GetValueByID('hdSecRuleType_' + sSectionName + '_' + S)
            + Sec_Seperate + GetValueByID('SecFormula_' + sSectionName + '_' + S)
            + Sec_Seperate + GetValueByID('SecValue_' + sSectionName + '_' + S);

    }
    SetValueByID('hdSave_' + sSectionName, '', Sec_Output);
    return true;
}
//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation End::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation End::::::::::::::::::::::::::::::::::::::::::::::://

function AdvPaymentValidation() {
    var AdvanceAmt = getNumeric(GetValueByID('txtAPayment'));
    var APaymentNo = GetValueByID('txtAPaymentNo');
    var PaymentModeID = GetValueByID('hdPaymentModeID');
    if (getInteger(GetValueByID('ChkAPayment', 'nchk')) < 1) {
        SetValueByID('txtAPayment', '', '');
        SetValueByID('txtAPaymentNo', '', '');
        SetValueByID('hdPaymentModeID', '', '');
        SetValueByID('txtAPaymentDate', '', '');
        SetValueByID('txtAPaymentName', '', '');
        SetValueByID('txtAPaymentRemark', '', '');
    }
    else {
        if (PaymentModeID.trim() == '' || PaymentModeID.trim() == "") { alert('Please select advance payment mode!'); return false; }
        if (APaymentNo.trim() == '' || APaymentNo.trim() == "") { alert('Please enter advance payment ref no.!'); return false; }
        if (AdvanceAmt < 1) { alert('Please enter advance payment amount!'); return false; }
    }
    
    return true;
}

function roundNumber(rnum, rlength) {
    var newnumber = Math.round(rnum * Math.pow(10, rlength)) / Math.pow(10, rlength);
    return newnumber;
}



//VPO Calcualtion Start//VPO Calcualtion Start//VPO Calcualtion Start
function CalculateGoodsValue_11() {
    var TAmt = 0, PrCal = 0;

    var VPOTypeTable = GetObjectByID('VPOTable_Tbl_' + VPOType_ID);
    if (VPOTypeTable == null) { return false; }
    var VPO_TRIndex = VPOTypeTable.rows.length;
    for (var m = 1; m < VPO_TRIndex; m++) {
        PrCal = getNumeric(GetValueByID('txtMat_TotalValue_' + m));
        if (getInteger(GetValueByID('chkMat_Chk_' + m, 'nchk')) == 1) {
            TAmt += getNumeric(PrCal);
        }
    }
    SetValueByID('txtVPOValue', '', roundfloat(TAmt,2));
}
function CalculateGoodsValue_31() {
    var TAmt = 0, PrCal = 0;
    var VPOTypeTable = GetObjectByID('MRPRef_Table');
    if (VPOTypeTable == null) { return false; }
    var VPO_TRIndex = VPOTypeTable.rows.length;
    for (var m = 1; m < VPO_TRIndex; m++) {
        PrCal = getNumeric(GetValueByID('txtMRP_Value_' + m));
        if (getInteger(GetValueByID('chkMRPRef_Chk_' + m, 'nchk')) == 1) {
            TAmt += getNumeric(PrCal);
        }
    }

    SetValueByID('txtVPOValue', '', roundfloat(TAmt,2));
}


//VPO Calcualtion End//VPO Calcualtion End//VPO Calcualtion End

//VPO Approval Validation Start//VPO Approval Validation Start//VPO Approval Validation Start
function ApprovalValidation() {
    if (VPOType_ID == "01") {
        return ApprovalValidation_01();
    }
    else if (VPOType_ID == "11") {
        return ApprovalValidation_11();
    }
    else if (VPOType_ID == "31") {
        return ApprovalValidation_31();
    }

}
function ApprovalValidation_31() {
    var array = [];
    var Msg = "", ILoop = 0, AvlStock = 0, Valid = 0, MRPMsg = "", Store='';
    var VPOTypeTable = GetObjectByID('MRPRef_Table');

    if (VPOTypeTable == null) {
        alert('First add any MRP ref for Input and Output material details! ');
        return false;
    }
    var VPO_TRIndex = VPOTypeTable.rows.length;

    if (VPO_TRIndex < 2) {
        alert('First add any MRP ref for Input and Output material details! ');
        return false;
    }
    else {

        if (VPOType_ID == "31") {

            var CompanyID = GetValueByID('cboCompany', 'cbo');
            for (var v = 1; v < VPO_TRIndex; v++) {
                var InputTbl = GetObjectByID('InputItem_tbl_' + v);
                var I_Index = InputTbl.rows.length;

                if (I_Index < 1) { continue; }

                var MRPFixRate = getNumeric(GetValueByID('hdMRPJWORate_' + v));
                var MRPFixCapcaity = getNumeric(GetValueByID('hdMRPJWOCapacity_' + v));
                var DivRate = GetObjectByID('DivMRPRate_' + v);
                var FixRate = getNumeric(GetValueByID('hdJWORate_' + v));
                var FixCapcaity = getNumeric(GetValueByID('hdJWOCapacity_' + v));

                if (FixRate == 0 || FixRate < 0) {
                    alert('Process rate should be greater then zero.');
                    SetAttributeByID('txtMRP_Rate_' + v, '', 'color', 'red');
                    return false;
                }
                if (FixRate > MRPFixRate) {
                    MRPMsg = "Process Rate greater then MRP Rate!";
                    SetAttributeByID('txtMRP_Rate_' + v, '', 'color', 'red');
                    DivRate.innerHTML = "MRP Rate:" + MRPFixRate + "";
                  
                }
             
             
                for (var i = 0; i < I_Index; i++) {
                    var IssuePlace = GetValueByID('hdIssuePlace_' + v + '_' + i);
                    var IssueMaterialID = GetValueByID('hdMaterialID_' + v + '_' + i);
                    var IssueQTy = getNumeric(GetValueByID('txtItemQty_I_' + v + '_' + i));
                    var Numval1 = getInteger(GetValueByID('hdNumvalID_' + v + '_' + i));
                    var InHandStock = getNumeric(GetValueByID('hdMat_InHandStock_' + v + '_' + i));
                    Valid = 0;
                    //Check Material Start
                  
                    if (IssuePlace != "") {
                        if (getNumeric(InHandStock) < getNumeric(IssueQTy)) {
                            Msg = "Available stock is less than issue Qty";
                        }
                    }
                    else {
                        Store = "Issue Place is blank";
                    }

                    //Check Material End
                } 
            }
            
            
            //Final Validation
           

            if (Msg != "" || Store != "" || MRPMsg != "") {
                if (Msg != "" && Store != "") { Msg = Msg + " and " + Store; }
                else if (Msg == "" && Store != "") { Msg = Store; }
                else { Msg = Msg; }

                if (MRPMsg != "") { Msg +="\n"+ MRPMsg; }
                var R = confirm(Msg);


                if (R == true) {
                    return true;
                }
                else {
                    return false;
                }
            }
            //Final Validation
        }
        else {
            return true;
        }
    }
    return true;
}
function ApprovalValidation_01() {

    var Msg = "", Msg1 = "", Msg2 = "", Msg3 = "", Msg4="", ILoop = 0, AnyRecord = 0;
    var VPOTypeTable = GetObjectByID('VPOTable_Tbl_' + VPOType_ID);
    if (VPOTypeTable == null) { return false; }
    var VPO_TRIndex = VPOTypeTable.rows.length;
    for (var m = 1; m < VPO_TRIndex; m++) {
        var sMatpRowID = GetValueByID('hdMatpRowID_' + m);
        if (sMatpRowID != "" && AnyRecord < 1) {AnyRecord = 1; }
        var hdOrderQty = getNumeric(GetValueByID('hdSPOOrderQty_' + m));
        var IsMRPRef = getInteger(GetValueByID('hdIsMRPRef_' + m));
        var MatPrice = getNumeric(GetValueByID('hdSPOPrice_' + m));
        if (hdOrderQty == 0 && MatPrice == 0) {
            alert('Material order qty and rate should be greater than zero.');
            SetAttributeByID('hdMatOQty_' + m, '', 'color', 'red');
            SetAttributeByID('hdMatPrice_' + m, '', 'color', 'red');
            return false;
        }
        else if (hdOrderQty == 0) {
            alert('Material order qty should be greater than zero.');
            SetAttributeByID('hdMatOQty_' + m, '', 'color', 'red');
            return false;
        }
        else if (MatPrice == 0) {
            alert('Material rate should be greater than zero.');
            SetAttributeByID('hdMatPrice_' + m, '', 'color', 'red');
            return false;
        }
        if (IsMRPRef > 0) {
            //hdMatOQty_2
            var MRPOrderQty = getNumeric(GetValueByID('hdTotalMRPQTY_' + m));
            var TotalMRPRate = getNumeric(GetValueByID('hdTotalMRPRate_' + m));

            if (hdOrderQty > MRPOrderQty) {
                Msg1 = "Ordered Qty is greater than MRP Qty";
                SetAttributeByID('hdMatOQty_' + m, '', 'color', 'red');

            }
            //            if (hdOrderQty < MRPOrderQty) {
            //                Msg2 = "Ordered Qty could not less than MRP Qty";
            //                SetAttributeByID('hdMatOQty_' + m, '', 'color', 'red');
            //                alert(Msg2);
            //                return false;
            //                
            //            }

            if (MatPrice > TotalMRPRate) {
                SetAttributeByID('hdMatPrice_' + m, '', 'color', 'red');
                Msg3 = "Material Rate also greater than MRP Rate";
            }


        }
        else {
           
            var FixedMasterRate = getNumeric(GetValueByID('hdFixedMatRate_' + m));
            if (MatPrice > FixedMasterRate) {
                SetAttributeByID('hdMatPrice_' + m, '', 'color', 'red');
                Msg4 = "Material Rate greater than Master Material Rate";
               
            }
           
        }

    }
    if (AnyRecord < 1) { alert('Material not exists in the list!'); return false; }
    if (Msg1 != "" || Msg2 != "" || Msg3 != "" || Msg4 != "") {

        if (Msg1 != "" && Msg2 != "" && Msg3 != "" && Msg4 != "") { Msg = "1." + Msg1; Msg += "\n2." + Msg2; Msg += "\n3." + Msg3; Msg += "\n4." + Msg4; Msg += " \nso required approval "; }
        else if (Msg1 == "" && Msg2 != "" && Msg3 != "" && Msg4 != "") { Msg = "1." + Msg2; Msg += "\n2." + Msg3; Msg += "\n3." + Msg4; Msg += " \nso required approval "; }
        else if (Msg1 != "" && Msg2 == "" && Msg3 != "" && Msg4 != "") { Msg = "1." + Msg1; Msg += "\n2." + Msg3; Msg += "\n3." + Msg4; Msg += " \nso required approval "; }
        else if (Msg1 != "" && Msg2 != "" && Msg3 == "" && Msg4 != "") { Msg = "1." + Msg1; Msg += "\n2." + Msg2; Msg += "\n3." + Msg4; Msg += " \nso required approval "; }
        else if (Msg1 != "" && Msg2 != "" && Msg3 != "" && Msg4 == "") { Msg = "1." + Msg1; Msg += "\n2." + Msg2; Msg += "\n2." + Msg3; Msg += " \nso required approval "; }
        else if (Msg1 != "" && Msg2 == "" && Msg3 == "" && Msg4 == "") { Msg = Msg1; Msg += "  so required approval "; }
        else if (Msg1 == "" && Msg2 != "" && Msg3 == "" && Msg4 == "") { Msg = Msg2; Msg += "  so required approval "; }
        else if (Msg1 == "" && Msg2 == "" && Msg3 != "" && Msg4 == "") { Msg = Msg3; Msg += "  so required approval "; }
        else if (Msg1 == "" && Msg2 == "" && Msg3 == "" && Msg4 != "") { Msg = Msg4; Msg += "  so required approval "; }

        else if (Msg1 != "" && Msg2 != "" && Msg3 == "" && Msg4 == "") { Msg = "1." + Msg1; Msg += "\n2." + Msg2; Msg += " \nso required approval "; }
        else if (Msg1 == "" && Msg2 == "" && Msg3 != "" && Msg4 != "") { Msg = "1." + Msg3; Msg += "\n2." + Msg4; Msg += " \nso required approval "; }

        else if (Msg1 != "" && Msg2 == "" && Msg3 != "" && Msg4 == "") { Msg = "1." + Msg1; Msg += "\n2." + Msg3; Msg += " \nso required approval "; }
        else if (Msg1 == "" && Msg2 != "" && Msg3 == "" && Msg4 != "") { Msg = "1." + Msg2; Msg += "\n2." + Msg4; Msg += " \nso required approval "; }

        else if (Msg1 != "" && Msg2 == "" && Msg3 == "" && Msg4 != "") { Msg = "1." + Msg1; Msg += "\n2." + Msg4; Msg += " \nso required approval "; }
        else if (Msg1 == "" && Msg2 != "" && Msg3 != "" && Msg4 == "") { Msg = "1." + Msg2; Msg += "\n2." + Msg3; Msg += " \nso required approval "; }
        else {
            Msg = (Msg1 == "" ? "" : Msg1 +"\n");
            Msg += (Msg2 == "" ? "" : Msg2 + "\n");
            Msg += (Msg3 == "" ? "" : Msg3 + "\n");
            Msg += (Msg4 == "" ? "" : Msg4 + "\n");
            if (Msg == "") {
                Msg += "  so required approval ";
            }
            
        }
       

        var R = confirm(Msg);
        if (R == true) {
            return true;
        }
        else {
            return false;
        }
    }
    return true
}
function ApprovalValidation_11() {
    var StockMsg = "", MRPRefMsg = "", Msg = "", MRPRRRate = "", MRPRRWastage = "", AnyRecord=0,MasterRateValid="";
    var VPOTypeTable = GetObjectByID('VPOTable_Tbl_11');
    if (VPOTypeTable == null) { return false; }
    var VPO_TRIndex = VPOTypeTable.rows.length;
   
    for (var m = 1; m < VPO_TRIndex; m++) {
        var ROWID = GetValueByID('hd_PROWID_' + m);
        if (ROWID != "" && AnyRecord < 1) { AnyRecord = 1; }
        var OrderQty = getNumeric(GetValueByID('txtMat_OrderQty_' + m));
        var IsMRPRef = getInteger(GetValueByID('hd_IsMRPRef_' + m));
        var MRPQty = getNumeric(MRPTotalQty_11(m));
        if (OrderQty == 0 || OrderQty < 0) {
            alert('Material Qty should be greater than zero.');
            SetAttributeByID('txtMat_OrderQty_' + m, '', 'color', 'red');
            return false;
        }
        if (IsMRPRef > 0) {
            if (OrderQty > MRPQty) {
                MRPRefMsg = "Ordered Qty is greater then MRP Qty";
            }
        }

        //Raw Material
        var VPO_RWTBL = GetObjectByID('TBL_RMat_' + m);
        var VPO_RWTBL_Index = VPO_RWTBL.rows.length;

        if (VPO_RWTBL_Index > 1) {


            for (var RW = 1; RW < VPO_RWTBL_Index; RW++) {
                var IssueQty = getNumeric(GetValueByID('hd_RMat_IssueQty_' + m + '_' + RW));
                var StockQty = getNumeric(GetValueByID('hd_RMat_AvblStock_' + m + '_' + RW));
                var IssuePlace = GetValueByID('hd_RMat_IssuePlaceID_' + m + '_' + RW);
                if (IssueQty == 0 || IssueQty < 0) {
                    alert('Raw Material issue Qty should be greater than zero.');
                    SetAttributeByID('txtRMat_IssueQty_' + m + '_' + RW, '', 'color', 'red');
                    return false;
                }

                if (StockQty < IssueQty) {
                    StockMsg = "Available stock is less than issue Qty.";
                }

                //Process Validation Start

                var VPO_PRTBL = GetObjectByID('TBL_RW_PR_' + m + '_' + RW);
                var VPO_PRTBL_Index = VPO_PRTBL.rows.length;
                for (var PV = 0; PV < VPO_PRTBL_Index; PV++) {
                    var PR_Rate = getNumeric(GetValueByID('hdRW_PR_Rate_' + m + '_' + RW + '_' + PV));
                    var PR_Wastage = getNumeric(GetValueByID('hdRW_PR_Wastage_' + m + '_' + RW + '_' + PV));
                    var MRPPR_Rate = getNumeric(GetValueByID('hdRW_PR_MRPRate_' + m + '_' + RW + '_' + PV));
                    var MRPPR_Wastage = getNumeric(GetValueByID('hdRW_PR_MRPWastage_' + m + '_' + RW + '_' + PV));
                    if (PR_Rate == 0 || PR_Rate < 0) {
                        alert('Process rate should be greater than zero.');
                        SetAttributeByID('txtRW_PR_Rate_' + m + '_' + RW + '_' + PV, '', 'color', 'red');
                        return false;
                    }
                    if (IsMRPRef > 0) {
                        if (getNumeric(PR_Rate) > getNumeric(MRPPR_Rate)) {

                            MRPRRRate = "Process Rate greater than MRP Rate!";
                            SetAttributeByID('DivPRRate_' + m + '_' + RW + '_' + PV, '', 'display', 'block');
                            SetAttributeByID('DivPRRate_' + m + '_' + RW + '_' + PV, '', 'color', 'red');
                        }
                        else {
                            SetAttributeByID('DivPRRate_' + m + '_' + RW + '_' + PV, '', 'display', 'none');
                            SetAttributeByID('DivPRRate_' + m + '_' + RW + '_' + PV, '', 'color', '');
                        }

                        if (PR_Wastage > MRPPR_Wastage) {
                            MRPRRWastage = "Process wastage greater than MRP wastage!";
                            SetAttributeByID('DivPRWastage_' + m + '_' + RW + '_' + PV, '', 'display', 'block');
                            SetAttributeByID('DivPRWastage_' + m + '_' + RW + '_' + PV, '', 'color', 'red');
                        }
                        else {
                            SetAttributeByID('DivPRWastage_' + m + '_' + RW + '_' + PV, '', 'display', 'none');
                            SetAttributeByID('DivPRWastage_' + m + '_' + RW + '_' + PV, '', 'color', '');
                        }


                    }
                    else {
                        var MRPPR_MasterRate = getNumeric(GetValueByID('hdRW_PR_MasterRate_' + m + '_' + RW + '_' + PV));
                        if (getNumeric(PR_Rate) > getNumeric(MRPPR_Rate)) {
                            MasterRateValid = "Process Rate greater than Process Master Rate!"
                            SetAttributeByID('DivPRMasRate_' + m + '_' + RW + '_' + PV, '', 'display', 'block');
                            SetAttributeByID('DivPRMasRate_' + m + '_' + RW + '_' + PV, '', 'color', 'red');
                        }
                        else {
                            SetAttributeByID('DivPRMasRate_' + m + '_' + RW + '_' + PV, '', 'color', '');
                            SetAttributeByID('DivPRMasRate_' + m + '_' + RW + '_' + PV, '', 'display', 'none');
                        }
                    }
                }

                //Process Validation End

            }  //Raw Material
        }
        else {
            alert('Raw Material not exists!'); return false; break; 
        }
       

    }

    if (AnyRecord < 1) { alert('Material not exists in the list!'); return false; }
    if (MRPRefMsg != "" || StockMsg != "" || MRPRRRate != "" || MRPRRWastage != "" || MasterRateValid != "") {

        if (MRPRefMsg != "") { Msg = MRPRefMsg; }
        if (StockMsg != "") { Msg += (IsBlank(Msg) ? "" : "\n") + StockMsg; }
        if (MRPRRRate != "") { Msg += (IsBlank(Msg) ? "" : "\n") + MRPRRRate; }
        if (MasterRateValid != "") { Msg += (IsBlank(Msg) ? "" : "\n") + MasterRateValid; }
        if (MRPRRWastage != "") { Msg += (IsBlank(Msg) ? "" : "\n") + MRPRRWastage; }

        if (Msg != "") {Msg += "\n" + "so required approval.";}

        var R = confirm(Msg);
        if (R == true) {
            return true;
        }
        else {

            return false;
        }
    }

    return true;
}
//VPO Approval Validation End//VPO Approval Validation End//VPO Approval Validation End



/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::Terms And Conditions Start::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
var TermACond_TBL = "TermsAndConditions";
var TermACond_Mode= 0;
var TermACond_sVal = "S.No.||Sort Name|Descripation";
function TermACond_SetVar(iMode, iScreenType) {
    var TermACond_TBLOBJ = GetObjectByID('TBL_' + TermACond_TBL);
    TermACond_Heading(TermACond_sVal, TermACond_TBLOBJ);
    TermACond_Mode = iMode;
}
function TermACond_Heading(sHeading_TAC, TermACond_TBLOBJ) {
    if (TermACond_TBLOBJ == null) return;
    var i_TAC, iWidth_TAC, objRow_TAC, objCell_TAC, aCells_TAC;
    var TR_index_TAC = TermACond_TBLOBJ.rows.length;
    objRow_TAC = TermACond_TBLOBJ.insertRow(TR_index_TAC);
    objRow_TAC.setAttribute("height", "22");
    aCells_TAC = sHeading_TAC.split("|");
   
    for (i_TAC = 0; i_TAC < aCells_TAC.length; i_TAC++) {

        

        objCell_TAC = objRow_TAC.insertCell(i_TAC);

        objCell_TAC.noWrap = "nowrap";
        objCell_TAC.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells_TAC[i_TAC] + "&nbsp;</span>";

        iWidth_TAC = ((i_TAC == 2 || i_TAC == 3) ? "50%" : "1%");



        jsTableSetCellFormat(objCell_TAC, "bold", "xx-small", "center", "middle", iWidth_TAC);
        jsTableSetCellBorder(objCell_TAC, 0, 1, 1, 1);
    }
    objRow_TAC.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow_TAC.style.color = TABLE_HEADING_FORECOLOR;
}
function TermACond_HelpSelected(TBLOBJ_Name) {
    var sArray_TAC;
    var shd_TAC = GetValueByID('hdID_' + TBLOBJ_Name);
    var stxt_TAC = GetValueByID('hdText_' + TBLOBJ_Name);
    SetValueByID('hdID_' + TBLOBJ_Name, '', '');
    SetValueByID('hdText_' + TBLOBJ_Name, '', '');
    if (shd_TAC == "") { return; }
    sArray_TAC = shd_TAC.split("|");
    if (sArray_TAC.length < 4) { return; }

    var V_TermACond_TBLOBJ = GetObjectByID('TBL_' + TBLOBJ_Name);
    var V_TR_index = V_TermACond_TBLOBJ.rows.length;
    for (var v = 0; v < V_TR_index; v++) {
        var sMat_ID = "", ColorApp = 0;
        sTAC_ID = GetValueByID('hdTAC_ID_' + v);
        if (sTAC_ID.trim() == sArray_TAC[0]) {
            TermACond_SetIndex(TBLOBJ_Name, v);
            return;
            
        }
    }

    TermACond_AddNew(TBLOBJ_Name, "", sArray_TAC[0], 0, sArray_TAC[1], sArray_TAC[2], 1);
}
function TermACond_AddNew(TBLOBJ_Name, Row_ID, TAC_ID, TAC_SNo, TAC_SName, TAC_Descr, TAC_IsSelected) {
    var sHTML_TAC = "", sAlign_TAC;
    var TermACond_TBLOBJ = GetObjectByID('TBL_' + TBLOBJ_Name);
    if (TermACond_TBLOBJ == null) return;
    var TR_index_TAC = TermACond_TBLOBJ.rows.length;
    var objRow_TAC = TermACond_TBLOBJ.insertRow(TR_index_TAC);
    for (var iCell_TAC = 0; iCell_TAC < 4; iCell_TAC++) {
        var objCell_TAC = objRow_TAC.insertCell(iCell_TAC);
        switch (iCell_TAC) {
            case 0: 	        // Sr. No.		
                sHTML_TAC = "&nbsp;<span class='questext2'>" + (TR_index_TAC) + ".</span>&nbsp;";
                sHTML_TAC += "<input type='hidden' id='hdTAC_RowID_" + TR_index_TAC + "' name='hdTAC_RowID_" + TR_index_TAC + "' value='" + Row_ID + "' />";
                sHTML_TAC += "<input type='hidden' id='hdTAC_ID_" + TR_index_TAC + "' name='hdTAC_ID_" + TR_index_TAC + "' value='" + TAC_ID + "' />";
                sHTML_TAC += "<input type='hidden' id='hdTAC_SName_" + TR_index_TAC + "' name='hdTAC_SName_" + TR_index_TAC + "' value='" + TAC_SName + "' />";
                sHTML_TAC += "<input type='hidden' id='hdTAC_SDescr_" + TR_index_TAC + "' name='hdTAC_SDescr_" + TR_index_TAC + "' value='" + TAC_Descr + "' />";
                break;
            case 1:
                sHTML_TAC = "<input type='checkbox'  name='chkTAC_" + TR_index_TAC + "'  id='chkTAC_" + TR_index_TAC + "' value='1'" + ((TAC_IsSelected > 0) ? " checked " : "") + "  " + (TermACond_Mode>0?" disabled ":"") + "/>";
                break;
            case 2:
                sHTML_TAC = "<div id='div_SName_" + TR_index_TAC + "' name='div_SName_" + TR_index_TAC + "' class='questext2'>" + TAC_SName + "</div>";
                break;
            case 3:
                sHTML_TAC = "<div id='Div_Descr_" + TR_index_TAC + "' name='Div_Descr_" + TR_index_TAC + "' class='questext2'>" + TAC_Descr + "</div>";
                break;
            default:
                sHTML_TAC = "";
                break;
        }
        objCell_TAC.innerHTML = sHTML_TAC;
        objCell_TAC.noWrap = "nowrap";
        sAlign_TAC = (iCell_TAC == 3 || iCell_TAC == 2 ? "left" : "center");
      
        jsTableSetCellFormat(objCell_TAC, "lighter", "xx-small", sAlign_TAC, "top", "");
        jsTableSetCellBorder(objCell_TAC, 0, 1, 0, 1);
        objRow_TAC.setAttribute("onclick", "TermACond_SetIndex('" + TBLOBJ_Name + "'," + TR_index_TAC + ");");  	//-- assign listindex --//
        objRow_TAC.setAttribute("style", "background-color: transparent;");  	//--BackGround --//
    }
  
}
function TermACond_SetIndex(TBLOBJ_Name, iTR_index_TAC) {
    var TermACond_TBLOBJ_I = GetObjectByID('TBL_' + TBLOBJ_Name);
    if (TermACond_TBLOBJ_I == null) return;
    var TR_index_TAC = TermACond_TBLOBJ_I.rows.length;
    if (iTR_index_TAC > TR_index_TAC) return;
    for (var I_Row = 1; I_Row < TR_index_TAC; I_Row++) {
        var TR = TermACond_TBLOBJ_I.rows[I_Row];
        if (iTR_index_TAC == I_Row) {
            TR.className = 'selected';
        }
        else {
            TR.className = 'Normal';
        }

    }
    jsTableSelectRow(TermACond_TBLOBJ_I, iTR_index_TAC, 1, "#FFFFE0");

}
function TermACond_Save(TBLOBJ_Name) {
    var TAC_str = "";
    var TermACond_TBLOBJ = GetObjectByID('TBL_' + TBLOBJ_Name);
    if (TermACond_TBLOBJ == null) return true;
    var TR_index_TAC = TermACond_TBLOBJ.rows.length;
    var objRow_TAC = TermACond_TBLOBJ.insertRow(TR_index_TAC);
    for (var iSave_TAC = 1; iSave_TAC < TR_index_TAC; iSave_TAC++) {
        TAC_str += (IsBlank(TAC_str) ? "" : "|");
        TAC_str += GetValueByID('chkTAC_' + iSave_TAC, 'nchk');
        TAC_str += "~" + GetValueByID('hdTAC_RowID_' + iSave_TAC);
        TAC_str += "~" + GetValueByID('hdTAC_ID_' + iSave_TAC);
    }
    SetValueByID('hdSave_' + TBLOBJ_Name, '', TAC_str);

    return true;
}
function TermACond_ShuffleRow(Type, TBLOBJ_Name) {
   
    var TermACond_TBLOBJ = GetObjectByID('TBL_' + TBLOBJ_Name);
    if (TermACond_TBLOBJ == null) return true;
    var TR_index_TAC = TermACond_TBLOBJ.rows.length;
   
    var SelectedIndex, MoveIndex;
    for (var T = 1; T < TR_index_TAC; T++) {
        var PR_TR = TermACond_TBLOBJ.rows[T];
       
        if (PR_TR.className == 'selected') {
            SelectedIndex = T;
        }
    }
    if (Type < 0) {
        //Up
        MoveIndex = (SelectedIndex == 1 ? 1 : SelectedIndex - 1);
    }
    else {
        //Down
        MoveIndex = (SelectedIndex < (TR_index_TAC - 1) ? SelectedIndex + 1 : (TR_index_TAC - 1));
    }
    if (SelectedIndex == MoveIndex) {return; }

    TermACond_SwapRow(SelectedIndex, MoveIndex);
    TermACond_SetIndex(TBLOBJ_Name, MoveIndex);
}
function TermACond_SwapRow(i, j) {
    var mVal_I, nVal_I;

    mVal_I = GetValueByID('hdTAC_RowID_' + i, '');
    nVal_I = GetValueByID('hdTAC_RowID_' + j, '');
    SetValueByID('hdTAC_RowID_' + i, '', nVal_I);
    SetValueByID('hdTAC_RowID_' + j, '', mVal_I);

    mVal_I = GetValueByID('hdTAC_ID_' + i, '');
    nVal_I = GetValueByID('hdTAC_ID_' + j, '');
    SetValueByID('hdTAC_ID_' + i, '', nVal_I);
    SetValueByID('hdTAC_ID_' + j, '', mVal_I);

    mVal_I = GetValueByID('chkTAC_' + i, 'chk');
    nVal_I = GetValueByID('chkTAC_' + j, 'chk');
    SetValueByID('chkTAC_' + i, 'chk', nVal_I);
    SetValueByID('chkTAC_' + j, 'chk', mVal_I);


    mVal_I = GetValueByID('hdTAC_SName_' + i, '');
    nVal_I = GetValueByID('hdTAC_SName_' + j, '');

    SetValueByID('div_SName_' + i, 'html', nVal_I);
    SetValueByID('div_SName_' + j, 'html', mVal_I);

    mVal_I = GetValueByID('hdTAC_SDescr_' + i, '');
    nVal_I = GetValueByID('hdTAC_SDescr_' + j, '');

    SetValueByID('Div_Descr_' + i, 'html', nVal_I);
    SetValueByID('Div_Descr_' + j, 'html', mVal_I);

    mVal_I = GetValueByID('hdTAC_SDescr_' + i, '');
    nVal_I = GetValueByID('hdTAC_SDescr_' + j, '');
    SetValueByID('hdTAC_SDescr_' + i, '', nVal_I);
    SetValueByID('hdTAC_SDescr_' + j, '', mVal_I);

    mVal_I = GetValueByID('hdTAC_SName_' + i, '');
    nVal_I = GetValueByID('hdTAC_SName_' + j, '');
    SetValueByID('hdTAC_SName_' + i, '', nVal_I);
    SetValueByID('hdTAC_SName_' + j, '', mVal_I);
}

/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::Terms And Conditions End::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/


/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::Stock Availbility Start:::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
function CheckStock_Help(VPOID, iRowPath,iReadOnly) {
    var sValHeading = "S.No|Store|In Hand Stock";
    var TBL_W, TBL_W_TR_Index, CompanyID, StoreID = "", Mat_ColorID = "", Mat_ID = "", Mat_Size = "", MatType = 0,IsColor=0,IsWidth=0;
    CompanyID = GetValueByID('hdCompanyID', '');
    TBL_W = GetObjectByID('TBL_WORK');
    if (TBL_W == null) { return; }

    if (VPOID == "11_I") {
        Mat_ID = GetValueByID('hd_RMat_ID_' + iRowPath, '');
       
        StoreID = GetValueByID('hd_RMat_IssuePlaceID_' + iRowPath, '');
        IsColor = getInteger(GetValueByID('hd_RMat_IsColor_' + iRowPath, ''));
        IsWidth = getInteger(GetValueByID('hd_RMat_IsWidth_' + iRowPath, ''));
        if (getInteger(IsColor) > 0) {
            Mat_ColorID = GetValueByID('hd_RMat_ColorID_' + iRowPath, '');
        }

        if (getInteger(IsWidth) > 0) {
            Mat_Size = GetValueByID('txtMat_Width_' + iRowPath, '');
        }

    }
    else if (VPOID == "11_D") {
        Mat_ID = GetValueByID('hd_Mat_ID_' + iRowPath, '');
        StoreID = GetValueByID('hd_Mat_DelvPlaceID_' + iRowPath, '');
        IsColor = getInteger(GetValueByID('hd_Mat_IsColor_' + iRowPath, ''));
        IsWidth = getInteger(GetValueByID('hd_Mat_IsWidth_' + iRowPath, ''));
        if (getInteger(IsColor) > 0) {
            Mat_ColorID = GetValueByID('hd_Mat_ColorID_' + iRowPath, '');
        }

        if (getInteger(IsWidth) > 0) {
            Mat_Size = GetValueByID('txtMat_Width_' + iRowPath, '');
        }
    }
    else if (VPOID == "31_0" || VPOID == "31_1") {
        Mat_ID = GetValueByID('hdMaterialID_' + iRowPath, '');
        Mat_ColorID = GetValueByID('hdMatColorID_I_' + iRowPath, '');
        StoreID = GetValueByID('hdIssuePlace_' + iRowPath, '');
        var IsSize = getInteger(GetValueByID('hdMatIsSize_I_' + iRowPath, ''));
        if (VPOID == "31_1") {
            if (IsSize > 0) {
                Mat_Size = GetValueByID('hdMatSizeID_I_' + iRowPath, '');
            }
        }
        else {
            if (IsSize > 0) {
                Mat_Size = GetValueByID('txtMatWidth_I_' + iRowPath, '');
            }
        }

    } else if (VPOID == "01") {
        Mat_ID = GetValueByID('hdMat_ID_' + iRowPath, '');
        Mat_ColorID = "";Mat_Size = "";
        IsColor = getInteger(GetValueByID('hdMatCol_App_' + iRowPath, ''));
        IsWidth = getInteger(GetValueByID('hdMatWidth_App_' + iRowPath, ''));
        StoreID = GetValueByID('hdDelvPlace_' + iRowPath, '');
        if (getInteger(IsColor) > 0) {
            Mat_ColorID = GetValueByID('hdMatColor_ID_' + iRowPath, '');
        }

        if (getInteger(IsWidth) > 0) {
            Mat_Size = GetValueByID('hdMatWidth_' + iRowPath, '');
        }

       
       
    }
  
    TBL_W_TR_Index = TBL_W.rows.length;
    for (var x = TBL_W_TR_Index - 1; x > 0; x--) {
        TBL_W.deleteRow(x);
    }

    Add_CheckStockAvalHeader(TBL_W, sValHeading, 0);
    sReturnData = VPOEntry.GetStockDetail((VPOID == "31_1" ? 1 : 0), CompanyID, Mat_ID, Mat_ColorID, Mat_Size, StoreID).value;

    if (sReturnData == "") { alert('Stock not available'); return; }
    sMainArray = sReturnData.split("|");

    for (var L = 0; L < sMainArray.length; L++) {
        sSubArray = sMainArray[L].split("~");
        if (sSubArray.length < 3) { continue; }
        Add_CheckStockAvalRow(TBL_W, VPOID, iRowPath, 3, sSubArray[0], sSubArray[1], sSubArray[2], iReadOnly);
    }

    jsC1Window_ShowWithOutUrl("C1Window2", "", "Available Stock", 1, false, false, 550, 300);
}

function Add_CheckStockAvalRow(TBL_H,VPOType,iRowStr, Col_H, StoreID, StoreDS, StockQty,IsReadOnly) {
    var Tr_index_H, objCell_H, objRow_H, sHTML_H;
    Tr_index_H = TBL_H.rows.length;
    objRow_H = TBL_H.insertRow(Tr_index_H);
    objRow_H.setAttribute("H_ID", Tr_index_H); 	//-- assign listindex --//
    objRow_H.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow_H.style.color = TABLE_UNSELECTED_FORECOLOR;
    objRow_H.setAttribute('height', '22');
    for (var H = 0; H < Col_H; H++) {
        objCell_H = objRow_H.insertCell(H);

        switch (H) {
            case 0: // Sr. No.
                sHTML_H = "<span class='questext2' >" + Tr_index_H + ".&nbsp;</span>";
                sHTML_H += "<input id='hdStoreID_" + Tr_index_H + "' name='hdStoreID_" + Tr_index_H + "' type='hidden' value='" + StoreID + "' />";
                sHTML_H += "<input id='hdStoreDS_" + Tr_index_H + "' name='hdStoreDS_" + Tr_index_H + "' type='hidden' value='" + StoreDS + "' />";
                sHTML_H += "<input id='hdStoreQty_" + Tr_index_H + "' name='hdStoreQty_" + Tr_index_H + "' type='hidden' value='" + StockQty + "' />";
                break;
            case 1: // Store Name
                sHTML_H = "<a id='AncStoreDS_" + Tr_index_H + "' name='AncStoreDS_" + Tr_index_H + "'   " + (IsReadOnly > 0 ? " class='questext2' " : " class='questions' href=javascript:StoreHelpSelected('" + VPOType + "','" + iRowStr + "','" + StoreID + "'," + StockQty + "," + Tr_index_H + ") ") + " >" + StoreDS + "</a>";
                break;
            case 2: // Qty
                sHTML_H = "<a id='AncStoreQty_" + Tr_index_H + "' name='AncStoreQty_" + Tr_index_H + "' class='questext2' >" + StockQty + "</a>";

                break;
            default:
                sHTML_H = "";
                break;
        }

        objCell_H.innerHTML = sHTML_H;
        jsTableSetCellFormat(objCell_H, "lighter", "xx-small", ((H == 1) ? "left" : "center"), ((H == 3) ? "middle" : "top"), "");
        jsTableSetCellBorder(objCell_H, 1, 1, 1, 1);
    }

}
function StoreHelpSelected(sVPOType, iRow_Str, sStoreID, sStoreQty, TR_H_Index) {
    var sStoreDS, STKDIV, Mat_Qty = 0;
    STKDIV = GetObjectByID('STKDIV_' + iRow_Str);
    sStoreDS = GetValueByID('hdStoreDS_' + TR_H_Index, '');
    if (sVPOType == "11_I") {
        Mat_Qty = GetValueByID('txtRMat_IssueQty_' + iRow_Str);
        SetValueByID('txtRMat_IssuePlace_' + iRow_Str, '', sStoreDS);
        SetValueByID('hd_RMat_IssuePlaceID_' + iRow_Str, '', sStoreID);
        SetValueByID('hd_RMat_AvblStock_' + iRow_Str, '', sStoreQty);
    }
    else if (sVPOType == "31_0" || sVPOType == "31_1") {
        Mat_Qty = GetValueByID('txtItemQty_I_' + iRow_Str);
        SetValueByID('txtIssuePlace_' + iRow_Str, '', sStoreDS);
        SetValueByID('hdIssuePlace_' + iRow_Str, '', sStoreID);
        SetValueByID('hdMat_InHandStock_' + iRow_Str, '', sStoreQty);
    }

    STKDIV.innerHTML = "In Hand Stock:" + sStoreQty + "";
    STKDIV.style.color = (getNumeric(Mat_Qty) <= getNumeric(sStoreQty) ? 'green' : 'red');
    jsC1Window_Hide("C1Window2");
}
function Add_CheckStockAvalHeader(TblObj, sVal, Type) {
    var i, iWidth, objRow, objCell, aCells, ColLenght;
    // --- Focus on New Row ----------------
    objRow = TblObj.rows[0];
    if (objRow == undefined) {
        objRow = TblObj.insertRow(0);
    }
    objRow.setAttribute('height', '22');

    jsTableClearRows(objRow);

    aCells = sVal.split("|");
    ColLenght = aCells.length;

    for (i = 0; i < ColLenght; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        iWidth = ((i == 4) ? "10%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}
/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::Stock Availbility End:::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/

