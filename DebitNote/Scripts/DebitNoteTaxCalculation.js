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
}

function CommonCalculation(sSectionName) {

    var TotalAmt = 0, TotalTax = 0, TaxCalculate = 0, AdvanceAmt = 0, DueAmt = 0, TotalWithTax = 0;
    var TblObj = GetObjectByID('TBL_' + sSectionName);
    TotalAmt = getNumeric(GetValueByID('txtDtlTotalDNAmount'));
   // AdvanceAmt = getNumeric(GetValueByID('txtAPayment'));

    if (TblObj == null) {
        SetValueByID('txtTotalCost', '', roundfloat(TotalAmt, 2));
        SetValueByID('txtValueTotalAmount', '', roundfloat(TotalAmt, 2));
        return false; 
  }
    var Tr_Index = TblObj.rows.length
    for (var S = 0; S < Tr_Index; S++) {
        var SecCalType = getInteger(GetValueByID('hdSecRuleType_' + sSectionName + '_' + S));
        var SecCalFormula = getNumeric(GetValueByID('SecFormula_' + sSectionName + '_' + S));
        var SecCalValue = getNumeric(GetValueByID('SecValue_' + sSectionName + '_' + S));
        if (getInteger(GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk')) > 0) {
            if (SecCalType < 1) {

                TaxCalculate = TotalAmt * SecCalFormula / 100;
                SetValueByID('SecValue_' + sSectionName + '_' + S, '',roundfloat( TaxCalculate,2));
                TotalTax += TaxCalculate;
            }
            else {
                TotalTax += SecCalValue;
             // SetValueByID('SecValue_' + sSectionName + '_' + S, '',roundfloat( getNumeric(GetValueByID('hdSecValue_' + sSectionName + '_' + S)),2));
            }
        }
        else {
            SetValueByID('SecValue_' + sSectionName + '_' + S, '', 0);
        }
    }

    if (getInteger(GetValueByID('ChkAPayment', 'nchk')) < 1) {
        AdvanceAmt = 0;
    }
    TotalWithTax = roundfloat(getNumeric(TotalTax) + getNumeric(TotalAmt), 2);
    SetValueByID('txtTotalCost', '', roundfloat(TotalAmt, 2));
   // SetValueByID('txtTotalCost', '', roundfloat(TotalAmt, 2));
    SetValueByID('txtVPOTotalTax', '', roundfloat(TotalTax, 2));
    SetValueByID('txtValueTotalAmount', '', roundfloat(TotalWithTax,2));
    DueAmt = getNumeric(TotalWithTax) - getNumeric(AdvanceAmt);
    SetValueByID('txtVPOAdvance', '', roundfloat(AdvanceAmt,2));
    SetValueByID('txtVPODueAmt', '', roundfloat(DueAmt,2));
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

    Section_Add(sSectionName, Sec_ColList, Sec_Heading, 0, 1, '', ArrMain[0], ArrMain[1], ArrMain[2], ArrMain[3], ArrMain[3],0);

}
function Section_SetIndex(sSectionName, iNewIndex) {

    var TblObj = GetObjectByID('TBL_' + sSectionName);

    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    if (iNewIndex >= Tr_index) return;
    if (iNewIndex == Tr_index) return;

    jsTableSelectRow(TblObj, iNewIndex, 1);

}

function Section_Add(sSectionName, Sec_ColList, Sec_Heading, Sec_Mode, Sec_Included, Sec_RowID, Sec_ID, Sec_Name, Sec_RuleType, Sec_RuleValue, Sec_CalculateValue,Sec_intMode) {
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
                Sec_HTML = "<input id='SecFormula_" + sSectionName + "_" + Tr_Index + "' name='SecFormula_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_intMode) > 0) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? "" : getNumeric(Sec_RuleValue)) + "' maxlength='10' class='InputNoBorder questext2' style='width:40px; background-color: transparent; text-align: right' type='text' />";
                if (getInteger(Sec_RuleType) < 1) {
                    Sec_HTML += "<span class='questext2'>&nbsp;%</span>";
                }
                else {
                    Sec_HTML += "<span class='questext2'>Enter Amount</span>";
                }
                break;
            case 4:
                Sec_HTML = "<input id='SecValue_" + sSectionName + "_" + Tr_Index + "' name='SecValue_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) < 1) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? getNumeric(Sec_CalculateValue) : "") + "' maxlength='10' class='InputNoBorder questext2' style='width:100px; background-color: transparent; text-align: right' type='text' />";
                Sec_HTML += "<input id='hdSecValue_" + sSectionName + "_" + Tr_Index + "' name='hdSecValue_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) < 1) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? getNumeric(Sec_CalculateValue) : "") + "' maxlength='10' class='InputNoBorder questext2' style='width:100px; background-color: transparent; text-align: right' type='hidden' />";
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

    if (TblObj == null) { return true; }
    var Tr_Index = TblObj.rows.length
    for (var S = 0; S < Tr_Index; S++) {
       // if (GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk') != 0) {
            Sec_Output += (IsBlank(Sec_Output) ? "" : "|");
            Sec_Output += GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk');
            if (GetValueByID('hdSecRowID_' + sSectionName + '_' + S) != '') {
                Sec_Output += Sec_Seperate + GetValueByID('hdSecRowID_' + sSectionName + '_' + S);
            }
            else {
                Sec_Output += Sec_Seperate + S;
            }
            Sec_Output += Sec_Seperate + GetValueByID('hdSecID_' + sSectionName + '_' + S);
            Sec_Output += Sec_Seperate + GetValueByID('hdSecRuleType_' + sSectionName + '_' + S);
            Sec_Output += Sec_Seperate + GetValueByID('SecFormula_' + sSectionName + '_' + S);
            Sec_Output += Sec_Seperate + GetValueByID('SecValue_' + sSectionName + '_' + S);
        //}
    }
    SetValueByID('hdSave_' + sSectionName, '', Sec_Output);
    return true;
} 

//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation End::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::Taxes Calaculation End::::::::::::::::::::::::::::::::::::::::::::::://
