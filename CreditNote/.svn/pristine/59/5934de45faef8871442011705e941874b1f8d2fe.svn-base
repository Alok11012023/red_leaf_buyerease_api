var SectionTbl = "TaxesCalculation";

function SetCurrConvCaption() {
 var i, jCurrDs = allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text)
    if (document.all.ancCurrCaption != null) {
        if (document.all.ancCurrCaption.length == null) {
            document.all.ancCurrCaption.innerHTML = jCurrDs;
        }
        else {
            for (i = 0; i < document.all.ancCurrCaption.length; i++)
                document.all.ancCurrCaption[i].innerHTML = jCurrDs;
        }
    }
}
function FeedCurrencyConversion() {
    var strRcptCurrencyID = '', strRcptCurrencyDs = '', strCurrencyIDs = '', strAllCurrencyString = '';
    if (document.Form1.cboCurrency != null) {
        strRcptCurrencyID = document.Form1.cboCurrency.value;
        strRcptCurrencyDs = allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text);
    }
    else {
        strRcptCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
        strRcptCurrencyDs = '<%=Trim(cboCurrency.SelectedItem.Text)%>';
    }
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
   
   
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            var sCurrID = GetValueByID('hdCurrID_' + R);
            if (strCurrencyIDs.indexOf(sCurrID) < 0) {
                strCurrencyIDs += '|' + sCurrID;
                strAllCurrencyString += (IsBlank(strAllCurrencyString) ? '' : '|')
                                                + sCurrID
                                                + '~' + GetValueByID('hdCurrDesc_' + R)
                                                + '~' + GetValueByID('TXTUnitConvRate_' + R);
            }
        }


    }
    if (IsBlank(strAllCurrencyString)) return;
    strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString, "€", "__E__"), "¥", "__Y__"), "£", "__P__");
    strRcptCurrencyDs = strTrans(strTrans(strTrans(strRcptCurrencyDs, "€", "__E__"), "¥", "__Y__"), "£", "__P__");
    strRcptCurrencyDs = strRcptCurrencyID + '~' + strRcptCurrencyDs;

    jsC1Window_Show(jRootPath + '/DebitNote/CurrencyConv.aspx?OptionID=<%=strOptionID%>&HdrCurrency=' + strRcptCurrencyDs + '&DtlCurrency=' + strAllCurrencyString + '&intMode=<%=intMode%>&ReturnField=hdSetCurrConvCaption&PostActionButton=btnSetCurrConvCaption_OnSelected', 'Currency Conversion(s)', 1, false, false, 300, 200);
}


function SetCurrConvCaption_OnSelected() {
    var strAllCurrencyString = GetValueByID('hdSetCurrConvCaption');
    if (IsBlank(strAllCurrencyString)) return;

    strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString, "__E__", "€"), "__Y__", "¥"), "__P__", "£");
   
    SetCurrConvRate(GetRcptCurrencyID(), strAllCurrencyString);
}

function SetCurrConvRate(jHdrCurrID, jAllCurrStr) {
    var MainArr, SubArr,ComutedAmt=0;
    MainArr = jAllCurrStr.split('|');
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        var sCurrID = GetValueByID('hdCurrID_' + R);
          if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
              for (var M = 0; M < MainArr.length; M++) {
                  SubArr = MainArr[M].split('~');
                  if (SubArr[0] == sCurrID) {
                      SetValueByID('TXTUnitConvRate_' + R, '', SubArr[2]);
                      ComutedAmt = roundfloat(getNumeric(GetValueByID('hdBalanceToPending_' + R)) * getNumeric(GetValueByID('TXTUnitConvRate_' + R)), 2);
                      SetValueByID('txtDtlComputedAmount_' + R, '', ComutedAmt);

                      if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) {

                          SetValueByID('txtDtlCNAmount_' + R, '', ComutedAmt);


                      }
                      else {
                          SetValueByID('txtDtlCNAmount_' + R, '', ComutedAmt);
                      }


                  } 
              }

        }


    }

    CalculateTotalAdjustAmt();
}

function GetRcptCurrencyID() {
    var strRcptCurrencyID;
    if (document.Form1.cboCurrency != null)
        strRcptCurrencyID = document.Form1.cboCurrency.value;
    else strRcptCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';


    return strRcptCurrencyID;
}

function GetCurrencyConversionRate(jCurrID, jCurrStr) {
    var i, jConv, aCurr = jCurrStr.split('|');
    for (i = 0; i < aCurr.length; i++) {
        var aRow = aCurr[i].split("~");
        if (aRow.length > 2 && allTrim(aRow[0]) == allTrim(jCurrID)) {
            jConv = getNumeric(aRow[2]);
            if (jConv <= 0) jConv = 1;
            return jConv;
        }
    }
    return -1;
}

function OnChkSelect(obj, ID) {
    var GetTValue = getNumeric(GetValueByID('txtCAAmount'));
    var BalanceAmt = getNumeric(GetValueByID('txtDtlComputedAmount_' + ID));
    if (obj.checked) {

        if (BalanceAmt > 0) { SetValueByID('txtDtlCNAmount_' + ID, '', BalanceAmt); }
        else { SetValueByID('txtDtlCNAmount_' + ID, '', '0'); }
    }
    else {
        SetValueByID('txtDtlCNAmount_' + ID, '', 0);
    }

    var GetTotal = GetTotalValue();
    SetValueByID('txtCAAmount', '', GetTotal);
    SetTotalValue();
}

function GetPendingValue(TAmt) {
    var Amt = 0,TValue=0;
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            Amt += getNumeric(GetValueByID('txtDtlCNAmount_' + R));
        }
    }
    TValue = TAmt - Amt;
    if (TValue < 0) {TValue = 0; }
    return TValue;
}


function GetTotalValue() {
    var Amt = 0, TValue = 0;
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            Amt += getNumeric(GetValueByID('txtDtlCNAmount_' + R));
        }
    }
    return Amt;
}

function ValidPayment(ID) {
    var BalanceAmt = getNumeric(GetValueByID('txtDtlComputedAmount_' + ID));
    var CNAMT = getNumeric(GetValueByID('txtDtlCNAmount_' + ID));
    if (CNAMT > BalanceAmt) {
        SetValueByID('txtDtlCNAmount_' + ID, '', BalanceAmt);
        alert('Please enter amount less than or equal to balance amount!');
        return false;
    }
    var GetTotal = GetTotalValue();
    SetValueByID('txtCAAmount', '', GetTotal);
    SetTotalValue();
    return true;
}

function CalculateTotalAdjustAmt() {
    var Amt = 0, TValue = 0,iFlag=0;
    if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) { iFlag = 1; }
  
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            var BalanceAmt = getNumeric(GetValueByID('txtDtlComputedAmount_' + R));
            SetValueByID('txtDtlCNAmount_' + R, '', BalanceAmt);
            Amt += getNumeric(GetValueByID('txtDtlCNAmount_' + R));
        }
        var TA = GetObjectByID('txtDtlCNAmount_' + R);
        if (iFlag > 0) {
            TA.readOnly = true;
        } else { TA.readOnly = false; }
    }
    SetValueByID('txtCAAmount', '', Amt);
    SetTotalValue();
}

function ChkAllList(obj) {
    var GetTValue = getNumeric(GetValueByID('txtCAAmount'));
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    for (var R = 0; R < MaxLength; R++) {
        if (obj.checked) {
            SetValueByID('chkInvoice_' + R, 'nchk', 1);

            var BalanceAmt = getNumeric(GetValueByID('txtDtlComputedAmount_' + R));
            if (getInteger(GetValueByID('chkAdjuctTotalAmt', 'nchk')) > 0) {
                SetValueByID('txtDtlCNAmount_' + R, '', BalanceAmt);
            }
            else {
                SetValueByID('txtDtlCNAmount_' + R, '', '0');
            }
          
        }
        else {
            SetValueByID('chkInvoice_' + R, 'nchk', 0);
            SetValueByID('txtDtlCNAmount_' + R, '', '');
        }
    }
    var GetTotal = GetTotalValue();
    SetValueByID('txtCAAmount', '', GetTotal);
    SetTotalValue();
}


function SetTotalValue() {
    var TotalBal = 0, TotalPayment = 0,UnAdjustAmt=0;
    var MaxLength = getInteger(GetValueByID('hdTotalLength'));
    var GetTValue = getNumeric(GetValueByID('txtCAAmount'));
    for (var R = 0; R < MaxLength; R++) {
        if (getInteger(GetValueByID('chkInvoice_' + R, 'nchk')) > 0) {
            TotalPayment += getNumeric(GetValueByID('txtDtlCNAmount_' + R));
            TotalBal += getNumeric(GetValueByID('txtDtlComputedAmount_' + R));
        }
    }
    UnAdjustAmt = GetTValue - TotalPayment;
    SetValueByID('TxtTotalBalance', '', TotalBal);
    SetValueByID('TxtTotalPayment', '', TotalPayment);
    SetValueByID('txtVPOValue', '', TotalPayment);
    SetValueByID('TxtUnadjustedAmt', '', UnAdjustAmt);
    CommonCalculation(SectionTbl);
  
    if (UnAdjustAmt < 0) { SetAttributeByID('TxtUnadjustedAmt', 'html', 'color', 'red'); }
    else if (UnAdjustAmt > 0) {
        SetAttributeByID('TxtUnadjustedAmt', 'html', 'color', 'green');
    }
    else {
        SetAttributeByID('TxtUnadjustedAmt', 'html', 'color', '');
    }
   
}




//Tax Calculation Start
var VPOTypeTable;
var IsReadOnly=0;
function SetVPOCalculationVar(sTaxSectionName,ReadOnly) {
    SectionTbl = sTaxSectionName;
    IsReadOnly = ReadOnly;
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
                Sec_HTML = "<input id='SecFormula_" + sSectionName + "_" + Tr_Index + "' name='SecFormula_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) > 0 || Sec_Mode>0) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? "" : getNumeric(Sec_RuleValue)) + "' maxlength='10' class='InputNoBorder questext2' style='width:40px; background-color: transparent; text-align: right' type='text' />";
                if (getInteger(Sec_RuleType) < 1) {
                    Sec_HTML += "<span class='questext2'>&nbsp;%</span>";
                }
                else {
                    Sec_HTML += "<span class='questext2'>Enter Amount</span>";
                }
                break;
            case 4:
                Sec_HTML = "<input id='SecValue_" + sSectionName + "_" + Tr_Index + "' name='SecValue_" + sSectionName + "_" + Tr_Index + "' " + ((getInteger(Sec_RuleType) < 1 || Sec_Mode > 0) ? "readonly" : "") + " onchange=javascript:CommonCalculation('" + sSectionName + "') value='" + ((getInteger(Sec_RuleType) > 0) ? getNumeric(Sec_CalculateValue) : "") + "' maxlength='10' class='InputNoBorder questext2' style='width:40px; background-color: transparent; text-align: right' type='text' />";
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
function Section_SetIndex(sSectionName, iNewIndex) {

    var TblObj = GetObjectByID('TBL_' + sSectionName);

    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    if (iNewIndex >= Tr_index) return;
    if (iNewIndex == Tr_index) return;

    jsTableSelectRow(TblObj, iNewIndex, 1);

}
function CommonCalculation(sSectionName) {
    var TotalAmt = 0, TotalTax = 0, TaxCalculate = 0, AdvanceAmt = 0, DueAmt = 0, TotalWithTax = 0;
    var TblObj = GetObjectByID('TBL_' + sSectionName);
    TotalAmt = getNumeric(GetValueByID('txtVPOValue'));
    if (TblObj == null) {  return false; }
    var Tr_Index = TblObj.rows.length;
    for (var S = 0; S < Tr_Index; S++) {
        var SecCalType = getInteger(GetValueByID('hdSecRuleType_' + sSectionName + '_' + S));
        var SecCalFormula = getNumeric(GetValueByID('SecFormula_' + sSectionName + '_' + S));
        var SecCalValue = getNumeric(GetValueByID('SecValue_' + sSectionName + '_' + S));
        if (getInteger(GetValueByID('chkIn_' + sSectionName + '_' + S, 'nchk')) > 0) {
            if (SecCalType < 1) {
                TaxCalculate = TotalAmt * SecCalFormula / 100;

                SetValueByID('SecValue_' + sSectionName + '_' + S, '', roundfloat(TaxCalculate, 2));
                TotalTax += getNumeric(TaxCalculate);
            }
            else {
                SetValueByID('SecValue_' + sSectionName + '_' + S, '', roundfloat(SecCalValue, 2));
                TotalTax += getNumeric(SecCalValue);
            }
        }
    }

    TotalTax = roundfloat(TotalTax, 2)
    TotalWithTax = getNumeric(TotalTax) + getNumeric(TotalAmt);
    SetValueByID('txtVPOTotalTax', '', roundfloat(TotalTax,2));
    SetValueByID('txtValueTotalAmount', '', roundfloat(TotalWithTax,2));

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
//Tax Calculation End