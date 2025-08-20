<%@ Page Language="VB" AutoEventWireup="false" EnableEventValidation="false" CodeFile="DebitNoteEntry.aspx.vb"
    Inherits="BuyerEaseBH.DebitNoteEntry" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/jscript" language="javascript">

function jsCalculateTotalAmt(iRow) {
        var orderQty, sorderQty, itemPrice, sitemPrice, totalAmt, totalAmtID;
        sorderQty = GetValueByID('txtInvoiceQty_' + iRow);
        orderQty = sorderQty.replace(',', '');
        sitemPrice = GetValueByID('txtInvoicePrice_' + iRow);
        itemPrice = sitemPrice.replace(',', '');
        totalAmt = orderQty * itemPrice;
        totalAmtID = 'txtTotalAmt_' + iRow
        SetValueByID(totalAmtID, '', totalAmt.toFixed(2));
        CalcTotalCalcDNAmount();
        CalculateAmount();
       // CommonCalculation('VPODebitNoteCalculation');
        //jsCheck(iRow);
    }    

function ShowPOItemDetails(jInvHdrID, jAct)
        {
            var objTRPODtlRow;
            objTRPODtlRow = eval('document.all.trPODtlRow'+jInvHdrID);

            if(objTRPODtlRow == null) return;
            if(jAct < 0) jAct = objTRPODtlRow.style.display == 'none' ? 1 : 0;
            objTRPODtlRow.style.display = ((jAct > 0) ? '' : 'none');
        }
	//-------- Settle Claims --------------------------------------------------------//
	function SelectClaimSettle_Help(jDNDtlID)
	    {
		    var strsearch = " CustomerID='<%=dtHdr.rows(0).Item("AssoID")%>'";
            strsearch += " And ClaimHdr.pRowID not in (Select ClaimBHAdjustDtl.ClaimHdrID From ClaimBHAdjustDtl Where ClaimBHAdjustDtl.ClaimHdrID = ClaimHdr.pRowID And ClaimBHAdjustDtl.DNDtlID = '" + jDNDtlID + "') ";
            document.Form1.txtSelectClaimSettleDNDtlID.value = jDNDtlID;
		    window.open("../helps/HelpForm.aspx?HelpNo=280&IdField=txtSelectClaimSettleID&TextField=txtSelectClaimSettleText&TextAlso=T&SearchOn="+strsearch,"_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
	    }
    function SelectClaimSettle_Add()
	    {
	        if(IsBlank(document.Form1.txtSelectClaimSettleDNDtlID.value) || IsBlank(document.Form1.txtSelectClaimSettleText.value)) return;
            var sDNDtlID, sClaimHdrID, sClaimHdrNo;

	        sClaimHdrNo = strTrans(document.Form1.txtSelectClaimSettleText.value,'//','/');
	        sClaimHdrID = strTrans(document.Form1.txtSelectClaimSettleID.value,'//','/');
            sDNDtlID = document.Form1.txtSelectClaimSettleDNDtlID.value;

	        document.Form1.txtSelectClaimSettleText.value = "";
	        document.Form1.txtSelectClaimSettleID.value = "";
	        document.Form1.txtSelectClaimSettleDNDtlID.value = "";

            CallForm('CLM',sClaimHdrID,sDNDtlID);
        }

	//-------------------------------------------------------------------------------//

	//-------- Currency Conversion --------------------------------------------------//
	    function SetCurrConvCaption()
	        {
	            if(document.all.ancConvRate != null)
	            document.all.ancConvRate.innerHTML = 'Conv. To ' + allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text);
	        }
		
        function GetDNCurrencyID(){
            var strDNCurrencyID;
            if(document.Form1.cboCurrency != null)
                strDNCurrencyID = document.Form1.cboCurrency.value;
            else strDNCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
            return strDNCurrencyID;
        }

        function FeedCurrencyConversion()
            {
                if(document.Form1.chkInvoice == null) return;

                var strDNCurrencyID='', strDNCurrencyDs='', strCurrencyIDs='', strAllCurrencyString='';
                if(document.Form1.cboCurrency != null)
                        {
                            strDNCurrencyID = document.Form1.cboCurrency.value;
                            strDNCurrencyDs = allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text);
                        }
                    else
                        {
                            strDNCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
                            strDNCurrencyDs = '<%=Trim(cboCurrency.SelectedItem.Text)%>';
                        }
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && getNumeric(document.Form1.txtDtlRecdTD.value) <= 0 && !IsBlank(document.Form1.txtDtlCurrencyID.value) && document.Form1.txtDtlCurrencyID.value != strDNCurrencyID)
                                {
                                    if( strCurrencyIDs.indexOf(document.Form1.txtDtlCurrencyID.value) < 0)
                                        {
                                            strCurrencyIDs += '|' + document.Form1.txtDtlCurrencyID.value;
                                            strAllCurrencyString += ( IsBlank(strAllCurrencyString) ? '' : '|' )
                                                + document.Form1.txtDtlCurrencyID.value 
                                                +'~'+ document.Form1.txtDtlCurrencyDescr.value
                                                +'~'+ document.Form1.txtDtlCurrConv.value;
                                        }
                                }
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked && getNumeric(document.Form1.txtDtlRecdTD[i].value) <= 0 && !IsBlank(document.Form1.txtDtlCurrencyID[i].value) && document.Form1.txtDtlCurrencyID[i].value != strDNCurrencyID)
                                        {
                                            if( strCurrencyIDs.indexOf(document.Form1.txtDtlCurrencyID[i].value) < 0)
                                                {
                                                    strCurrencyIDs += '|' + document.Form1.txtDtlCurrencyID[i].value;
                                                    strAllCurrencyString += ( IsBlank(strAllCurrencyString) ? '' : '|' )
                                                        + document.Form1.txtDtlCurrencyID[i].value 
                                                        +'~'+ document.Form1.txtDtlCurrencyDescr[i].value
                                                        +'~'+ document.Form1.txtDtlCurrConv[i].value;
                                                }
                                        }
                                }
                        }
                if(IsBlank(strAllCurrencyString)) return;
                    
                strDNCurrencyDs = strTrans(strTrans(strTrans(strDNCurrencyDs,"€","__E__"),"¥","__Y__"),"£","__P__");
                strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString,"€","__E__"),"¥","__Y__"),"£","__P__");
                strDNCurrencyDs = strDNCurrencyID +'~'+ strDNCurrencyDs;

                jsC1Window_Show(jRootPath + '/DebitNote/CurrencyConv.aspx?OptionID=<%=strOptionID%>&HdrCurrency='+strDNCurrencyDs+'&DtlCurrency='+strAllCurrencyString+'&intMode=<%=intMode%>&ReturnField=hdSetCurrConvCaption&PostActionButton=btnSetCurrConvCaption_OnSelected', 'Currency Conversion(s)', 1, false, false, 300, 200);

                //strAllCurrencyString = window.showModalDialog('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DebitNote/CurrencyConv.aspx?OptionID=<%=strOptionID%>&HdrCurrency='+strDNCurrencyDs+'&DtlCurrency='+strAllCurrencyString+'&intMode=<%=intMode%>',"windFCR",'dialogWidth:25;dialogHeight:12;scroll:yes; resizable:yes;edge:sunken;status:yes;');
               
            }

	    function SetCurrConvCaption_OnSelected() {
                var strAllCurrencyString = GetValueByID('hdSetCurrConvCaption');
                if(IsBlank(strAllCurrencyString)) return;
                    strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString,"__E__","€"),"__Y__","¥"),"__P__","£");
                SetCurrConvRate(GetDNCurrencyID(), strAllCurrencyString);
        }

	    function SetCurrConvRate(jHdrCurrID, jAllCurrStr)
	        {
                var i, jConvRate=0, jTotalCalc=0, jTotal=0;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && getNumeric(document.Form1.txtDtlRecdTD.value) <= 0 && allTrim(document.Form1.txtDtlCurrencyID.value) != allTrim(jHdrCurrID) )
                                {
                                    jConvRate = GetCurrencyConversionRate(document.Form1.txtDtlCurrencyID.value, jAllCurrStr);
                                    if(jConvRate>0)
                                        {
                                            document.Form1.txtDtlCurrConv.value = jConvRate;
                                            document.Form1.txtDtlCalcDNAmount.value = roundfloat(document.Form1.txtDtlCommissionAmount.value * jConvRate, 2);
                                            if(document.Form1.chkAutoCompute.checked || getNumeric(document.Form1.txtDtlDNAmount.value) <= 0)
                                                document.Form1.txtDtlDNAmount.value = document.Form1.txtDtlCalcDNAmount.value;

                                            jTotalCalc += getNumeric(document.Form1.txtDtlCalcDNAmount.value);
                                            jTotal += getNumeric(document.Form1.txtDtlDNAmount.value);
                                        }
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked && getNumeric(document.Form1.txtDtlRecdTD[i].value) <= 0 && allTrim(document.Form1.txtDtlCurrencyID[i].value) != allTrim(jHdrCurrID) )
                                        {
                                            jConvRate = GetCurrencyConversionRate(document.Form1.txtDtlCurrencyID[i].value, jAllCurrStr);
                                            if(jConvRate>0)
                                                {
                                                    document.Form1.txtDtlCurrConv[i].value = jConvRate;
                                                    document.Form1.txtDtlCalcDNAmount[i].value = roundfloat(document.Form1.txtDtlCommissionAmount[i].value * jConvRate, 2);
                                                    if(document.Form1.chkAutoCompute.checked || getNumeric(document.Form1.txtDtlDNAmount[i].value) <= 0)
                                                        document.Form1.txtDtlDNAmount[i].value = document.Form1.txtDtlCalcDNAmount[i].value;

                                                    jTotalCalc += getNumeric(document.Form1.txtDtlCalcDNAmount[i].value);
                                                    jTotal += getNumeric(document.Form1.txtDtlDNAmount[i].value);
                                                }
                                        }
                                }
                        }
                jTotalCalc =  getNumeric(jTotalCalc) + getNumeric(jCommissionComputed);
                document.Form1.txtDtlTotalCalcDNAmount.value = jTotalCalc;
                
                jTotal =  getNumeric(jTotal) + getNumeric(jCommissionTotal);
                document.Form1.txtDtlTotalDNAmount.value = jTotal;
                document.Form1.txtDNAmount.value = jTotal;
                CommonCalculation('DEBITNOTEENTRY');
            }
	    function GetCurrencyConversionRate(jCurrID, jCurrStr)
	        {
	            var i, jConv, aCurr=jCurrStr.split('|');
                for(i=0;i<aCurr.length;i++ )
                    {
                        var aRow = aCurr[i].split("~");
                        if(aRow.length > 2 && allTrim(aRow[0]) == allTrim(jCurrID) )
                            {
                                jConv = getNumeric(aRow[2]);
                                if(jConv<=0) jConv = 1;
                                return jConv;
                            }
                      }
                return -1;
            }

	    function GetCurrencyConversionRateFromOtherInvoices(jCurrID, jIdx)
	        {
                var i;
                if(document.Form1.chkInvoice == null || document.Form1.chkInvoice.length == null) return -1;
                
                for(i=0;i<document.Form1.chkInvoice.length;i++)
                    {
                        if(i != jIdx && document.Form1.chkInvoice[i].checked && allTrim(document.Form1.txtDtlCurrencyID[i].value) == allTrim(jCurrID) )
                            {
                                jConvRate = getNumeric(document.Form1.txtDtlCurrConv[i].value);
                                if(jConvRate>0) return jConvRate;
                            }
                    }
                return -1;
            }
            
	    function FetchCurrConvRate(jCurrID, jIdx)
	        {
                var strDNCurrencyID='', jConvRate=-1;
                // ---- Get Debit Note Currency ----------------------------------------------
                if(document.Form1.cboCurrency != null)
                            strDNCurrencyID = document.Form1.cboCurrency.value;
                    else strDNCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
                if(allTrim(jCurrID) == allTrim(strDNCurrencyID) ) return 1;
                // ---------------------------------------------------------------------------
                
                // ---- Get Conv Rate for the other Invoices in this Debit Note --------------
                jConvRate = GetCurrencyConversionRateFromOtherInvoices(jCurrID, jIdx);
                if(jConvRate > 0) return jConvRate;
                // ---------------------------------------------------------------------------

                // ---- Use AJAX to get Conv Rate from other Debit Notes ---------------------
                var jReturnValue = DebitNoteEntry.GetCurrencyConversionRate(jCurrID, strDNCurrencyID);
				jConvRate = getNumeric(jReturnValue.value);
                if(jConvRate > 0) return jConvRate;
                // ---------------------------------------------------------------------------
                return 1;
            }

	//-------- Select Invoices ------------------------------------------------------//
        function SelectAllInvoice()
            {
                var i;

                if(document.Form1.chkInvoice == null) return;

                if(document.Form1.chkInvoice.length == null) {
                                if(!document.Form1.chkInvoice.disabled) {
                                        document.Form1.chkInvoice.checked = document.Form1.chkAllInvoice.checked;
                                        SelectInvoice(0);
                                    }
                    }
                    else {
                        for(i=0;i<document.Form1.chkInvoice.length;i++) {
                                if(!document.Form1.chkInvoice[i].disabled) {
                                        document.Form1.chkInvoice[i].checked = document.Form1.chkAllInvoice.checked;
                                        SelectInvoice(i);
                                    }
                            }
                    }
                    CalcTotalCalcDNAmount();
            }
        function SelectInvoice(jIdx)
            {
                var IsSelected=false;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            IsSelected = document.Form1.chkInvoice.checked;
                            document.Form1.txtDtlCurrConv.style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlCalcDNAmount.style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlDNAmount.style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlRecdTD.style.visibility = (IsSelected ? '' : 'hidden');
                            if(document.all.imgClaimSettleAdd != null)
                            document.all.imgClaimSettleAdd.style.visibility = (IsSelected && !IsBlank(document.Form1.txtDtlRowID.value) ? '' : 'hidden');
                            if(IsSelected)
                                {
                                <%If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~11")) > 0 Then %>
                                    document.Form1.txtDtlCurrConv.value = document.Form1.hdCurrConv.value;
                                <%Else %>
                                    document.Form1.txtDtlCurrConv.value = FetchCurrConvRate( document.Form1.txtDtlCurrencyID.value, jIdx);
                                <%End If %>

                                    document.Form1.txtDtlCalcDNAmount.value = roundfloat(getNumeric(document.Form1.txtDtlCommissionAmount.value) * getNumeric(document.Form1.txtDtlCurrConv.value), 2);
                                    <% If CommonFxn.GetValidationValue("111") > 0 Then%>
                                        document.Form1.txtDtlCalcDNAmount.value = roundfloat(getNumeric((document.Form1.txtDtlCalcDNAmount.value * document.Form1.hdDivPage.value) / 100), 2);
                                    <%End If %>
                                    document.Form1.txtDtlDNAmount.value = document.Form1.txtDtlCalcDNAmount.value;
                                }
                        }
                    else
                        {
                            IsSelected = document.Form1.chkInvoice[jIdx].checked;
                            document.Form1.txtDtlCurrConv[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlCalcDNAmount[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlDNAmount[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                            document.Form1.txtDtlRecdTD[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                            if(document.all.imgClaimSettleAdd != null && document.all.imgClaimSettleAdd[jIdx] != null)
                            document.all.imgClaimSettleAdd[jIdx].style.visibility = (IsSelected && !IsBlank(document.Form1.txtDtlRowID[jIdx].value) ? '' : 'hidden');
                            if(IsSelected)
                                {
                                    <%If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~11")) > 0 Then %>
                                        document.Form1.txtDtlCurrConv[jIdx].value = document.Form1.hdCurrConv[jIdx].value;
                                    <%Else %>
                                        document.Form1.txtDtlCurrConv[jIdx].value = FetchCurrConvRate( document.Form1.txtDtlCurrencyID[jIdx].value, jIdx);
                                    <%End If %>

                                    document.Form1.txtDtlCalcDNAmount[jIdx].value = roundfloat(getNumeric(document.Form1.txtDtlCommissionAmount[jIdx].value) * getNumeric(document.Form1.txtDtlCurrConv[jIdx].value), 2);
                                    
                                    <% If CommonFxn.GetValidationValue("111") > 0 Then%>
                                        document.Form1.txtDtlCalcDNAmount[jIdx].value = roundfloat(getNumeric((document.Form1.txtDtlCalcDNAmount[jIdx].value * document.Form1.hdDivPage[jIdx].value) / 100), 2);
                                    <%End If %>
                                    
                                    document.Form1.txtDtlDNAmount[jIdx].value = document.Form1.txtDtlCalcDNAmount[jIdx].value;
                                }
                        }
                CommonCalculation('DEBITNOTEENTRY');
                CalcTotalCalcDNAmount();
            }


        function AutoComputeCommission()
            {
                var i, IsSelected = document.Form1.chkAutoCompute.checked;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(getNumeric(document.Form1.txtDtlRecdTD.value) <= 0)
                                {
                                    document.Form1.txtDtlDNAmount.readOnly = document.Form1.chkAutoCompute.checked;
                                    if(document.Form1.chkAutoCompute.checked && document.Form1.chkInvoice.checked)
                                        {
                                            document.Form1.txtDtlDNAmount.value = document.Form1.txtDtlCalcDNAmount.value;
                                        }
                                        else
                                        {
                                         document.Form1.txtDtlDNAmount.value = 0;
                                        }
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(getNumeric(document.Form1.txtDtlRecdTD[i].value) <= 0)
                                        {
                                            document.Form1.txtDtlDNAmount[i].readOnly = document.Form1.chkAutoCompute.checked;
                                            if(document.Form1.chkAutoCompute.checked && document.Form1.chkInvoice[i].checked)
                                                {
                                                    document.Form1.txtDtlDNAmount[i].value = document.Form1.txtDtlCalcDNAmount[i].value;
                                                }
                                                else{
                                                 document.Form1.txtDtlDNAmount[i].value =0;
                                                }
                                        }
                                }
                        }
            CalcTotalCalcDNAmount();
        }


        function CalcTotalCalcDNAmount()
            {
                var i, jTotalCalc=0, jTotal=0;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked)
                                {
                                    document.Form1.txtDtlDNAmount.value = getNumeric(document.Form1.txtDtlDNAmount.value);
                                    if(getNumeric(document.Form1.txtDtlDNAmount.value)<=0)
                                        document.Form1.txtDtlDNAmount.value = document.Form1.txtDtlCalcDNAmount.value;
                                    jTotalCalc += getNumeric(document.Form1.txtDtlCalcDNAmount.value);
                                    jTotal += getNumeric(document.Form1.txtDtlDNAmount.value);
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked)
                                        {
                                            document.Form1.txtDtlDNAmount[i].value = getNumeric(document.Form1.txtDtlDNAmount[i].value);
                                            if(getNumeric(document.Form1.txtDtlDNAmount[i].value)<=0)
                                                document.Form1.txtDtlDNAmount[i].value = document.Form1.txtDtlDNAmount[i].value;
                                            jTotalCalc += getNumeric(document.Form1.txtDtlCalcDNAmount[i].value);
                                            jTotal += getNumeric(document.Form1.txtDtlDNAmount[i].value);
                                        }
                                }
                        }
                       CalculateAmount();
                       var x1=document.getElementById('txtTotalCost').value;
            jTotalCalc = roundfloat(jTotalCalc,2);
            jTotal = roundfloat(jTotal,2);
            jTotalCalc =  getNumeric(jTotalCalc) + getNumeric(jCommissionComputed);
            document.Form1.txtDtlTotalCalcDNAmount.value =roundfloat( jTotalCalc,2);
             jTotal =  getNumeric(jTotal) + getNumeric(jCommissionTotal);
             <%if blnCommissionSetting Then%>
             //Penalty
             jTotal = getNumeric(jTotal) + getNumeric((jTotal * getNumeric(GetValueByID('txtPenalty'))) / 100);
             <%End If %>
             document.Form1.txtDtlTotalDNAmount.value = roundfloat(jTotal,2);
            document.Form1.txtDNAmount.value = roundfloat(jTotal,2);
            CommonCalculation('DEBITNOTEENTRY');
            if(document.Form1.cboCurrency != null)
                document.Form1.cboCurrency.disabled = jTotal > 0;
        }




	//-------- Save Debit Note ------------------------------------------------------//
        function callSubmit(checkInvoice)
            {  
var SectionName='DEBITNOTEENTRY';                
<%If CommonFxn.CodeGenerationLogic.IsFeedable("81") Then %>
                if(IsBlank(document.Form1.txtDNNo.value) && checkInvoice)
                    { 
                      alert("Please specify <%=strDNNoCaption%> number.")
                      document.Form1.txtDNNo.focus();
                      return false;
                    }
                    
                <%End If %>
<% If blnDueDateMandatory Then %>
     if(IsBlank(document.Form1.txtDNDueDt.value) && checkInvoice)
                    { 
                      alert("Please specify Due date.")
                      document.Form1.txtDNDueDt.focus();
                      return false;
                    }
 <%End If %>
                if(IsBlank(document.Form1.txtDNDt.value) && checkInvoice)
                    { 
                      alert("Please specify <%=strDNNoCaption%> date.")
                      document.Form1.txtDNDt.focus();
                      return false;
                    }
               if(document.Form1.cboCurrency!=null)
                 document.Form1.hdCurrencyID.value =document.Form1.cboCurrency.value;  
                if (!SaveDebitDetails(checkInvoice)) return false;
  if (! Section_Save(SectionName, 1) ) {
           return false;
}
                return true;
            }    
            
        function SaveDebitDetails(checkInvoice)
            {
                var i, jSelectedCount=0, strAllInvoicesString='';

                if (document.Form1.chkInvoice == null) return false;

                if(document.Form1.chkInvoice.length == null)
                        {
                       
                            if(document.Form1.chkInvoice.checked && getNumeric(document.Form1.txtDtlDNAmount.value) > 0)
                                jSelectedCount += 1;
                            strAllInvoicesString = document.Form1.txtDtlRowID.value
                                + '|' + document.Form1.txtDtlInvID.value
                                + '|' + document.Form1.txtDtlCurrConv.value
                                + '|' + document.Form1.txtDtlCalcDNAmount.value
                                + '|' + document.Form1.txtDtlDNAmount.value
                                + '|' + ( (document.Form1.chkInvoice.checked) ? 1 : 0); 
                        }
                    else
                        { 
                        
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                
		                            if(document.Form1.chkInvoice[i].checked && getNumeric(document.Form1.txtDtlDNAmount[i].value) > 0)
		                                jSelectedCount += 1;
		                            strAllInvoicesString += ( IsBlank(strAllInvoicesString) ? "" : "~")
		                                + document.Form1.txtDtlRowID[i].value
		                                + '|' + document.Form1.txtDtlInvID[i].value
		                                + '|' + document.Form1.txtDtlCurrConv[i].value
		                                + '|' + document.Form1.txtDtlCalcDNAmount[i].value
		                                + '|' + document.Form1.txtDtlDNAmount[i].value
		                                + '|' + ( (document.Form1.chkInvoice[i].checked) ? 1 : 0); 
                                }
                               
                        }
//                        if(checkInvoice)
//                        {
                            if(jSelectedCount < 1)
                                {
                                      document.Form1.hdSelectedInvoice.value = 0;
//                                    alert("Please select at least ONE invoice.")
//                                    return false;
                                }
                                else
                                {
                                      document.Form1.hdSelectedInvoice.value = 1;
                                }
//                        }
                document.Form1.hdSaveInvDtl.value = strAllInvoicesString;
              	return true; 	
            }
	//-------------------------------------------------------------------------------//

	//-------------------------------------------------------------------------------//
        function CallForm(jGenID,jRowID, jType, jType2)
	        {
		        switch (jGenID) 
                {
		            case 'ASSO' :     // Customer or Vendor
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+ jType +"&AssoType=04&AssoID="+ jRowID +"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    				        break;
    		        case 'BPO':
				            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
				            break;	           	
    		        case 'POI':
				            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
				            break;	           	
    		        case 'INVENT' :     // Invoice Entry
    				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
    				        break;				
		            case 'AWB':
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionID=301034000&HdrID="+jRowID+"&pRowID="+jType+"");
				            break;
		            case 'VESSEL':
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
				            break;
	                case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                            
    				        break;
    		        case 'ENCL':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
    				        break;	
//    				case 'DNSHEET':       //  Generate DN Crystal Report
//    		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jGenID+"");
//    				        break;			
            		case 'CLMNAV' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimNav.aspx?OptionID=301042000&SelectDNDtlID="+jRowID+"&Mode=2&Param=");
            				break;
            		case 'CLM' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionID=301042000&pRowID="+jRowID+"&AddDNDtlID="+jType+"&Mode=2&Param=");
            				break;
            		case 'REPORT':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx?ParamInfo="+jRowID+"&OptionID="+jType2+"&setDefValue="+jType+"|&SetText=&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
            				break;
    			    default:     // Invoice Entry
    				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
			    }
     	    	return;       
            }
    function OpenDebitNoteReport(jRptType, jRowID, jOpenMode)
        {
            switch (jOpenMode) {
             case 4: 
                       // case 4: Report Viewer
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jRptType+"");
                        break; 
                case 3:         // Column Picker
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&OpenMode=1&rptType="+jRptType+""); //,"_blank","toolbars=no, status=yes, scrollbars=yes");
                        break;
                case 2:         // Report Entry
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/FieldPicker.aspx?OptionID=<%=strOptionID%>&RepID="+jRptType+"&SearchID=&SearchText=&setDefValue=&SetText=&MoreCriteria=&GoToWithID="+jRowID+""); //,"_blank","toolbars=no, status=yes, scrollbars=yes");
                        break;
                case 1:         // Report Entry
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&rptType="+jRptType+"");
                        break;                
                default:            // case 0: Report Viewer
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jRptType+"");
                        break;
            }
        }


	//-------------------------------------------------------------------------------//
	    function Close()
		    {
			    window.close();
		    }

		function pLoad()
		    {
		        if(document.Form1.cboCurrency != null)
		        {
		            <%
		                If Trim(dtHdr.rows(0).Item("CurrencyID")) <> "" Then
		                    Response.Write("document.Form1.cboCurrency.value = '" & Trim(dtHdr.rows(0).Item("CurrencyID")) & "';" & vbNewLine)
		                End If
		            %>
		            SetCurrConvCaption();
		        }  

		        if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.btnSearchGo.click();
                if(<%=Iif(blnRefreshMe,1,0)%>==1) window.document.Form1.btnPageReload.click();

		        if(<%=intCloseMe%>==1) Close();
                 <%If Not Page.IsPostBack Then%>
                    //	jsSetWindowPosition(940, screen.availHeight-20, true);
			    <%End If%>
		    }  
            
//  Scrip Add by vinay Rai to Updaloa xls File
function UploadFile() {

                if (!IsBlank(document.Form1.inpfileup.value))
                    document.Form1.btnUpload.click();

            }
            function DNViewFile(jFileName) {
                if(confirm('This shall download the file.\n\nPlease Confirm?'))
                    window.open(jFileName);
            }
              function AutoSelect()
              {
              for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                              
		                            if(document.Form1.chkInvoice[i].checked){SelectInvoice(i);}       
                                }
              }
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellpadding="2" cellspacing="0" width="100%" border="0">
        <% 
            'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageHeader("DebitNoteEntry", False, False, 6, 1, strDNNoCaption, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        <tr style="visibility: hidden; height: 0px;">
            <td nowrap align="left" colspan="6">
            </td>
            <td nowrap align="right">
                <input id='btnUpload' style='width: 0px; height: 0px; visibility: hidden' type='submit'
                    value='Upload' name='btnUpload' runat='server' />
            </td>
        </tr>
        <tr height='26'>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                &nbsp;
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
                <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 0px; height: 20px; visibility: hidden"
                    tabindex='72' />
                <input type="submit" id="btnHold" name="btnHold" value="Hold" runat="server" class="InputButtonBorder XXSmall"
                    style="width: 0px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnClose" name="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall"
                    style="width: 0px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 0px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnBreak" name="btnBreak" value="Break" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnRework" name="btnRework" value="Rework" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server"
                    style="display: none; width: 0; height: 0" />
                <input type="submit" name="btnSubmitPaging" id="btnSubmitPaging" value="Update" runat="server"
                    class="InputButtonBorder XXSmall" style="display: none; width: 0; height: 0" />
            </td>
            <td align="right" colspan="1" class="BorderBottom" >                
            </td>
            <td colspan="4" align="right" style="width: 50%; height: 20px;" class="BorderBottom" nowrap>
                <div style="float:right; padding-right:5px;">
                    <cc1:C1Menu ID="C1MenuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                        CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                        VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
                </div>
            </td>
        </tr>
        <!----- Associate,BankID, Debit Note No ----------------------->
        <tr>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("AssociateTypeName")) & "&nbsp;")
                %>
            </td>
            <td colspan="1" width="38%" align="left" valign="middle" class="BorderBottom questext2">
                <%
                    Response.Write("<a class='questext'  href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssoID") & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssociateTypeID") & Chr(34) & ")'>")
                    Response.Write("" & Replace(dtHdr.Rows(0).Item("AssoName"), "'", "&#39;") & "</a>&nbsp;")
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;Bank&nbsp;")
                %>
            </td>
            <td colspan="1" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboBank" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboBank.Visible Or Not cboBank.Enabled) And cboBank.Items.Count > 0 Then
                        Response.Write("" & cboBank.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;<%=strDNNoCaption & " No.&nbsp;" & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("81"), "<sup>*</sup>", "")%>&nbsp;
            </td>
            <td width="28%" colspan="2" align="left" valign="middle" class="BorderBottom questext2">
                <%
                    Response.Write("<input type='text' id='txtDNNo' name='txtDNNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("DNNo"), "'", "&#39;") & "' " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable("81"), "", "readonly") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='5' />")
                %>
            </td>
        </tr>
        <!----- Contact, DN Date ----------------------->
        <tr>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;Bill To&nbsp;")
                %>
            </td>
            <td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboAssoAddress" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboAssoAddress.Visible Or Not cboAssoAddress.Enabled) And cboAssoAddress.Items.Count > 0 Then
                        Response.Write("" & cboAssoAddress.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;" & IIf(strAssoType = "01", "Buyer", "Contact") & "&nbsp;")
                %>
            </td>
            <td colspan="1" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboAssoContact" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboAssoContact.Visible Or Not cboAssoContact.Enabled) And cboAssoContact.Items.Count > 0 Then
                        Response.Write("" & cboAssoContact.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;<%=strDNNoCaption & " Date"%>&nbsp;
            </td>
            <td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtDNDt", "hdDNDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                %>
            </td>
        </tr>
        <!----- DN RefNo, Department, Temp DN ID ----------------------->
        <%If strAssoType = "01" Then%>
        <tr>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                &nbsp;Ref. No.&nbsp;
            </td>
            <td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <%
                    Response.Write("<input type='text' id='txtDNRefNo' name='txtDNRefNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("DNRefNo"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='4' />")
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                &nbsp;Department&nbsp;
            </td>
            <td colspan="1" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboDepartment" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboDepartment.Visible Or Not cboDepartment.Enabled) And cboDepartment.Items.Count > 0 Then
                        Response.Write("" & cboDepartment.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;Temp DN No.&nbsp;
            </td>
            <td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
                <%
                    Response.Write("" & FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("pRowID")), 3) & "&nbsp;")
                %>
            </td>
        </tr>
        <%End If%>
        <!----- Currency, Amount, DN Due Date -------------------->
        <tr>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                &nbsp;Currency&nbsp;
            </td>
            <td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboCurrency" runat="server" Height="22" Width="100%" CssClass="questext2"
                    onchange='SetCurrConvCaption()' TabIndex="4">
                </asp:DropDownList>
                <%
                    If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
                        Response.Write("" & cboCurrency.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;Commission Amount&nbsp;
            </td>
            <td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
                <%
                    Response.Write("<input type='text' id='txtDNAmount' name='txtDNAmount' value='" & Format(dtHdr.Rows(0).Item("DNAmount"), "##0.00") & "' readonly class='InputNoBorder questext2' style='width:120px;text-align:right' TabIndex='6' />")
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;Due Date&nbsp;
            </td>
            <td width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtDNDueDt", "hdDNDueDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDueDt")), , intMode > 0, False, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                %>
            </td>
            <!--td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Received-T-D&nbsp;</td>
				<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
				    <%
	    	            Response.Write("<input type='text' id='txtReceivedTD' name='txtReceivedTD' value='" & Format(dtHdr.Rows(0).Item("ReceivedTD"), "##0.00") & "' readonly class='InputNoBorder questext2' style='width:120px;text-align:right' TabIndex='6' />")
				    %>
				</td-->
        </tr>

        <!---------------------- Finance Officer ------------------------>
        <% If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "038") Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "040") Then%>  <!-- Checked option Id 040 for the East End option for Ship To on 12-05-2018 by Anoop  -->
            <tr>
            <% If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "038") Then%>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;Finance Officer&nbsp;")
                %>
            </td>
              <td colspan="1" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboFinanceOfficer" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboFinanceOfficer.Visible Or Not cboFinanceOfficer.Enabled) And cboFinanceOfficer.Items.Count > 0 Then
                        Response.Write("" & cboFinanceOfficer.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <% End If%>
            <!---------------------- Ship To ------------------------>
             <% If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "040") Then%>
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                &nbsp;Ship To&nbsp;
            </td>
            <td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="cboShipTo" runat="server" Height="22" Width="100%" CssClass="questext2"
                   TabIndex="4">
                </asp:DropDownList>
                <%
                    If Not cboShipTo.Visible And cboShipTo.Items.Count > 0 Then
                        Response.Write("" & cboShipTo.SelectedItem.Text & "&nbsp;")
                    End If

                %>
            </td>
             <% End If%>
          <%--  <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <%
                    Response.Write("&nbsp;" & IIf(strAssoType = "01", "Buyer", "Contact") & "&nbsp;")
                %>
            </td>
            <td colspan="1" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                <asp:DropDownList ID="DropDownList2" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If (Not cboAssoContact.Visible Or Not cboAssoContact.Enabled) And cboAssoContact.Items.Count > 0 Then
                        Response.Write("" & cboAssoContact.SelectedItem.Text & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
                &nbsp;<%=strDNNoCaption & " Date"%>&nbsp;
            </td>
            <td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtDNDt", "hdDNDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                %>
            </td>--%>
        </tr>
        <% End If%>
        <% If blnExcelUploadEnable Then%>
        <tr>
            <td nowrap width='100%' nowrap align="right" colspan='7' class='BorderTopSilver BorderBottomSilver BorderRightSilver'>
                <%  If intMode < 2 Then%>
                &nbsp;
                <asp:DropDownList ID="cboUploadFlag" runat="server" Height="22" Width="10%" CssClass="questext2"
                    TabIndex="4">
                    <asp:ListItem Text="Validate Only" Value="0"></asp:ListItem>
                    <asp:ListItem Text="Process" Value="1"></asp:ListItem>
                </asp:DropDownList>
                &nbsp; &nbsp;<input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall"
                    onchange='UploadFile()' style="width: 170px; height: 20px" />&nbsp;&nbsp;
                <%  End If%>
                <% 
                    If Trim(dtHdr.Rows(0).Item("LogFileName")) <> "" Then
                        Dim strAnchorFile As String = "javascript:ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/CommissionNote/Log/" & Trim(dtHdr.Rows(0).Item("LogFileName")) & Chr(34) & ")"
                        Response.Write("<a class='questions' style='font-weight:bold' href='" & strAnchorFile & "'>Log File</a>")
                    Else
                        If (blnisProcessUploded) Then
                            Dim strAnchorFile As String = "javascript:ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/CommissionNote/Log/" & Trim(hdnlogFile.Value) & Chr(34) & ")"
                            Response.Write("<a class='questions' style='font-weight:bold' href='" & strAnchorFile & "'>Error Log</a>")
                        End If
                        If (blntempUploded) Then
                            Dim strAnchorFile As String = "javascript:ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/DnTempLog.xlsx" & Chr(34) & ")"
                            Response.Write("<a class='questions' style='font-weight:bold' href='" & strAnchorFile & "'>Error Log</a>")
                        End If
                    End If%>
            </td>
        </tr>
        <% End If%>
        <tr>
            <td colspan='7' class='FourPX BorderTopSilver'>
                &nbsp;
            </td>
        </tr>
    </table>
    &nbsp;&nbsp;<b>Filter Invoice Details :</b> &nbsp;&nbsp;&nbsp;&nbsp;Master BL&nbsp;
    <%--<asp:DropDownList ID="cboMasterBL" runat="server" Height="22" Width="10%"  AutoPostBack="True" AppendDataBoundItems="true" CssClass="questext2" TabIndex="4">
                    <asp:ListItem Text="--Not Selected--" Value="0"></asp:ListItem>
    </asp:DropDownList>--%>
    <input type="text" id="txtMasterBL" name="txtMasterBL" value="<%=Request("txtMasterBL") %>" class="questext2 Bold" />
    &nbsp;
    <input type="submit" id="btnGo" class="InputButtonBorder XXSmall" runat="server" value="Go" />
    &nbsp;&nbsp;&nbsp;Container No.&nbsp;
    <asp:DropDownList ID="cboContainer" runat="server" Height="22" Width="10%" AutoPostBack="true" AppendDataBoundItems="true" CssClass="questext2" TabIndex="4">
                    <asp:ListItem Text="--Not Selected--" Value="0"></asp:ListItem>
    </asp:DropDownList>
    <% If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~12")) > 0 Then%>
     <input type="submit" id="Submit1" class="InputButtonBorder XXSmall" runat="server" value="Go" />
     <% 
         If (Trim(dtHdr.Rows(0).Item("AssociateTypeID")) = "02") Then
             Response.Write("&nbsp;Select Customer&nbsp;")
         Else
             Response.Write("&nbsp;Select Vendor&nbsp;")
         End If
     %>
    <asp:DropDownList ID="cboAssoName" runat="server" Height="22" Width="10%" AutoPostBack="true" AppendDataBoundItems="true" CssClass="questext2" TabIndex="4">
                    <asp:ListItem Text="--Not Selected--" Value="0"></asp:ListItem>
    </asp:DropDownList>
    <% End If%>
    <%  If (Trim(dtHdr.Rows(0).Item("AssociateTypeID")) = "02") Then
            Response.Write("&nbsp;Select Factory&nbsp;")
            cboFactoryName.Visible = True
        End If%>
     <asp:DropDownList ID="cboFactoryName" runat="server" Height="22" Width="10%" AutoPostBack="true" AppendDataBoundItems="true" CssClass="questext2" TabIndex="4" Visible="false">
                    <asp:ListItem Text="--Not Selected--" Value="0"></asp:ListItem>
    </asp:DropDownList>
    <!--========== Invoice Details  =======================================================================-->
    <%
        DisplayInvoiceDetails()
        ' BuildClientSideScript_TaxCalcultion()	        
        If (blnisProcessUploded) Then
            ScriptManager.RegisterStartupScript(Me, Page.GetType, "Script", "AutoSelect();", True)
        End If
    %>
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>">
        <br />
        <%
            'Taxes Calculation
            DisplayHTMLTaxesCal(strTaxesCalculation)
            'Taxes Calculation
        %>
        <table cellpadding="0" cellspacing="0" width="100%" border="0">
            <!--- Remarks --------------------------------->
            <tr class='silver' height="22">
                <td colspan='2' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>
                    <a id='Remarks' class='questext Bold SmallCaps' href='#Top'>&nbsp;Remarks</a>
                </td>
            </tr>
            <tr>
                <td colspan="2" class="BorderLeftSilver BorderRightSilver BorderBottomSilver" width="100%"
                    valign="Top">
                    <%
                        Response.Write("<textarea id='txtDNRemarks' name='txtDNRemarks'  rows='5' class='inputNoBorder questext2' style='width:99%' " & IIf(intMode > 0, " onblur='javascript:CheckTextAreaLength(this,2000)' ", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("DNRemarks"), "'", "&#039;") & "</textarea>")
                    %>
                </td>
            </tr>
            <tr>
                <td colspan='2' class='NinePx'>
                    &nbsp;
                </td>
            </tr>
            <%  'Apply Header Footer 23June2015(By DK)
                FrontObject.GetPageFooter("DebitNoteEntry", False, False, 1, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
            %>
        </table>
        <input type="hidden" id="hdHdrRowID" name="hdHdrRowID" value='<%= strpRowID %>' />
        <input type="hidden" id="hdSaveInvDtl" name="hdSaveInvDtl" value='' />
        <input type="hidden" id="hdCurrencyID" name="hdCurrencyID" value='<%= Trim(cboCurrency.SelectedValue) %>' />
        <input type="hidden" id="hdSelectedInvoice" name="hdSelectedInvoice" value='' />
        <input type='text' style='height: 0px; width: 0px;' name='txtSelectClaimSettleText'
            id='txtSelectClaimSettleText' onfocus='SelectClaimSettle_Add()' />
        <input type="hidden" id="txtSelectClaimSettleID" name="txtSelectClaimSettleID" value='' />
        <input type="hidden" id="txtSelectClaimSettleDNDtlID" name="txtSelectClaimSettleDNDtlID"
            value='' />
        <input type="hidden" id="hdnlogFile" name="hdnlogFile" runat="server" value='' />
        <input type="hidden" id="hdnFileLogID" name="hdnFileLogID" runat="server" value='' />
        <input type='hidden' id='hdSetCurrConvCaption' name='hdSetCurrConvCaption' value='' />
        <input type='button' id='btnSetCurrConvCaption_OnSelected' name='btnSetCurrConvCaption_OnSelected'
            onclick='SetCurrConvCaption_OnSelected()' style='display: none' />
        <input type='hidden' id='hdSearchPageForString' name='hdSearchPageForString' value='' />
        <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%= intSelectedPage %>' />
        <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%= intPageSize %>' />
        <%--<input type='hidden' id='hdMasterBL_List' name='hdMasterBL_List' value='<%= strMasterBLList %>' />--%>
        <input type='hidden' id='hdContainerList' name='hdContainerList' value='<%= strContainerList %>' />
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
            Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
            ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
            UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        <!-- --------------C1 Window--------------------------------------------------- -->
        <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
            OnEscPressedClose="True">
            <CaptionButtons>
                <CollapseExpandButton Visible="False"></CollapseExpandButton>
                <CloseButton Visible="True"></CloseButton>
                <Icon Visible="False"></Icon>
                <MaximizeButton Visible="False"></MaximizeButton>
                <MinimizeButton Visible="False"></MinimizeButton>
                <PinButton Visible="False"></PinButton>
                <ReloadButton Visible="False"></ReloadButton>
            </CaptionButtons>
        </cw1:C1Window>
        <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
