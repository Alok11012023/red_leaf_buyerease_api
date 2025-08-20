<%@ Page Language="VB" AutoEventWireup="false"  EnableEventValidation="false" CodeFile="CommissionReceiptEntry.aspx.vb" Inherits="BuyerEaseBH.CommissionReceiptEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <title>Commission Receipts</title>
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

<body onload="pLoad()" style="margin: 0 0 0 0">
<div runat="server">
		<script type ="text/jscript" language="javascript">

	//-------- Currency Conversion --------------------------------------------------//
	    function SetCurrConvCaption()
	        {
	            var i, jCurrDs = allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text)
	            if(document.all.ancCurrCaption != null)
	                {
	                    if(document.all.ancCurrCaption.length == null)
	                            {
	                                document.all.ancCurrCaption.innerHTML = jCurrDs;
	                            }
	                        else
	                            {
	                                for(i=0;i<document.all.ancCurrCaption.length;i++)
	                                    document.all.ancCurrCaption[i].innerHTML = jCurrDs;
	                            }
	                }
	        }

        function GetRcptCurrencyID(){
            var strRcptCurrencyID;
            if(document.Form1.cboCurrency != null)
                strRcptCurrencyID = document.Form1.cboCurrency.value;
            else strRcptCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
            return strRcptCurrencyID;
        }

        function FeedCurrencyConversion()
            {
                if(document.Form1.chkInvoice == null) return;

                var strRcptCurrencyID='', strRcptCurrencyDs='', strCurrencyIDs='', strAllCurrencyString='';
                if(document.Form1.cboCurrency != null)
                        {
                            strRcptCurrencyID = document.Form1.cboCurrency.value;
                            strRcptCurrencyDs = allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text);
                        }
                    else
                        {
                            strRcptCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
                            strRcptCurrencyDs = '<%=Trim(cboCurrency.SelectedItem.Text)%>';
                        }
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && !IsBlank(document.Form1.txtDtlCurrencyID.value) && document.Form1.txtDtlCurrencyID.value != strRcptCurrencyID)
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
                                    if(document.Form1.chkInvoice[i].checked && !IsBlank(document.Form1.txtDtlCurrencyID[i].value) && document.Form1.txtDtlCurrencyID[i].value != strRcptCurrencyID)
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
                    
                strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString,"€","__E__"),"¥","__Y__"),"£","__P__");
                strRcptCurrencyDs = strTrans(strTrans(strTrans(strRcptCurrencyDs,"€","__E__"),"¥","__Y__"),"£","__P__");
                strRcptCurrencyDs = strRcptCurrencyID +'~'+ strRcptCurrencyDs;

                jsC1Window_Show(jRootPath + '/DebitNote/CurrencyConv.aspx?OptionID=<%=strOptionID%>&HdrCurrency='+strRcptCurrencyDs+'&DtlCurrency='+strAllCurrencyString+'&intMode=<%=intMode%>&ReturnField=hdSetCurrConvCaption&PostActionButton=btnSetCurrConvCaption_OnSelected', 'Currency Conversion(s)', 1, false, false, 300, 200);

                //strAllCurrencyString = window.showModalDialog('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DebitNote/CurrencyConv.aspx?OptionID=<%=strOptionID%>&HdrCurrency='+strRcptCurrencyDs+'&DtlCurrency='+strAllCurrencyString+'&intMode=<%=intMode%>',"windFCR",'dialogWidth:25;dialogHeight:12;scroll:yes; resizable:yes;edge:sunken;status:yes;');
            }

      	    function SetCurrConvCaption_OnSelected() {
                var strAllCurrencyString = GetValueByID('hdSetCurrConvCaption');
                if(IsBlank(strAllCurrencyString)) return;
                    strAllCurrencyString = strTrans(strTrans(strTrans(strAllCurrencyString,"__E__","€"),"__Y__","¥"),"__P__","£");
                SetCurrConvRate(GetRcptCurrencyID(), strAllCurrencyString);
            }
	    function SetCurrConvRate(jHdrCurrID, jAllCurrStr)
	        {
                var i, jConvRate=0, jTotalBal=0, jTotalRcpt=0, jTotalWaive=0;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && allTrim(document.Form1.txtDtlCurrencyID.value) != allTrim(jHdrCurrID) )
                                {
                                    jConvRate = GetCurrencyConversionRate(document.Form1.txtDtlCurrencyID.value, jAllCurrStr);
                                    if(jConvRate>0)
                                        {
                                            document.Form1.txtDtlCurrConv.value = jConvRate;
                                            document.Form1.txtDtlBalDNAmountInRcptCurr.value = roundfloat(document.Form1.txtDtlBalDNAmountinDNCurrency.value * jConvRate, 2);

                                            jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value);
                                            jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount.value);
                                            if(document.Form1.chkWaive.checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount.value);
                                        }
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked && allTrim(document.Form1.txtDtlCurrencyID[i].value) != allTrim(jHdrCurrID) )
                                        {
                                            jConvRate = GetCurrencyConversionRate(document.Form1.txtDtlCurrencyID[i].value, jAllCurrStr);
                                            if(jConvRate>0)
                                                {
                                                    document.Form1.txtDtlCurrConv[i].value = jConvRate;
                                                    document.Form1.txtDtlBalDNAmountInRcptCurr[i].value =roundfloat(document.Form1.txtDtlBalDNAmountinDNCurrency[i].value * jConvRate, 2);

                                                    jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[i].value);
                                                    jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount[i].value);
                                                    if(document.Form1.chkWaive[i].checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount[i].value);
                                                }
                                        }
                                }
                        }
                document.Form1.txtDtlTotalBalDNAmount.value = jTotalBal;
                document.Form1.txtDtlTotalRcvdAmount.value = jTotalRcpt;
                document.Form1.txtDtlTotalWaivedAmount.value = jTotalWaive;
                if(document.Form1.cboCurrency != null)
                    document.Form1.cboCurrency.disabled = (jTotalRcpt+jTotalWaive) > 0;
                FedRecdAmount();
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
                var strRcptCurrencyID='', jConvRate=-1;
                // ---- Get Debit Note Currency ----------------------------------------------
                if(document.Form1.cboCurrency != null)
                            strRcptCurrencyID = document.Form1.cboCurrency.value;
                    else strRcptCurrencyID = '<%=Trim(cboCurrency.SelectedValue)%>';
                if(allTrim(jCurrID) == allTrim(strRcptCurrencyID) ) return 1;
                // ---------------------------------------------------------------------------
                
                // ---- Get Conv Rate for the other Invoices in this Debit Note --------------
                jConvRate = GetCurrencyConversionRateFromOtherInvoices(jCurrID, jIdx);
                if(jConvRate > 0) return jConvRate;
                // ---------------------------------------------------------------------------

                // ---- Use AJAX to get Conv Rate from other Debit Notes ---------------------
                var jReturnValue = CommissionReceiptEntry.GetCurrencyConversionRate(jCurrID, strRcptCurrencyID);
				jConvRate = getNumeric(jReturnValue.value);
                if(jConvRate > 0) return jConvRate;
                // ---------------------------------------------------------------------------
                return 1;
            }

	//-------- Fed Rcpt Amount ------------------------------------------------------//
        function FedRecdAmount()
            {
                document.Form1.txtRcptAmount.value = getNumeric(document.Form1.txtRcptAmount.value);
                document.Form1.txtDtlTotalUnadjustedAmount.value = roundfloat((getNumeric(document.Form1.txtRcptAmount.value) - getNumeric(document.Form1.txtDtlTotalRcvdAmount.value)), 2);
                document.Form1.txtDtlTotalUnadjustedAmount.style.color = ( getNumeric(document.Form1.txtRcptAmount.value) < getNumeric(document.Form1.txtDtlTotalRcvdAmount.value) ? 'red' : '' );
            }

	//-------- Select Invoices ------------------------------------------------------//
        function CalcTotalRcptAmount()
            {
                var i, jTotalBal=0, jTotalRcpt=0, jTotalWaive=0;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked)
                                {
                                    document.Form1.txtDtlRcptAmount.value = getNumeric(document.Form1.txtDtlRcptAmount.value);
                                    if(getNumeric(document.Form1.txtDtlRcptAmount.value) <= 0) document.Form1.txtDtlRcptAmount.value = '';
                                    document.Form1.txtDtlWaivedAmount.value = getNumeric(document.Form1.txtDtlWaivedAmount.value);
                                    if(getNumeric(document.Form1.txtDtlWaivedAmount.value) <= 0) document.Form1.txtDtlWaivedAmount.value = '';
                                    
                                    jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value);
                                    jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount.value);
                                    if(document.Form1.chkWaive.checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount.value);
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked)
                                        {
                                            document.Form1.txtDtlRcptAmount[i].value = getNumeric(document.Form1.txtDtlRcptAmount[i].value);
                                            if(getNumeric(document.Form1.txtDtlRcptAmount[i].value) <= 0) document.Form1.txtDtlRcptAmount[i].value = '';
                                            document.Form1.txtDtlWaivedAmount[i].value = getNumeric(document.Form1.txtDtlWaivedAmount[i].value);
                                            if(getNumeric(document.Form1.txtDtlWaivedAmount[i].value) <= 0) document.Form1.txtDtlWaivedAmount[i].value = '';
                                            
                                            jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[i].value);
                                            jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount[i].value);
                                            if(document.Form1.chkWaive[i].checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount[i].value);
                                        }
                                }
                        }
                       
            document.Form1.txtDtlTotalBalDNAmount.value =roundfloat( jTotalBal,2);
            document.Form1.txtDtlTotalRcvdAmount.value =roundfloat( jTotalRcpt,2);
            document.Form1.txtDtlTotalWaivedAmount.value =roundfloat( jTotalWaive,2);
            if(document.Form1.cboCurrency != null)
                document.Form1.cboCurrency.disabled = (jTotalRcpt+jTotalWaive) > 0;
            FedRecdAmount();
             CommonCalculation('CREDITNOTEENTRY');
        }
        
    function SelectDebitNote(IsDNSelected, jDNHdrID)
        {
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(allTrim(document.Form1.txtDtlDNHdrID.value) == jDNHdrID)
                                {
                                    document.Form1.chkInvoice.checked = IsDNSelected;
                                    SelectAnInvoice(0);
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(allTrim(document.Form1.txtDtlDNHdrID[i].value) == jDNHdrID)
                                        {
                                            document.Form1.chkInvoice[i].checked = IsDNSelected;
                                            SelectAnInvoice(i);
                                        }
                                }
                        }
                        CommonCalculation('CREDITNOTEENTRY');
        }
    function SelectAnInvoice(jIdx)
        {
            var IsSelected=false;
            if(document.Form1.chkInvoice == null) return;
            
            if(document.Form1.chkInvoice.length == null)
                    {
                        IsSelected = document.Form1.chkInvoice.checked;
                        document.Form1.txtDtlCurrConv.style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlBalDNAmountInRcptCurr.style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlRcptAmount.style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.chkWaive.style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlRemarks.style.visibility = (IsSelected ? '' : 'hidden');

                        if(!IsSelected) 
                                {
                                    document.Form1.txtDtlRcptAmount.value = '';
                                    document.Form1.chkWaive.checked = false;
                                }
                            else 
                                {
                                    document.Form1.txtDtlCurrConv.value = FetchCurrConvRate( document.Form1.txtDtlCurrencyID.value, jIdx);
                                    document.Form1.txtDtlBalDNAmountInRcptCurr.value = roundfloat(document.Form1.txtDtlBalDNAmountinDNCurrency.value * getNumeric(document.Form1.txtDtlCurrConv.value), 2);

                                    document.Form1.txtDtlRcptAmount.value = getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value);
                                    document.Form1.txtDtlRcptAmount.focus();
                                }
                    }
                else
                    {
                        IsSelected = document.Form1.chkInvoice[jIdx].checked;
                        document.Form1.txtDtlCurrConv[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlBalDNAmountInRcptCurr[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlRcptAmount[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.chkWaive[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                        document.Form1.txtDtlRemarks[jIdx].style.visibility = (IsSelected ? '' : 'hidden');

                        if(!IsSelected) 
                                {
                                    document.Form1.txtDtlRcptAmount[jIdx].value = '';
                                    document.Form1.chkWaive[jIdx].checked = false;
                                }
                            else 
                                {
                                    document.Form1.txtDtlCurrConv[jIdx].value = FetchCurrConvRate( document.Form1.txtDtlCurrencyID[jIdx].value, jIdx);
                                    document.Form1.txtDtlBalDNAmountInRcptCurr[jIdx].value = roundfloat(document.Form1.txtDtlBalDNAmountinDNCurrency[jIdx].value * getNumeric(document.Form1.txtDtlCurrConv[jIdx].value), 2);

                                    document.Form1.txtDtlRcptAmount[jIdx].value = Math.min(getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[jIdx].value), getNumeric(document.Form1.txtDtlTotalUnadjustedAmount.value) );
                                    document.Form1.txtDtlRcptAmount[jIdx].focus();
                                }
                    }
            CommonCalculation('CREDITNOTEENTRY');
            WaiveRcpt(jIdx);
        }

    function WaiveRcpt(jIdx)
        {
            var IsSelected=false, objCbo, jVal;
            if(document.Form1.chkInvoice == null) return;
            
            if(document.Form1.chkInvoice.length == null)
                    {
                        objCbo = eval('document.Form1.cboDtlWaiveReason'+0);
                        IsSelected = document.Form1.chkWaive.checked;
                        document.Form1.txtDtlWaivedAmount.style.visibility = (IsSelected ? '' : 'hidden');
                        objCbo.style.visibility = (IsSelected ? '' : 'hidden');
                        if(!IsSelected) document.Form1.txtDtlWaivedAmount.value = 0;
                            else
                                {
                                    jVal = getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value) - getNumeric(document.Form1.txtDtlRcptAmount.value);
                                    if(jVal>0)
                                        document.Form1.txtDtlWaivedAmount.value = roundfloat(jVal, 2);
                                    document.Form1.txtDtlWaivedAmount.focus();
                                }
                    }
                else
                    {
                        objCbo = eval('document.Form1.cboDtlWaiveReason'+jIdx);
                        IsSelected = document.Form1.chkWaive[jIdx].checked;
                        document.Form1.txtDtlWaivedAmount[jIdx].style.visibility = (IsSelected ? '' : 'hidden');
                        objCbo.style.visibility = (IsSelected ? '' : 'hidden');
                        if(!IsSelected) document.Form1.txtDtlWaivedAmount[jIdx].value = '';
                            else 
                                {
                                    jVal = getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[jIdx].value) - getNumeric(document.Form1.txtDtlRcptAmount[jIdx].value);
                                    if(jVal>0)
                                        document.Form1.txtDtlWaivedAmount[jIdx].value = roundfloat(jVal, 2);
                                    document.Form1.txtDtlWaivedAmount[jIdx].focus();
                                }
                    }
            CalcTotalRcptAmount();
    }
    
        function AdjustReceiptAmount()
            {
                var i, jRcptAmount=0, jTotalBal=0, jTotalRcpt=0, jTotalWaive=0;
                
                if(document.Form1.chkInvoice == null || document.Form1.txtRcptAmount == null) return;
                
                jRcptAmount = getNumeric(document.Form1.txtRcptAmount.value);
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked)
                                {
                                    jAdjust = 0;
                                    if(jRcptAmount > 0)
                                        {
                                            jAdjust = Math.min(jRcptAmount, getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value) - getNumeric(document.Form1.txtDtlWaivedAmount.value));
                                            jAdjust = roundfloat(jAdjust, 2);
                                            jRcptAmount = roundfloat(jRcptAmount - jAdjust, 2);
                                            if(jRcptAmount < 0) jRcptAmount = 0;
                                        }
                                    document.Form1.txtDtlRcptAmount.value = jAdjust;

                                    jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value);
                                    jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount.value);
                                    if(document.Form1.chkWaive.checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount.value);
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked)
                                        {
                                            jAdjust = 0;
                                            if(jRcptAmount > 0)
                                                {
                                                    jAdjust = Math.min(jRcptAmount, getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[i].value) - getNumeric(document.Form1.txtDtlWaivedAmount[i].value));
                                                    jAdjust = roundfloat(jAdjust, 2);
                                                    jRcptAmount = roundfloat(jRcptAmount - jAdjust, 2);
                                                    if(jRcptAmount < 0) jRcptAmount = 0;
                                                }
                                            document.Form1.txtDtlRcptAmount[i].value = jAdjust;

                                            jTotalBal += getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[i].value);
                                            jTotalRcpt += getNumeric(document.Form1.txtDtlRcptAmount[i].value);
                                            if(document.Form1.chkWaive[i].checked) jTotalWaive += getNumeric(document.Form1.txtDtlWaivedAmount[i].value);
                                        }
                                }
                        }
            document.Form1.txtDtlTotalBalDNAmount.value = roundfloat(jTotalBal,2);
            document.Form1.txtDtlTotalRcvdAmount.value =roundfloat( jTotalRcpt,2);
            document.Form1.txtDtlTotalWaivedAmount.value =roundfloat( jTotalWaive,2);
            if(document.Form1.cboCurrency != null)
                document.Form1.cboCurrency.disabled = (jTotalRcpt+jTotalWaive) > 0;
            FedRecdAmount();
        }
        
	//-------- Save Debit Note ------------------------------------------------------//
        function callSubmit()
            {  var SectionName='CREDITNOTEENTRY';
                if(IsBlank(document.Form1.txtRcptDt.value))
                    { 
                      alert("Please specify Date of Receipt.")
                      document.Form1.txtRcptDt.focus();
                      return false;
                    }

                if(getNumeric(document.Form1.txtRcptAmount.value) <= 0)
                    { 
                      alert("Please specify the amount received.")
                      document.Form1.txtRcptAmount.focus();
                      return false;
                    }

                if(getNumeric(document.Form1.txtDtlTotalUnadjustedAmount.value) < 0)
                    { 
                      alert("The amount adjusted is more that the amount received.\n\nPlease verify.")
                      return false;
                    }

                     if (! Section_Save(SectionName, 1) ) {
           return false;
        }
                document.Form1.hdCurrencyID.value =document.Form1.cboCurrency.value;
                if (!SaveReceiptDetails()) return false;
                return true;
            }    
            
        function SaveReceiptDetails()
            {
                var i, jSelectedCount=0, strAllInvoicesString='';
                if (document.Form1.chkInvoice == null) return false;

                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && (getNumeric(document.Form1.txtDtlRcptAmount.value) + getNumeric(document.Form1.txtDtlWaivedAmount.value)) > 0)
                                {
                                    jSelectedCount += 1;
                                    if(getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr.value) < roundfloat(getNumeric(document.Form1.txtDtlRcptAmount.value) + getNumeric(document.Form1.txtDtlWaivedAmount.value),2))
                                        {
                                            alert('Cannot receive / adjust more amount than the amount balance to receive');
                                            document.Form1.txtDtlRcptAmount.focus();
                                            return false;
                                        }
                                }
                            strAllInvoicesString = document.Form1.txtDtlRowID.value
                                + '|' + document.Form1.txtDtlDNDtlID.value
                                + '|' + document.Form1.txtDtlCurrConv.value
                                + '|' + document.Form1.txtDtlRcptAmount.value
                                + '|' + ( (document.Form1.chkWaive.checked) ? 1 : 0)
                                + '|' + document.Form1.txtDtlWaivedAmount.value
                                + '|';
		                    obj = eval('document.Form1.txtDtlWaiveReasonID'+0);
		                    if(obj != null) strAllInvoicesString += obj.value;
                            strAllInvoicesString += '|' + document.Form1.txtDtlRemarks.value; 
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
		                            if(document.Form1.chkInvoice[i].checked && (getNumeric(document.Form1.txtDtlRcptAmount[i].value) + getNumeric(document.Form1.txtDtlWaivedAmount[i].value)) > 0)
		                                {
		                                    jSelectedCount += 1;
		                                    if(getNumeric(document.Form1.txtDtlBalDNAmountInRcptCurr[i].value) < roundfloat(getNumeric(document.Form1.txtDtlRcptAmount[i].value) + getNumeric(document.Form1.txtDtlWaivedAmount[i].value),2))
		                                        {
		                                            alert('Cannot receive / adjust more amount than the amount balance to receive');
		                                            document.Form1.txtDtlRcptAmount[i].focus();
		                                            return false;
		                                        }
		                                }
                                
		                            strAllInvoicesString += ( IsBlank(strAllInvoicesString) ? "" : "~")
		                                + document.Form1.txtDtlRowID[i].value
		                                + '|' + document.Form1.txtDtlDNDtlID[i].value
		                                + '|' + document.Form1.txtDtlCurrConv[i].value
		                                + '|' + document.Form1.txtDtlRcptAmount[i].value
                                        + '|' + ( (document.Form1.chkWaive[i].checked) ? 1 : 0)
		                                + '|' + document.Form1.txtDtlWaivedAmount[i].value
		                                + '|';
		                            obj = eval('document.Form1.txtDtlWaiveReasonID'+i);
		                            if(obj != null) strAllInvoicesString += obj.value;
                                    strAllInvoicesString += '|' + document.Form1.txtDtlRemarks[i].value; 
                                }
                        }
                if(jSelectedCount < 1)
                    {
                        alert("Please select at least ONE invoice.")
                        return false;
                    }
                document.Form1.hdSaveInvDtl.value = strAllInvoicesString;
              	return true; 	
            }
	//-------------------------------------------------------------------------------//

	//---------- Fill Waive Reason Combo --------------------------------------------//
        <%
            FrontObject.JSComboArray(dtWaiveReason, "WaiveReason")
        %>
        function FillWaiveReasonCombo()
            {

                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                                    objCbo = eval('document.Form1.cboDtlWaiveReason'+0);
                                    objHd = eval('document.Form1.txtDtlWaiveReasonID'+0);
                                    if(objCbo != null)
                                        FillCombo(objCbo, WaiveReasonArray, objHd);			           
//                            FillCombo(document.Form1.cboWaiveReason0, WaiveReasonArray, document.Form1.txtDtlWaiveReasonID0);			           
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    objCbo = eval('document.Form1.cboDtlWaiveReason'+i);
                                    objHd = eval('document.Form1.txtDtlWaiveReasonID'+i);
                                    if(objCbo != null)
                                        FillCombo(objCbo, WaiveReasonArray, objHd);			           
                                }
                        }
		    }
	//-------------------------------------------------------------------------------//

	//-------------------------------------------------------------------------------//
        function CallForm(jGenID,jRowID, jType)
	        {
		        switch (jGenID) 
		                {
				            case 'ASSO' :     // Customer or Vendor
				                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+ jType +"&AssoType=04&AssoID="+ jRowID +"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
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
            		        case 'DBN' :    
            				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DebitNote/DebitNoteEntry.aspx?OptionId=301043000&pRowID="+jRowID+"&AssoType=&AssoID=&Mode=&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
                			        break;
			                case 'COM':
                                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                            
            				        break;
            		        case 'ENCL':
                                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				        break;	
            			    default:     // Invoice Entry
				                    window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
            				        break;	
       				    }
     	    	return;       
            }

	//-------------------------------------------------------------------------------//
	    function Close()
		    {
			    window.close();
		    }

		function pLoad()
		    {
                FillWaiveReasonCombo();
		        if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.btnSearchGo.click();
		        if(<%=intCloseMe%>==1) Close();
                 <%If Not Page.IsPostBack Then%>
                    //	jsSetWindowPosition(940, screen.availHeight-20, true);
			    <%End If%>
		    }    
        </script>
</div>
    <form id="Form1"  method="post" runat="server" >
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellpadding="2" cellspacing="0" width="100%" border="0">
        <%  'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageHeader("CommissionReceiptEntry", False, False, 5, 1, "<a id='Top'>&nbsp;Commission Receipts&nbsp;</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
			
			<tr height='26'>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
				  <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>	
				<td align="right" colspan="4"  class="BorderRight BorderBottom" nowrap>&nbsp;
					<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
					<input type="submit" id="btnHold" name="btnHold" value="Hold" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
					<input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
					<input type="submit" id="btnClose" name="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
					<input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
					<input type="submit" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
				</td>			
			</tr>

			<!----- Associate, Receipt Date ----------------------->
            <tr>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
				    <%
				        Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("AssociateTypeName")) & "&nbsp;")
				    %>
				</td>
				<td colspan="3" width="68%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<a class='questext'  href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssoID") & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssociateTypeID") & Chr(34) & ")'>")
	         	        Response.Write("" & Replace(dtHdr.Rows(0).Item("AssoName"), "'", "&#39;") & "</a>&nbsp;")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Receipt Date&nbsp;</td>
				<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write(FrontObject.GetC1DateTextHTML("txtRcptDt", "hdRcptDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt")), , intMode > 0, True, , , ,BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver , , , ))
				    %>
				</td>
			</tr>

			<!----- Currency, Amount, Receipt No. -------------------->
			<tr>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Currency&nbsp;</td>
				<td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <asp:DropDownList id="cboCurrency" runat="server" Height="22" Width="100%" CssClass="questext2" onchange='SetCurrConvCaption()' TabIndex="4"></asp:DropDownList>
				    <%
				        If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
				            Response.Write("" & cboCurrency.SelectedItem.Text & "&nbsp;")
				        End If
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Amount Received&nbsp;</td>
				<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
				    <%
				        Response.Write("<input type='text' id='txtRcptAmount' name='txtRcptAmount' value='" & Format(dtHdr.Rows(0).Item("RcptAmount"), "##0.00") & "' " & IIf(intMode > 0, " onchange='FedRecdAmount()' ", " readonly ") & " class='InputNoBorder questext2' style='width:120px;text-align:right' TabIndex='6' />")
				        If intMode > 0 Then Response.Write("&nbsp;&nbsp;<img style='CURSOR: pointer' alt='Adjust Receipt Amount on FIFO basis.' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:AdjustReceiptAmount()' />")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Receipt No.&nbsp;</td>
				<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
				    <%
	         	        Response.Write("" & FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("pRowID")), 3)  & "&nbsp;")
				    %>
				</td>
			</tr>


            <!----- Payment Mode Divine Customization By DK(24June15) -------------->
            <tr style="height:24px;">
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Payment Mode&nbsp;</td>
            <td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
            <%  Response.Write("<select id='cboPaymentMode' name='cboPaymentMode' class='InputBorder questext2' style='width: 100%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:PM_ModeChange('" & "cboPaymentMode" & "','" & "hdPaymentModeID" & "'); >")
                Response.Write("<input type='hidden' name='hdPaymentModeID' id='hdPaymentModeID' value='" & strPaymentMode & "' />")
             %>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;<span id="spnRefNO" name="spnRefNO" >Ref No.</span>&nbsp;</td>
            <td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
            <% Response.Write("<input type='text' id='txtRefNo' name='txtRefNo' value='" & strRefNo & "' class='InputBorder questext2' style='width:120px;text-align:left;' TabIndex='6' />")%>
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;<span id="spnBankName" name="spnBankName" >Bank Name</span>&nbsp;</td>
			<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
             <% Response.Write("<input type='text' id='txtBankName' name='txtBankName' value='" & strBankNo & "' class='InputBorder questext2' style='width:120px;text-align:left;' TabIndex='6' />")%>
            </td>
            </tr>
            <tr style="height:24px;">
            <td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;<span id="spnTranxDate" name="spnTranxDate">Transaction Date</span>&nbsp;</td>
            <td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2"><span id='spnTxtTranDate' name='spnTxtTranDate'>
            <%
                Response.Write(FrontObject.GetC1DateTextHTML("txtTransDate", "hdTransDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PMTranxDate")), ,True, ImgTitle:="Select Transaction Date", TxtTitle:="Transaction Date" ))
             %>
            </span></td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;&nbsp;</td>
            <td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
            </td>
            <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;&nbsp;</td>
			<td width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2 Bold">
            </td>
            </tr>
            <!----- Payment Mode Divine Customization By DK(24June15) -------------->


			<tr>
                <td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td>
            </tr>
		</table> 

		<!--========== Invoice Details  =======================================================================-->
	    <%
            DisplayInvoiceDetails()
	    %>

         <%
             'Taxes Calculation
             DisplayHTMLTaxesCal(strTaxesCalculation)
             'Taxes Calculation
    %>
			    
		<table cellpadding="0" cellspacing="0" width="100%" border="0">
	    	<!--- Remarks --------------------------------->
		    <tr class='silver' height="22">
		        <td colspan='2' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>
		            <a id='Remarks' class='questext Bold SmallCaps' href='#Top'>&nbsp;Remarks</a></td>
	        </tr>
			<tr>
			    <td colspan="2" class="BorderLeftSilver BorderRightSilver BorderBottomSilver" width="100%" valign="Top">
			        <%
                        Response.Write("<textarea id='txtRcptRemarks' name='txtRcptRemarks'  rows='5' class='inputNoBorder questext2' style='width:100%' " & IIf(intMode > 0 , " onblur='javascript:CheckTextAreaLength(this,2000)' ", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "&#039;") & "</textarea>")
                    %>					
			    </td>
			</tr>
			<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
			
             <% 'Apply Header Footer 23June2015(By DK)
                    FrontObject.GetPageFooter("CommissionReceiptEntry", False, False, 1, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
                 %>
		</table>		
        
        <input type ="hidden" id="hdHdrRowID" name="hdHdrRowID" value='<%= strpRowID %>' />
        <input type="hidden" id="hdSaveInvDtl" name="hdSaveInvDtl" value='' />
        <input type="hidden" id="hdCurrencyID" name="hdCurrencyID" value='<%= Trim(cboCurrency.SelectedValue) %>' />

        <input type='hidden' id='hdSetCurrConvCaption' name='hdSetCurrConvCaption' value='' />              
        <input type='button' id='btnSetCurrConvCaption_OnSelected' name='btnSetCurrConvCaption_OnSelected' onclick='SetCurrConvCaption_OnSelected()' style='display:none'  />

        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
                
        <!-- --------------C1 Window--------------------------------------------------- -->
        <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
