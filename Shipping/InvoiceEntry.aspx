<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InvoiceEntry"
    CodeFile="InvoiceEntry.aspx.vb" %>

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
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">
          function UploadFile() {

		        if (!IsBlank(document.Form1.inpfileup.value))
		            document.Form1.btnUpload.click();

		    }
		    function ViewFile(jFileName) {
		        window.open(jFileName);
		    }
    function CalcNetWeight(iLen){
        var i = 0, dWeight = 0,dPrice=0, iOrderQty = 0 , dTotWeight = 0,dTotPrice=0;
        for (i = 0; i <= iLen; i++) {
             dTotWeight +=  getNumeric(GetValueByID('hdNetWeight_' + i)) * getNumeric(GetValueByID('hdOrderQty_' + i));
             dTotPrice += getNumeric(GetValueByID('hdTotalPrice_' + i)) * getNumeric(GetValueByID('hdOrderQty_' + i));
             iOrderQty += getNumeric(GetValueByID('hdOrderQty_' + i)) * getNumeric(GetValueByID('hdOrderQty_' + i));
        }

        SetValueByID('hdNetWeight','', roundfloat(dTotWeight, 3));
        SetValueByID('hdTotalPrice','', roundfloat(dTotPrice, 2));
        SetValueByID('hdTotalOrderQty','', iOrderQty);       
        ShowCommoditySummary();
    }

    function ShowCommoditySummary() {
    var strVal='', dWeight, dPrice;

    dWeight = roundfloat(getNumeric(GetValueByID('hdNetWeight')),3);
    dPrice = roundfloat(getNumeric(GetValueByID('hdTotalPrice')),2);
    
    strVal ='&nbsp;&nbsp;<font color="#FF6600">Commodity Summary : ' ;
    strVal +='Weight ('+ dWeight +' Kgs) And Price ('+ GetValueByID('cboCurrency', 'cbo') +' '+ dPrice +')</font>';

    SetValueByID('tdCommoditySummary','html',strVal);

}
            function InvoiceMaterialCatgCommodity_OpenCommodity(jIdx, sPOID, sDtlID) {
                var sCaption = '', sVal ='', sCommodityDs= '';
                sCommodityDs = GetValueByID('hdInvCommodities_' + jIdx);

                sVal = '' + jRootPath + '/Shipping/InvoiceMaterialCatgCommodity.aspx?OptionID==<%=strOptionID%>&CSRowID=' + sPOID + ''
                    + '&rowIndex=' + jIdx + '&InvItemDtlID=' + sDtlID + ''
                    + '&intMode=<%=intMode %>';

                sCaption = '';
                jsC1Window_Show(sVal, sCaption, 1, false, false, 500, 400);
            }

		//==============Tax Related Functions=============================================
		    function AddComponent()
		        {
		            if(IsBlank(document.Form1.hdCompID.value)) return;
				    var ComponentDescr=document.Form1.hdCompDtl.value;
				    var ComponentID=document.Form1.hdCompID.value;
				    
				    document.Form1.hdCompID.value="";
				    document.Form1.hdCompDtl.value="";
                    var arrHelp = ComponentID.split('|');

                    tblTax.addItem(arrHelp[1]+'~'+arrHelp[0]+'~'+arrHelp[3]+'~0|'+arrHelp[2]+'|||', 'New' + tblTax.records, <%=intMode %>);	
                    GetComponentValue(tblTax.records-1,0);
		        }    

		//================================================================================
				
	//========================= Size Breakup ===================================================
    function ShowSizeBreakup(jPOItemHdrID, jAct)
        {
            var iCol, objTRSzRow, objTDSzHd, objSzShippedQty;
            objTRSzRow = eval('document.all.trSzRow'+jPOItemHdrID);
            objTDSzHd = eval('document.all.tdSzHd'+jPOItemHdrID);
            objSzShippedQty = eval('document.Form1.txtSzShippedQty'+jPOItemHdrID);

            if(objTRSzRow== null) return;
            if(jAct < 0) jAct = objTRSzRow.style.display == 'none' ? 1 : 0;
            objTRSzRow.style.display = jAct > 0 ? '' : 'none';
            if(objTDSzHd != null) {
                    if(objTDSzHd.length == null) 
                            objTDSzHd.style.backgroundColor = jAct > 0 ? 'silver' : 'transparent';
                        else {
                            for(iCol=0;iCol<objTDSzHd.length;iCol++)
                                objTDSzHd[iCol].style.backgroundColor = jAct > 0 ? 'silver' : 'transparent';
                        }
                }

            if(objSzShippedQty != null && jAct > 0) {
                    if(objSzShippedQty.length == null) objSzShippedQty.focus();
                        else objSzShippedQty[0].focus();
                }
        }

	function CheckSizeShipQty(jPOItemHdrID, jSzIdx, jPOIdx, jAct)
	    {
            var iSz, objSzShippedQty, objSzOrderQty, objSzShippedTD, objSzPricePerUnit, objSzOrderPricePerUnit;
            var IsRed=false, jShippedQty=0, jPrice=0, jItemPrice, jShippedValue=0, jAvgPrice=0;
            objSzShippedQty = eval('document.Form1.txtSzShippedQty'+jPOItemHdrID);
            objSzOrderQty = eval('document.Form1.txtSzOrderQty'+jPOItemHdrID);
            objSzShippedTD = eval('document.Form1.txtSzShippedTD'+jPOItemHdrID);
            objSzPricePerUnit = eval('document.Form1.txtSzPricePerUnit'+jPOItemHdrID);
            objSzOrderPricePerUnit = eval('document.Form1.txtSzOrderPricePerUnit'+jPOItemHdrID);

	        if(objSzShippedQty == null) return;

           if(document.Form1.txtPricePerUnit != null) {
               if(document.Form1.txtPricePerUnit.length == null)
                        jPrice = getNumeric(document.Form1.txtPricePerUnit.value);
                else jPrice = getNumeric(document.Form1.txtPricePerUnit[jPOIdx].value);
            }     

	        if(objSzShippedQty.length == null) 
	            {
                    switch (jAct) {
                        case 0:                 // Ship Qty
                                objSzShippedQty.value = getNumeric(objSzShippedQty.value);
                                IsRed = getNumeric(objSzShippedQty.value) > getNumeric(objSzOrderQty.value) - getNumeric(objSzShippedTD.value);
                                objSzShippedQty.style.color= IsRed ? '#ef5518' : '';
                                break;
                        case 1:                 // Price
                                if(objSzPricePerUnit != null) {
                                        objSzPricePerUnit.value = getNumeric(objSzPricePerUnit.value);
                                        IsRed = getNumeric(objSzPricePerUnit.value) != getNumeric(objSzOrderPricePerUnit.value);
                                        objSzPricePerUnit.style.color= IsRed ? '#ef5518' : '';
                                    }
                                break;
                        }
                    if(objSzPricePerUnit != null)
                        jItemPrice = jgetNumeric(objSzPricePerUnit.value)
                    else jItemPrice = jPrice;
                    jShippedQty += getNumeric(objSzShippedQty.value);
                    jShippedValue += (getNumeric(objSzShippedQty.value) * jPrice);
                }
            else
                {   
                    switch (jAct) {
                        case 0:                 // Ship Qty
                                objSzShippedQty[jSzIdx].value = getNumeric(objSzShippedQty[jSzIdx].value);
                                IsRed = getNumeric(objSzShippedQty[jSzIdx].value) > getNumeric(objSzOrderQty[jSzIdx].value) - getNumeric(objSzShippedTD[jSzIdx].value);
                                objSzShippedQty[jSzIdx].style.color= IsRed ? '#ef5518' : '';
                                break;
                        case 1:                 // Price
                                if(objSzPricePerUnit != null && objSzPricePerUnit[jSzIdx] != null) {
                                        objSzPricePerUnit[jSzIdx].value = getNumeric(objSzPricePerUnit[jSzIdx].value);
                                        IsRed = getNumeric(objSzPricePerUnit[jSzIdx].value) != getNumeric(objSzOrderPricePerUnit[jSzIdx].value);
                                        objSzPricePerUnit[jSzIdx].style.color= IsRed ? '#ef5518' : '';
                                    }
                                break;
                        }
                    for(iSz=0;iSz<objSzShippedQty.length;iSz++) {
                            if(objSzPricePerUnit != null && objSzPricePerUnit[iSz] != null)
                                jItemPrice = getNumeric(objSzPricePerUnit[iSz].value)
                            else jItemPrice = jPrice;
                            jShippedQty += getNumeric(objSzShippedQty[iSz].value);
                            jShippedValue += (getNumeric(objSzShippedQty[iSz].value) * jItemPrice);
                        }
                }

           if(jShippedQty>0) jAvgPrice = jShippedValue / jShippedQty;

           if(document.Form1.txtShippedQty != null) {
               if(document.Form1.txtShippedQty.length == null) {
                        document.Form1.txtShippedQty.value = jShippedQty;
                        document.Form1.txtAvgPricePerUnit.value = jAvgPrice;
                        document.Form1.txtNetValue.value = jShippedValue;
                    }     
                else {
                        document.Form1.txtShippedQty[jPOIdx].value = jShippedQty;
                        document.Form1.txtAvgPricePerUnit[jPOIdx].value = jAvgPrice;
                        document.Form1.txtNetValue[jPOIdx].value = jShippedValue;
                    }
               CalcGoodsValue();
            }     

	    }

	    function OpenSizeBreakup(jInvDtlID, jPODtlID, jIdx)
		    {
		        if(document.Form1.hdSizeWiseQty == null) return;

		        var jSizeWiseBreakup='';
		        if(document.Form1.hdSizeWiseQty.length == null) 
		                {
		                    jSizeWiseBreakup = document.Form1.hdSizeWiseQty.value;
		                    jIdx = -1;
		                }
		            else
		                {
		                    jSizeWiseBreakup = document.Form1.hdSizeWiseQty[jIdx].value;
		                }

	            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoicePOSizeEntry.aspx?OptionID=<%=strOptionID%>&InvoicePoDtlRowID="+jInvDtlID+"&POItemHdrRowID="+jPODtlID+"&Index="+jIdx+"&SizeWiseBreakup="+jSizeWiseBreakup+"&OpenMode=0&Mode=<%=intMode%>","_blank","toolbar=no, status=yes, scrollbars");
	        }

	//========================= Modify Item Description ========================================

    function ChangeInvItemDescr(jIdx)
        {
            var jInvItemDescr='';
            if(document.Form1.hdpRowID == null) return;
            if(document.Form1.hdpRowID.length == null) {
                    jInvItemDescr = document.Form1.hdInvItemDescr.value;
                    if(IsBlank(jInvItemDescr))
                        jInvItemDescr = document.Form1.hdPOItemDescr.value;
                }
                else {
                        jInvItemDescr = document.Form1.hdInvItemDescr[jIdx].value;
                        if(IsBlank(jInvItemDescr))
                            jInvItemDescr = document.Form1.hdPOItemDescr[jIdx].value;
                    }
            jInvItemDescr = window.prompt("Modify Item Description", jInvItemDescr);  
            if(jInvItemDescr != null) {
            if(document.Form1.hdpRowID.length == null)
                    document.Form1.hdInvItemDescr.value=jInvItemDescr;
                else
                    document.Form1.hdInvItemDescr[jIdx].value=jInvItemDescr;
                }
        }

    //Set combo value======================
    function setCurrencyID(obj)
        {
            <%If dtItemDtl.Rows.Count > 0 Then %>
            if(obj.options[obj.selectedIndex].value != '<%=dtItemDtl.Rows(0)("POCurrencyID") %>')
            {
                alert('Selected Currency not equal to PO Currency.');
            }
            <% End If %>

            document.Form1.txtCurencyID.value=obj.options[obj.selectedIndex].value;
            GetCurrConvRate();
            CalcValue();
            ShowCommoditySummary();
        }
        
    function SetShipViaID(obj)
        {   
            document.Form1.txtShipViaID.value=obj.options[obj.selectedIndex].value
        }
    
   
    //=== Invoice Value ==================================================================
    function ShowQty()
	        {
	           var objSetFocus;
	           if (document.Form1.txtShippedQty == null || IsBlank(document.Form1.txtParam.value)) return;
	           var arr = document.Form1.txtParam.value.split("|");
	           var jIdx = getNumeric(arr[1]);
	           document.Form1.txtParam.value = '';

	           if (document.Form1.txtShippedQty.length == null) 
	                {
	                    document.Form1.txtShippedQty.value = getNumeric(arr[0]);
	                    document.Form1.txtNetValue.value = getNumeric(arr[2]);
	                   // objSetFocus = document.Form1.txtDiscountPer;
	                }
	           else
	                {
	                    document.Form1.txtShippedQty[jIdx].value = getNumeric(arr[0]);
	                    document.Form1.txtNetValue[jIdx].value = getNumeric(arr[2]);
	                   // objSetFocus = document.Form1.txtDiscountPer[jIdx];
	                }
	          CalcGoodsValue();
	          // CalcItemAmount(jIdx);
	         // objSetFocus.focus();
	        }    
	        
	    function CalcItemAmount(jIdx)
            {
            var QtyConfirmation= GetValueByID('hdnQtyConfirmation');
          
                if(document.Form1.txtShippedQty == null) return;
                
                if(document.Form1.txtShippedQty.length == null) 
                        {
                        
                            document.Form1.txtShippedQty.value = getNumeric(document.Form1.txtShippedQty.value);
                            document.Form1.txtDiscountAmt.value = getNumeric(document.Form1.txtDiscountAmt.value);
                            if (QtyConfirmation==1)
                            {
                             if(getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtOrderQty.value) - getNumeric(document.Form1.txtShippedTD.value) || getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtInspectedTD.value) - getNumeric(document.Form1.txtShippedTD.value) )
                                if(confirm("Ship Qty is greater than order Qty please confirm!!")==true){document.Form1.txtShippedQty.style.color='red';}
                                else{document.Form1.txtShippedQty.value=0; return false}
                            else if (getNumeric(document.Form1.txtShippedQty.value) < getNumeric(document.Form1.txtOrderQty.value) - getNumeric(document.Form1.txtShippedTD.value) || getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtInspectedTD.value) - getNumeric(document.Form1.txtShippedTD.value) )
                               if(confirm("Ship Qty is Less than order Qty please confirm!!")==true){document.Form1.txtShippedQty.style.color='';}
                                else{document.Form1.txtShippedQty.value=0; return false}
                               else
                                document.Form1.txtShippedQty.style.color='';
                            }
                            else{
                            if(getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtOrderQty.value) - getNumeric(document.Form1.txtShippedTD.value) || getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtInspectedTD.value) - getNumeric(document.Form1.txtShippedTD.value) )
                                document.Form1.txtShippedQty.style.color='red';
                            else
                                document.Form1.txtShippedQty.style.color='';
                                }
                            document.Form1.txtNetPrice.value = roundfloat(getNumeric(document.Form1.txtPricePerUnit.value) - getNumeric(document.Form1.txtDiscountAmt.value),4);
                            document.Form1.txtNetValue.value = roundfloat(getNumeric(document.Form1.txtShippedQty.value) * getNumeric(document.Form1.txtNetPrice.value),2);
                            SetValueByID('hdNetPrice_0','',document.Form1.txtNetPrice.value);
                        }
                    else
                        {    
                            document.Form1.txtShippedQty[jIdx].value = getNumeric(document.Form1.txtShippedQty[jIdx].value);
                            document.Form1.txtDiscountAmt[jIdx].value = getNumeric(document.Form1.txtDiscountAmt[jIdx].value);
                             if (QtyConfirmation==1)
                            {
                             if(getNumeric(document.Form1.txtShippedQty[jIdx].value) > getNumeric(document.Form1.txtOrderQty[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) || getNumeric(document.Form1.txtShippedQty[jIdx].value) > getNumeric(document.Form1.txtInspectedTD[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) )
                                if(confirm("Ship Qty is greater than order Qty please confirm!!")==true){document.Form1.txtShippedQty[jIdx].style.color='red';}
                                else{document.Form1.txtShippedQty[jIdx].value=0; return false}
                            else if(getNumeric(document.Form1.txtShippedQty[jIdx].value) < getNumeric(document.Form1.txtOrderQty[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) || getNumeric(document.Form1.txtShippedQty[jIdx].value) > getNumeric(document.Form1.txtInspectedTD[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) )
                               if(confirm("Ship Qty is Less than order Qty please confirm!!")==true){document.Form1.txtShippedQty[jIdx].style.color='';}
                                else{document.Form1.txtShippedQty[jIdx].value=0; return false}
                               else
                                document.Form1.txtShippedQty[jIdx].style.color='';
                            }
                            else{
                            if(getNumeric(document.Form1.txtShippedQty[jIdx].value) > getNumeric(document.Form1.txtOrderQty[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) || getNumeric(document.Form1.txtShippedQty[jIdx].value) > getNumeric(document.Form1.txtInspectedTD[jIdx].value) - getNumeric(document.Form1.txtShippedTD[jIdx].value) )
                                document.Form1.txtShippedQty[jIdx].style.color='red';
                            else
                                document.Form1.txtShippedQty[jIdx].style.color='';
                                }
                            document.Form1.txtNetPrice[jIdx].value = roundfloat(getNumeric(document.Form1.txtPricePerUnit[jIdx].value) - getNumeric(document.Form1.txtDiscountAmt[jIdx].value),4);
                            document.Form1.txtNetValue[jIdx].value = roundfloat(getNumeric(document.Form1.txtShippedQty[jIdx].value) * getNumeric(document.Form1.txtNetPrice[jIdx].value),2);
                            SetValueByID('hdNetPrice_'+jIdx,'',document.Form1.txtNetPrice[jIdx].value);

                       }
                CalcGoodsValue();
            }

	    function CalcPriceChange(jIdx)
            {
                if(document.Form1.txtPricePerUnit == null) return;
                
                if(document.Form1.txtPricePerUnit.length == null) 
                        {
                            document.Form1.txtPricePerUnit.style.color = ( getNumeric(document.Form1.txtPricePerUnit.value) == getNumeric(document.Form1.txtOrderPricePerUnit.value) ) ? "" : "red";
                        }
                    else
                        {    
                            document.Form1.txtPricePerUnit[jIdx].style.color = ( getNumeric(document.Form1.txtPricePerUnit[jIdx].value) == getNumeric(document.Form1.txtOrderPricePerUnit[jIdx].value) ) ? "" : "red";
                       }
                CalcDiscAmount(jIdx);
            }

	    function CalcDiscAmount(jIdx)
            {
                if(document.Form1.txtDiscountPer == null) return;
                
                if(document.Form1.txtDiscountPer.length == null) 
                        {
                            document.Form1.txtDiscountPer.value = getNumeric(document.Form1.txtDiscountPer.value);
                            document.Form1.txtDiscountAmt.value = roundfloat(getNumeric(document.Form1.txtDiscountPer.value) * getNumeric(document.Form1.txtPricePerUnit.value) / 100,2);
                        }
                    else
                        {    
                            document.Form1.txtDiscountPer[jIdx].value = getNumeric(document.Form1.txtDiscountPer[jIdx].value);
                                                    document.Form1.txtDiscountAmt[jIdx].value = roundfloat(getNumeric(document.Form1.txtDiscountPer[jIdx].value) * getNumeric(document.Form1.txtPricePerUnit[jIdx].value) / 100,2);
                       }
                CalcItemAmount(jIdx);
            }
    //=== End - Invoice Value ============================================================

	// ================= Value Computation Functions =================================
			function GetCurrConvRate()
				{
				    <%If intMode = 0 Then Response.Write("return;" & vbNewLine) %>
				    var jValue;
				    
				    if(document.Form1.cboCurrency != null && document.Form1.txtConRateINR != null) 
				        {
                            jValue = InvoiceEntry.GetCurrencyConversionRate(document.Form1.cboCurrency.value).value;
                            if(jValue != null) document.Form1.txtConRateINR.value = jValue;
                        }
				    if( getNumeric(document.Form1.txtConRateINR.value) <= 0) document.Form1.txtConRateINR.value = 1;
				}
			function CalcValue()
				{
                
					var f = document.Form1;
				    document.Form1.txtConRateINR.value = getNumeric(document.Form1.txtConRateINR.value);
				    if( getNumeric(document.Form1.txtConRateINR.value) <= 0) GetCurrConvRate();

					CalcGoodsValueINR();
					
					// Calculate Price Components
                    CalcDiffValues(0, "Freight");
                    CalcDiffValues(0, "Insurance");
                    CalcDiffValues(0, "Duty");
                    CalcDiffValues(0, "Forwarding");
                    CalcDiffValues(0, "Commission");
                    CalcDiffValues(0, "Discount");
                    CalcDiffValues(0, "OtherDdn");
                    CalcDiffValues(0, "HandlingCharges");
                    CalcDiffValues(0, "AdditionalCharges");
                    CalcDiffValues(0, "POAdvances");

					// Calculate Total Value
					CalcTotalValues();
				}
                
			function CalcDiffValues(jDir, objName)
				{
					var objForex, objINR;
					objForex = eval('document.Form1.txtv' + objName + '');
					objINR = eval('document.Form1.txtv' + objName + 'INR');
                    if(objINR == null || objForex == null) return;

		            if(getNumeric(document.Form1.txtConRateINR.value) <= 0) GetCurrConvRate();

					if(jDir)        // Value in INR
					    {
					            if(objINR != null && document.Form1.txtConRateINR != null)
					                {
					                    objINR.value = getNumeric(objINR.value);
					                    objForex.value = roundfloat( getNumeric(objINR.value) / getNumeric(document.Form1.txtConRateINR.value), 3);
					                }
					    }
					    else        // Value in Forex
					        { 
					            objForex.value = getNumeric(objForex.value);
					            if(objINR != null && document.Form1.txtConRateINR != null)
							        objINR.value = roundfloat( getNumeric(document.Form1.txtConRateINR.value) * getNumeric(objForex.value), 3);
					        }
                    CalcTotalValues();
				}

			function CalcTotalValues()
				{
                    CalcTotalInvoice();
                    CalcTotalFOB();
                }
                
			function CalcGoodsValue()
				{
                    // Calculate Goods & Invoice Value
                    if(document.Form1.txtvGoodsValue == null) return;

                    document.Form1.txtvGoodsValue.value = roundfloat(CalcArrayTotal(document.Form1.txtNetValue),2);
                    document.Form1.hdTotalOrderQty.value = CalcArrayTotal(document.Form1.txtShippedQty);
                    <%
                        If intPOTypeID = 26 Or intPOTypeID = 76 Then
                            Response.Write("InvoiceTaxDetails_GetTaxAmount();" & vbNewLine)
                            Response.Write("InvoiceTaxDetails_GetNetInvoiceValue();" & vbNewLine)
                        Else
                            Response.Write("CalcGoodsValueINR();" & vbNewLine)
        		            Response.Write("CalcTotalValues();" & vbNewLine)
                       End if
                    %>
                }
                
			function CalcGoodsValueINR()
				{
		            if(document.Form1.txtvGoodsValueINR != null && document.Form1.txtConRateINR != null)
				        document.Form1.txtvGoodsValueINR.value = roundfloat( getNumeric(document.Form1.txtConRateINR.value) * getNumeric(document.Form1.txtvGoodsValue.value), 2);
				}
                
            function InvoiceCalculations_SetRadioValue(rdVal, hdObj, jCalledFrom)
                {
                    hdObj.value = rdVal;
					if(jCalledFrom==2) CalcTotalFOB();
					    else CalcTotalInvoice();
                }
                
			function CalcTotalInvoice()
				{
    				var f=document.Form1;
    				if(f.txtvInvoiceValue == null) return;
                    f.txtvInvoiceValue.value = getNumeric(f.txtvGoodsValue.value) 
                        + ( (getInteger(f.hdInvFreight.value) == 2) ? 0 - getNumeric(f.txtvFreight.value) : ( (getInteger(f.hdInvFreight.value) == 1) ? getNumeric(f.txtvFreight.value) : 0 ) )
                        + ( (getInteger(f.hdInvInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsurance.value) : ( (getInteger(f.hdInvInsurance.value) == 1) ? getNumeric(f.txtvInsurance.value) : 0 ) )
                        + ( (getInteger(f.hdInvDuty.value) == 2) ? 0 - getNumeric(f.txtvDuty.value) : ( (getInteger(f.hdInvDuty.value) == 1) ? getNumeric(f.txtvDuty.value) : 0 ) )
                        + ( (getInteger(f.hdInvForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwarding.value) : ( (getInteger(f.hdInvForwarding.value) == 1) ? getNumeric(f.txtvForwarding.value) : 0 ) )
                        + ( (getInteger(f.hdInvCommission.value) == 2) ? 0 - getNumeric(f.txtvCommission.value) : ( (getInteger(f.hdInvCommission.value) == 1) ? getNumeric(f.txtvCommission.value) : 0 ) )
                        + ( (getInteger(f.hdInvDiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscount.value) : ( (getInteger(f.hdInvDiscount.value) == 1) ? getNumeric(f.txtvDiscount.value) : 0 ) )
                        + ( (getInteger(f.hdInvOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdn.value) : ( (getInteger(f.hdInvOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdn.value) : 0 ) )
                        + ( (getInteger(f.hdInvHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingCharges.value) : ( (getInteger(f.hdInvHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingCharges.value) : 0 ) )
                        + ( (getInteger(f.hdInvAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalCharges.value) : ( (getInteger(f.hdInvAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalCharges.value) : 0 ) )
                        + ( (getInteger(f.hdInvPOAdvances.value) == 2) ? 0 - getNumeric(f.txtvPOAdvances.value) : ( (getInteger(f.hdInvPOAdvances.value) == 1) ? getNumeric(f.txtvPOAdvances.value) : 0 ) );
                    f.txtvInvoiceValue.value = roundfloat(f.txtvInvoiceValue.value,2);;
                    if(f.txtvInvoiceValueINR != null) {
                            f.txtvInvoiceValueINR.value = getNumeric(f.txtvGoodsValueINR.value) 
                                + ( (getInteger(f.hdInvFreight.value) == 2) ? 0 - getNumeric(f.txtvFreightINR.value) : ( (getInteger(f.hdInvFreight.value) == 1) ? getNumeric(f.txtvFreightINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsuranceINR.value) : ( (getInteger(f.hdInvInsurance.value) == 1) ? getNumeric(f.txtvInsuranceINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvDuty.value) == 2) ? 0 - getNumeric(f.txtvDutyINR.value) : ( (getInteger(f.hdInvDuty.value) == 1) ? getNumeric(f.txtvDutyINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwardingINR.value) : ( (getInteger(f.hdInvForwarding.value) == 1) ? getNumeric(f.txtvForwardingINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvCommission.value) == 2) ? 0 - getNumeric(f.txtvCommissionINR.value) : ( (getInteger(f.hdInvCommission.value) == 1) ? getNumeric(f.txtvCommissionINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvDiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscountINR.value) : ( (getInteger(f.hdInvDiscount.value) == 1) ? getNumeric(f.txtvDiscountINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdnINR.value) : ( (getInteger(f.hdInvOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdnINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingChargesINR.value) : ( (getInteger(f.hdInvHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingChargesINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalChargesINR.value) : ( (getInteger(f.hdInvAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalChargesINR.value) : 0 ) )
                                + ( (getInteger(f.hdInvPOAdvances.value) == 2) ? 0 - getNumeric(f.txtvPOAdvancesINR.value) : ( (getInteger(f.hdInvPOAdvances.value) == 1) ? getNumeric(f.txtvPOAdvancesINR.value) : 0 ) );
                            f.txtvInvoiceValueINR.value = roundfloat(f.txtvInvoiceValueINR.value,2);
                        }
                    ShowInvoiceValuesInfo();
				}

                function SetRemarks(Remarks)
                {
                var remarks=document.getElementById('txtRemarks');
                remarks.value=Remarks;
       
                }

			function ShowInvoiceValuesInfo()
				{
				    if(document.all.exInvoiceValuesInfo == null) return;
				    
				    var jVal,ss, str = '<%=cboCurrency.SelectedItem.Text%>';
                    str = GetValueByID('cboCurrency', 'cbo');
				    if(document.Form1.cboCurrency != null) 
                    
                    if(document.Form1.txtvInvoiceValue != null)
                            jVal = document.Form1.txtvInvoiceValue.value;
                    else jVal = InvoiceTaxDetails_GetFinalInvoiceValue();
			        str += (IsBlank(str) ? '' : ' ') + InvoiceEntry.FormatInvoiceAmount(jVal,2).value;
                    str='Total Qty: '+GetValueByID('hdTotalOrderQty')+'&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;' + str;
			        document.all.exInvoiceValuesInfo.innerHTML = str;
				}
				
			function CalcTotalFOB()
				{
    				var f=document.Form1;
    				if(f.txtvFOBValue==null) return;
                    f.txtvFOBValue.value = getNumeric(f.txtvGoodsValue.value) 
                        + ( (getInteger(f.hdFOBFreight.value) == 2) ? 0 - getNumeric(f.txtvFreight.value) : ( (getInteger(f.hdFOBFreight.value) == 1) ? getNumeric(f.txtvFreight.value) : 0 ) )
                        + ( (getInteger(f.hdFOBInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsurance.value) : ( (getInteger(f.hdFOBInsurance.value) == 1) ? getNumeric(f.txtvInsurance.value) : 0 ) )
                        + ( (getInteger(f.hdFOBDuty.value) == 2) ? 0 - getNumeric(f.txtvDuty.value) : ( (getInteger(f.hdFOBDuty.value) == 1) ? getNumeric(f.txtvDuty.value) : 0 ) )
                        + ( (getInteger(f.hdFOBForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwarding.value) : ( (getInteger(f.hdFOBForwarding.value) == 1) ? getNumeric(f.txtvForwarding.value) : 0 ) )
                        + ( (getInteger(f.hdFOBCommission.value) == 2) ? 0 - getNumeric(f.txtvCommission.value) : ( (getInteger(f.hdFOBCommission.value) == 1) ? getNumeric(f.txtvCommission.value) : 0 ) )
                        + ( (getInteger(f.hdFOBDiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscount.value) : ( (getInteger(f.hdFOBDiscount.value) == 1) ? getNumeric(f.txtvDiscount.value) : 0 ) )
                        + ( (getInteger(f.hdFOBOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdn.value) : ( (getInteger(f.hdFOBOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdn.value) : 0 ) )
                        + ( (getInteger(f.hdFOBHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingCharges.value) : ( (getInteger(f.hdFOBHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingCharges.value) : 0 ) )
                        + ( (getInteger(f.hdFOBAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalCharges.value) : ( (getInteger(f.hdFOBAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalCharges.value) : 0 ) )
                        + ( (getInteger(f.hdFOBPOAdvances.value) == 2) ? 0 - getNumeric(f.txtvPOAdvances.value) : ( (getInteger(f.hdFOBPOAdvances.value) == 1) ? getNumeric(f.txtvPOAdvances.value) : 0 ) );
                    f.txtvFOBValue.value = roundfloat(f.txtvFOBValue.value,2);;

                    if(f.txtvFOBValueINR != null) {
                            f.txtvFOBValueINR.value = getNumeric(f.txtvGoodsValueINR.value) 
                                + ( (getInteger(f.hdFOBFreight.value) == 2) ? 0 - getNumeric(f.txtvFreightINR.value) : ( (getInteger(f.hdFOBFreight.value) == 1) ? getNumeric(f.txtvFreightINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsuranceINR.value) : ( (getInteger(f.hdFOBInsurance.value) == 1) ? getNumeric(f.txtvInsuranceINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBDuty.value) == 2) ? 0 - getNumeric(f.txtvDutyINR.value) : ( (getInteger(f.hdFOBDuty.value) == 1) ? getNumeric(f.txtvDutyINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwardingINR.value) : ( (getInteger(f.hdFOBForwarding.value) == 1) ? getNumeric(f.txtvForwardingINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBCommission.value) == 2) ? 0 - getNumeric(f.txtvCommissionINR.value) : ( (getInteger(f.hdFOBCommission.value) == 1) ? getNumeric(f.txtvCommissionINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBDiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscountINR.value) : ( (getInteger(f.hdFOBDiscount.value) == 1) ? getNumeric(f.txtvDiscountINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdnINR.value) : ( (getInteger(f.hdFOBOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdnINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingChargesINR.value) : ( (getInteger(f.hdFOBHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingChargesINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalChargesINR.value) : ( (getInteger(f.hdFOBAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalChargesINR.value) : 0 ) )
                                + ( (getInteger(f.hdFOBPOAdvances.value) == 2) ? 0 - getNumeric(f.txtvPOAdvancesINR.value) : ( (getInteger(f.hdFOBPOAdvances.value) == 1) ? getNumeric(f.txtvPOAdvancesINR.value) : 0 ) );
                            f.txtvFOBValueINR.value = roundfloat(f.txtvFOBValueINR.value,2);
                        }
				}
			function SetDBKFields(jDBKApplicable)
			    {
			        document.Form1.chkDBKApplicable.checked = jDBKApplicable;
			        if(document.Form1.txtDBKAmount != null) document.Form1.txtDBKAmount.style.visibility = ( jDBKApplicable ? '' : 'hidden');
			        if(document.all.ancCalcDBK != null) document.all.ancCalcDBK.style.visibility = ( jDBKApplicable ? '' : 'hidden');
			    }	
		    function CalcDBK()
		        {
		            <%
		                If intPOTypeID < 20 Then Response.Write("return;" & vbNewLine)
		                If intPOTypeID <> 26 And intPOTypeID <> 76 Then 
		                    Response.Write("if( document.Form1.chkDBKApplicable != null && !document.Form1.chkDBKApplicable.checked ) return;" & vbNewLine)
		                End If
		            %>
                    winObj = window.open("InvoiceDBKEntry.aspx?OptionID=<%=strOptionID%>&InvHdrID=<%=strpRowID%>");
		        }
		    
		// ===============================================================================

        function UpdateRemarks(sButton)
	    {
            SetAttributeByID(sButton, 'btn', 'click', '');
            return;
        }

    //=== Save Details ===================================================================
   function callSubmit(sButton,iAction)
	 {
	    var l, strTemp = '', strTemp1 = '';
        if(IsBlank(document.Form1.txtInvNo.value) && <%=Iif(CommonFxn.CodeGenerationLogic.IsFeedable("71"),1,0)%> == 1) {
	        alert('Please specify <%=strInvoiceNoCaption%>!');
	        document.Form1.txtInvNo.focus();
	        return;
        }
        if(IsBlank(document.Form1.txtInvDate.value) )  {
	        alert('Invoice Date Can not be Blank!');
	        document.Form1.txtInvDate.focus();
	        return;
        }

        <% if Not blnMakeFieldOptional then %>
        if(IsBlank(document.Form1.txtPortofLoading.value) ) {
            alert('Port of Loading Can not be Blank!');
            document.Form1.txtPortofLoading.focus();
            return;
        }
        if(IsBlank(document.Form1.txtPortofDischrge.value) ) {
            alert('Port of Discharge Can not be Blank!');
            document.Form1.txtPortofDischrge.focus();
            return;
        }
        <% End if %>

        <% if blnPODelayRemarks then %>
            if(IsBlank(GetValueByID('txtETD')) ) {
                alert('Invoice ETD Date cannot be blank!');
                document.Form1.txtETD.focus();
                return false;
            }
            if(!ValidateDelayRemark() ) {
                alert('Delay Reason Can not be Blank!');                
                return;
            }
        <% End if %>

        if(!InvoicePackDetails_Save('<%=blnItemRelation.toString() %>')) return;
        if(!InvoiceTaxDetails_Save()) return;

        <%if Trim(dtHdr.Rows(0).Item("pRowID")) <> "" and dtItemDtl.rows.count > 0 then %>	
            if(!SaveItemDetails()) return;
	    <%End if%>

        // --- Check If Can Ready --------------------------------
        if(iAction == 1) if(!ValidateInvoice2bReady()) return;
        // -------------------------------------------------------

        // --- Prompt For Change / Cancel Reason ------------------
        if(!ChangePOLogStatus(sButton)) return;
        // -------------------------------------------------------

        <%If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 0 then%>
            if(iAction == 1) {
                if(confirm('Do you want to link this Invoice to Vessel?')) 
                document.Form1.hdLinkInvoiceToVessel.value = 1;
            }
        <%End If%>

        SetAttributeByID(sButton, 'btn', 'click', '');

        return;
      }

      function ValidateDelayRemark(){
        var loop = 0;    
        loop = ((document.Form1.hdpRowID.length == undefined || document.Form1.hdpRowID.length == undefined) ? 1 : document.Form1.hdpRowID.length) ;       

        for(k=0; k < loop; k++){            
            if (compareDateV5(GetValueByID('hdLatestDelDt_' + k), GetValueByID('txtETD'), 0) < 0 && IsBlank(GetValueByID('txtDelayRemarks_' + k))) {
                SetAttributeByID('txtDelayRemarks_' + k,'','focus','');
                return false;
            }           
        }
        return true;
      }

    function ValidateInvoice2bReady()
        {
                <%
                    If dtHdr.Rows.Count > 0 Then
                        Dim strFldName, strFldText as string
                        strFldName = ""
                        Select Case Val(dtHdr.Rows(0).Item("ShipmentActual"))
                            Case 3          '' Invoice Made (Ex-factory Date)
                                strFldName = "txtExFactoryDt" : strFldText = "Ex-factory"
                            Case 4          '' Invoice Made (Goods Receiving Date)
                                strFldName = "txtGRDate" : strFldText = "Goods Receiving"
                            Case 5          '' Invoice Made (Documents Receiving Date)
                                strFldName = "txtDRDate" : strFldText = "Documents Receiving"
                        End Select
                        If Trim(strFldName) <> "" Then
                            Response.Write("if(IsBlank(document.Form1." & Trim(strFldName) & ".value) ) {" & vbNewLine)
                            Response.Write("alert('" & strFldText & " Date cannot be blank!');" & vbNewLine)
                            Response.Write("document.Form1." & Trim(strFldName) & ".focus();" & vbNewLine)
                            Response.Write("return false;" & vbNewLine)
                            Response.Write("}" & vbNewLine)
                        End If
                    End If

                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 AndAlso Not blnMakeFieldOptional Then
                        Response.Write("if(IsBlank(document.Form1.txtETD.value) ) {" & vbNewLine)
                        Response.Write("alert('Invoice ETD Date cannot be blank!');" & vbNewLine)
                        Response.Write("document.Form1.txtETD.focus();" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)

                        Response.Write("if(IsBlank(document.Form1.txtInvVesselDescr.value) ) {" & vbNewLine)
                        Response.Write("alert('Vessel Name cannot be blank!');" & vbNewLine)
                        Response.Write("document.Form1.txtInvVesselDescr.focus();" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                    End If
                %>

            <%If blnShowPackDetails And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) < 1 Then%>
                if(getNumeric(document.Form1.txtTotCarton.value) == 0) {
                    alert('Please specify No of Carton!');
                    document.Form1.txtTotCarton.focus();
                    return false;
                }
            <%End If%>

            if(!CheckIfInvoiceHasItems()) return false;
            if(!CheckPOItemStatus()) return false;
            
            return true;
       }
    function CheckPOItemStatus()
      {
            var k, intPOStatus, strDeviationString= '';

              if(document.Form1.hdPOItemStatus == null) return false;
              if(document.Form1.hdPOItemStatus.length == null)
			        {
					    intPOStatus = getNumeric(document.Form1.hdPOItemStatus.value);
					    if(!document.Form1.chkRemove.checked && (intPOStatus == 20 || intPOStatus == 50))
					        {
	                          strDeviationString = 'The invoice has item(s) marked in red, which are are '
	                            + ( (intPOStatus==50) ? 'Cancelled' : 'On Hold' )
	                            + '\n\nYou are requested to contact the respective merchandiser(s) before accepting the invoice.';
	                          alert(strDeviationString);
	                          return false;
			                }
			        }
			else
			    {
			        for(k=0;k<document.Form1.hdPOItemStatus.length;k++)
						{
						    intPOStatus = getNumeric(document.Form1.hdPOItemStatus[k].value);
						    if(!document.Form1.chkRemove[k].checked && (intPOStatus == 10 || intPOStatus == 20 || intPOStatus == 50))
						        {
		                          strDeviationString = 'The invoice has PO(s) and/or item(s) marked in red, which are are '
		                            + ( (intPOStatus==50) ? 'Cancelled' : ( (intPOStatus==20) ? 'Cancelled' : 'Not Ready' ) )
		                            + '\n\nYou are requested to contact the respective merchandiser(s) before accepting the invoice.';
		                          alert(strDeviationString);
		                          return false;
						        }
						}
	            }
        return true;
      }

    function CheckIfInvoiceHasItems()
      {
            var intchkRem = 0, k;
            var strVal= '';
            
              if(document.Form1.chkRemove == null) return false;
			    {
			        if(document.Form1.chkRemove.checked)
			            {
			                alert("Atleast ONE Item is MUST!!");
			                return false;
			            } 
			else
			    {
			        for(k=1;k<=document.Form1.chkRemove.length;k++)
						{
						    if(!document.Form1.chkRemove[k-1].checked)
						        {
						            intchkRem ++;
						            break;
						        }
						}
					<%if dtItemDtl.rows.count > 1 then %>	
    						{
                              if(intchkRem == 0)
			                      {
			                        alert("Atleast ONE Item is MUST!!");
			                        return false;
			                      }
						    }
					<%End if %>
	            }
	       }
        return true;
      }

    function ChangePOLogStatus(sButton)
        {
            if(document.Form1.cboPOLogStatus == null) return true;
            if(!ValidatePOLogisticDelayReason()) return false;
	        if(allTrim(document.Form1.cboPOLogStatus.value) == allTrim(document.Form1.hdPOLogStatusID.value)) return true;

            
	        var jChangeReason = '', jCancelID='', jCancelDs='';
            arr = document.Form1.hdChangeReason.value.split('|');
            if(arr.length > 1)
            { jCancelID = arr[0]; jCancelDs = arr[1]; }

            jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=375&OptionID=<%=strOptionID%>&CancelID='+jCancelID+'&CancelDs='+jCancelDs+'&ReturnField=hdChangeReason&PostActionButton=' + sButton + '', 'Specify Reason...', 1, false, false, 380, 200);
            return false;
        }
  
    function ValidatePOLogisticDelayReason()
        {
		    if(document.Form1.cboPOLogStatus == null) return true;
		    if(document.Form1.hdPOLogisticDelayID == null) return true;
		    if(IsBlank(document.Form1.hdPOLogisticDelayID.value)) return true;

		    if(allTrim(document.Form1.hdPOLogisticDelayID.value) == allTrim(document.Form1.cboPOLogStatus.value)) return true;
		    if(confirm("Some of the item(s) are delayed, whereas the PO Logistic Status is not marked as 'Delayed'.\n\n.Click 'OK' to change the status and continue with Saving.\nClick 'Cancel' to continue with saving."))
		            document.Form1.cboPOLogStatus.value = document.Form1.hdPOLogisticDelayID.value;

            return true
        }

        function ShowPOLogisticDelayReason()
            {
			    if(document.all.lblPOLogStatus == null) return;
			    if(document.Form1.cboPOLogStatus == null) return;
			    if(document.Form1.hdPOLogisticDelayID == null) return;
			    if(IsBlank(document.Form1.hdPOLogisticDelayID.value)) return;

			    var isError = (allTrim(document.Form1.hdPOLogisticDelayID.value) != allTrim(document.Form1.cboPOLogStatus.value));
			    document.all.lblPOLogStatus.style.color = (isError ? "red" : "");
			    document.all.lblPOLogStatus.style.fontWeight = (isError ? "Bold" : "");

			    document.all.cboPOLogStatus.style.color = (isError ? "red" : "");
			    // document.all.cboPOLogStatus.style.fontWeight = (isError ? "Bold" : "");

            }

    function SaveItemDetails()
        {
             var k, str = '', jFldSep = '!~|';
             if(document.Form1.hdpRowID == null) return;
             
             if(document.Form1.hdpRowID.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID.value
                            + jFldSep + document.Form1.txtShippedQty.value
                            + jFldSep + document.Form1.txtPricePerUnit.value
                            + jFldSep + document.Form1.txtDiscountPer.value
                            + jFldSep + document.Form1.txtDiscountAmt.value
                            + jFldSep + document.Form1.txtNetPrice.value
                            + jFldSep + document.Form1.txtNetValue.value
                            + jFldSep + document.Form1.hdSizeWiseQty.value
                            + jFldSep + ((document.Form1.chkRemove.checked) ? 1 : 0)
                            + jFldSep + document.Form1.txtAvgPricePerUnit.value
                            + jFldSep + document.Form1.hdInvItemDescr.value
                            + jFldSep + GetValueByID('hdInvCommodities_0');
                            <% if blnPODelayRemarks Then %>
                            str += jFldSep + GetValueByID('txtDelayRemarks_0');
                            <% End If %>
                    }
                else
                    {
                        for(k=0;k<document.Form1.hdpRowID.length;k++)
                           {  
                                str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID[k].value 
                                    + jFldSep + document.Form1.txtShippedQty[k].value
                                    + jFldSep + document.Form1.txtPricePerUnit[k].value
                                    + jFldSep + document.Form1.txtDiscountPer[k].value
                                    + jFldSep + document.Form1.txtDiscountAmt[k].value
                                    + jFldSep + document.Form1.txtNetPrice[k].value
                                    + jFldSep + document.Form1.txtNetValue[k].value
                                    + jFldSep + document.Form1.hdSizeWiseQty[k].value
                                    + jFldSep + ((document.Form1.chkRemove[k].checked) ? 1 : 0)
                                    + jFldSep + document.Form1.txtAvgPricePerUnit[k].value
                                    + jFldSep + document.Form1.hdInvItemDescr[k].value
                                    + jFldSep + GetValueByID('hdInvCommodities_' + k);
                                    <% if blnPODelayRemarks Then %>
                                    str += jFldSep + GetValueByID('txtDelayRemarks_' + k);
                                    <% End If %>
                          }
                    }
            document.Form1.hdDtlValues.value = str;
            return true;          
        }

    function MRApprovalJS()
	    {
		    if(document.Form1.btnMRApproval != null) document.Form1.btnMRApproval.click();
	    }
    //=== End - Save Details =============================================================
    
    //=== Open Masters / Help ============================================================
        function CopyFinalDestination()
            {
                if(IsBlank(GetValueByID('txtFDestination')))
                    SetValueByID('txtFDestination', '', GetValueByID('txtPortofDischrge'));
            }
//	    function OpenPOEntry()
//	        {
//                var sVal = GetValueByID('hdPOID');
//	            if(!IsBlank(sVal)) CallForm('BPO', sVal);
//	        }

	    function OpenDtlHelp()
	        {
	            var jPOSelection='', LRID='';    
	        if("<%=Trim(strpRowID)%>" == '')
	            {          
                    if (document.Form1.cboLR != undefined)
                        LRID = document.Form1.cboLR.value;
                    else if (document.Form1.HdlrID != null)
                        LRID = document.Form1.HdlrID.value; 
                    
                if (IsBlank(LRID)) return;
                else
                    {
                     jPOSelection = LRID
                        +'|~!'+ document.Form1.txtCustomerID.value
                        +'|~!'+ document.Form1.txtVendorID.value
                        +'|~!'+ document.Form1.txtCompanyID.value
                        +'|~!'+ document.Form1.txtPOType.value;
                    }
                }
	        window.open("InvoicePOHelp.aspx?OptionID=<%=strOptionID%>&HdrID=<%=Trim(strpRowID)%>&POSelection="+jPOSelection+"");
	        }
        function OpenHelp(HelpID, TextID, TextDS, SearchOn)
	        {
	            window.open("../helps/HelpForm.aspx?HelpNo="+ HelpID +"&IdField="+TextID+"&TextField="+TextDS+"&TextAlso=T&SearchOn="+SearchOn+"","_blank","toolbars=no, scrollbars, status=yes, width=450, height=360");
	        }

	 function OpenAssEntry(jAType, jSection)
	    {
	        var jAssoType = '', jAssoID = ''; 
	        switch (jAType) {
	            case 2:        // Company
	                    jAssoType = '91';
	                    jAssoID = document.Form1.txtCompanyID.value; 
	                    break;
	            case 1:        // Vendor
	                    jAssoType = '02';
	                    jAssoID = document.Form1.txtVendorID.value; 
	                    break;
	            default:       // Customer
	                    jAssoType = '01';
	                    jAssoID = document.Form1.txtCustomerID.value; 
	                    break;
                }
            if(!IsBlank(jAssoID)) CallForm('ASSE', jAssoType, jAssoID, jSection);
                
        }
	        
	    function CallForm(jGenID, jRowID, jType, jIndex)
		    {
        		switch (jGenID) {
			        case 'ASSR' :     // Associate Right
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'ASSE' :     // Associate Entry
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID="+jType+"&Mode=1&Param=1|"+(jIndex==null ? "" : jIndex)+"","_blank","toolbar=no, status=yes, scrollbars");           
        				    break;
        		    case 'TEAM' :     // LR
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
        		    case 'SUBT' :     // LR
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType="+jRowID+"&pRowID="+jType+"&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param="); //,"_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
            		case 'HIS':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/FeedbackList.aspx?OptionID=<%=strOptionID%>&POItemDtlRowID="+jRowID+"");
            				break;
        		    case 'ITEM' :     // Item
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
        		    case 'SET':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'TNA':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SamplingTnA.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>");
        				    break;
        		    case 'CAL':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
        				    break;
        		    case 'SPECS':
        		            window.open("SmplTechSpec.aspx?OptionID=<%=strOptionID%>&TemplateTypeID="+jType+"&SRID=<%=strpRowID%>&pRowID="+jRowID+"&Mode=<%=intMode%>","Image","toolbars=no, scrollbars=no, status, width=480, height=200");
        				    break;		
        		    case 'AWB':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionID=301034000&HdrID="+jRowID+"&pRowID="+jType+"");
        				    break;
        		    case 'VESSEL':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
        				    break;
                    case 'CLMNAV':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimNav.aspx?OptionID=301042000&SelectPayDtlID="+jRowID+"&Mode=2&Param=");
                            break;
                    case 'CLM' : 
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionID=301042000&pRowID="+jRowID+"&AddInvID="+jType+"&Mode=2&Param=");
                            break;
                    case 'CLM' :
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionId=301042000&AddInvID='+jRowID+'&Mode=2&Param=','_blank','toolbar=no, status=yes, scrollbars");
                            break;
   			        default :
			                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
		               }
			    return;
	        }
         function PrintDOC(jDocID, jMode,jModule)
		    { 

                   switch (jMode)
                        {
                         case 0 :    
        				       window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType="+jDocID+"");
        				       break;
                         case 1 :     
        				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module="+jModule+"&rptType="+jDocID+"");
        				        break;
                          default :
                                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType="+jDocID+"");
                          } 
            return;         
		    }
         function CallHistory()
		    { 
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=22&Type=ST","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
		    }
    	//---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
	    function ConfirmInvDelete()
			{
			    var InvNo, jMsg='';
			    InvNo = '<%=Trim(dtHdr.Rows(0).Item("InvNo"))%>';
			       {
			            jMsg = 'Are you sure to DELETE the Invoice No. "' + InvNo +'"';
			       } 
			    if(!IsBlank(jMsg) && !confirm(jMsg)) return false;
                return true;
			}

        function OpenNotifyPartyHelp(AssoType, AssoID)
        {
            var sSearchOn = "AssoMainID = '" + AssoType + "' And AssoID = '" + AssoID + "' And pRowID Not IN ('<% = Trim(dtHdr.Rows(0).Item("NotifyPartyID")) %>')";
            jsOpenHelp('1059','txtDescrFromHelp2','hdIDFromHelp2','btnDescrFromHelp', sSearchOn, -1, 6);
        }

        function ValueSelectedFromHelp() {
            var sID, sDs, sEarlierID;

            // --- Intialize Variables --------------------------------------
            sDs = GetValueByID('txtDescrFromHelp2'); sID = GetValueByID('hdIDFromHelp2');
            if (IsBlank(sDs)) return;

            SetValueByID('txtDescrFromHelp2', '', ''); SetValueByID('hdIDFromHelp2', '', '');
            // --------------------------------------------------------------
            
            // --- Append Selected Value ------------------------------------
            sEarlierID = GetValueByID('hdNotifyPartyIDs');
            if (sEarlierID.indexOf(sID) >= 0) return;
            GetObjectByID('txtNotifyParty').value += (IsBlank(GetValueByID('txtNotifyParty')) ? "" : ", ") + sDs;
            GetObjectByID('hdNotifyPartyIDs').value += (IsBlank(GetValueByID('hdNotifyPartyIDs')) ? "" : ",") + sID;
            // --------------------------------------------------------------
        }
    //=== End Masters / Help =============================================================
        </script>
    </div>
    <form id='Form1' method='post' runat='server'>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <!--============== Invoice Header =================================================================-->
    <table cellpadding='2' cellspacing='0' width='100%' border='0'>
    <%  'Apply Header Footer 23June2015(By DK)
        FrontObject.GetPageHeader("ClaimEntry", False, False, 4, 3, "<a id='Top'>&nbsp;Invoice Details</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")
    %>
        
        <tr height='26'>
      
      <td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom">
            
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
            <td nowrap colspan='3' align='right' class="BorderBottom BorderRight">
                <table cellpadding="0" cellspacing="0" width="100%" border="0">
                    <tr>
                    
                        <td nowrap align="right">
                      
                      &nbsp;&nbsp;
                        </td>
                        <%If mnuDocPrint.DisplayVisible Then%>
                        <td style="width: 70%; height: 15px; text-align: right;">
                            <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                                CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                                VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
                        </td>
                        <%End If%>
                    </tr>
                </table>
            </td>
        </tr>
        <!----- Invoice No, LR, & Date ----------------------->
        <tr>
            <td colspan='2' class="BorderLeft BorderRight BorderBottom questext2" nowrap="nowrap"
                valign="middle" width="2%">
                <%Response.Write("&nbsp;" & strInvoiceNoCaption & "&nbsp;" & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), "<sup>*</sup>", ""))%>
            </td>
            <td class="BorderRight BorderBottom" width="38%">
                <%--<%Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable("71"), " ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("InvNo"), "'", "&#39;") & "' style='width: 100%'/>")%>--%>
            <%Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), " ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("InvNo"), "'", "&#39;") & "' style='width: 100%'/>")%>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                <%
                    Response.Write("&nbsp;")
                    If Trim(strpRowID) = "" Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='AncHomePage'>")
                    End If
                    Response.Write("L R</a>&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
            <asp:HiddenField ID="hdnQtyConfirmation" runat="server"></asp:HiddenField>
                <asp:DropDownList ID="cboLR" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="9">
                </asp:DropDownList>
                <%
                    If Not cboLR.Visible Then
                        If cboLR.Items.Count > 0 Then
                            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SUBT" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & cboLR.SelectedValue & Chr(34) & ")'>" & cboLR.SelectedItem.Text & "</a>")
                            Response.Write("<input type='hidden' name='HdlrID' id='HdlrID' value='" & cboLR.SelectedItem.Value & "'/>")
                        End If
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                &nbsp;Invoice Date<sup>*</sup>
            </td>
            <td class="BorderRight BorderBottom" width="18%">
                <%
                    'Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                    Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt")), ,, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                %>
            </td>
        </tr>
        <%
            ' ----- Customer, Ex-Factory, & Goods Receiving Date --------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' colspan='2' valign='middle' class='BorderLeft BorderBottom questext2'>&nbsp;" & IIf(intPOTypeID > 50, "Company", "Customer") & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
            If intPOTypeID > 50 Then
                Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(2," & Chr(34) & "" & Chr(34) & ")'>")
                Response.Write("" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
            Else
                Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(0," & Chr(34) & "" & Chr(34) & ")'>")
                Response.Write("" & dtHdr.Rows(0).Item("Customer") & "</a>")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Ex-factory&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtExFactoryDt", "hdExFactoryDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExFactoryDt")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='12%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Goods Receiving&nbsp;</td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtGRDate", "hdGRDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("GoodRecDt")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Vendor, ETD, & Docs Receiving Date --------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' colspan='2' valign='middle' class='BorderLeft BorderBottom questext2'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
            If intPOTypeID > 20 And intPOTypeID < 50 Then
                Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(2," & Chr(34) & "" & Chr(34) & ")'>")
                Response.Write("" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
            Else
                Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(1," & Chr(34) & "" & Chr(34) & ")'>")
                Response.Write("" & dtHdr.Rows(0).Item("Vendor") & "</a>")
               
            End If

            If intPOTypeID = 41 Then
                Response.Write("<br /><a class='questext' href='javascript:OpenAssEntry(1," & Chr(34) & "" & Chr(34) & ")'>")
               Response.Write("" & dtHdr.Rows(0).Item("Vendor") & "</a>")
              
            End If

            Response.Write("<input type='hidden' name='txtPOType' id='txtPOType' value='" & dtHdr.Rows(0).Item("POType") & "' />")
            Response.Write("<input type='hidden' name='txtCustomerID' id='txtCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
              Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
            Response.Write("<input type='hidden' name='txtCompanyID' id='txtCompanyID' value='" & dtHdr.Rows(0).Item("CompanyID") & "' />")

            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;ETD&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtETD", "hdETD", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='12%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~04")) & " </td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtDRDate", "hdDRDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DcoumentRecDt")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- ______ , FCR No., & FCR Date --------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' colspan='2' valign='middle' class='BorderLeft BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
            Response.Write("&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~06")) & " </td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' id='txtFCRNo' name='txtFCRNo' maxlength='50' class='InputNoBorder questext2 ' " & IIf(intMode > 0, " ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("FCRNo"), "'", "&#39;") & "' style='width: 100%'/>")
            Response.Write("</td>")

            Response.Write("<td nowrap width='12%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~05")) & " </td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtFCRDate", "hdFCRDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("FCRDate")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")
        %>
        <!----- PO Number --------------------------------->
        <%If Trim(strpRowID) <> "" Then%>
        <!----- PO QA Status ---------------------->
        <tr>
            <td colspan='2' width="2%" class="BorderLeft BorderRight BorderBottom" nowrap valign="middle">
                <%
                    Response.Write("&nbsp;<a id='lblPOLogStatus' href='javascript:CallForm(" & Chr(34) & "370" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questext2'>PO Logistic Status</a>&nbsp;")
                %>
            </td>
            <td width="28%" class="BorderBottom">
                <asp:DropDownList ID="cboPOLogStatus" runat="server" Height="22" Width="70%" Font-Size="X-Small">
                </asp:DropDownList>
                <%
                    If Not cboPOLogStatus.Visible And cboPOLogStatus.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboPOLogStatus.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboPOLogStatus.Visible Then
                        Response.Write("&nbsp;")
                    End If

                    If dtHdr.Rows(0).Item("Count") <> 0 Then
                        Response.Write("<img style='cursor: pointer' alt='Color History' title='Color History' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif" & "' onclick='CallHistory()' />")
                    End If
                %>
            </td>
            <td class='BorderLeft BorderRight BorderBottom questext2' colspan='2'>
                &nbsp;
                <%
                    Response.Write(Trim(dtHdr.Rows(0).Item("POLogStatusReason")))
                %>
                &nbsp;
            </td>
            <td class='BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='12%'>
                &nbsp;<%=IIf(Trim(dtHdr.Rows(0).Item("AWBNo")) <> "", "Commission Note", "")%>&nbsp;
            </td>
            <td class='BorderRight BorderBottom' width='18%'>
                <%
                    Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CommissionDt"), intDtFormat) & "&nbsp;")
                %>
            </td>
        </tr>
        <%End If%>
        <%
            If Val(dtHdr.Rows(0).Item("ICNumber")) = 7 Or Trim(dtHdr.Rows(0).Item("ICNo")) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td colspan='5' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;IC No.</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("<input id='txtICNo' name='txtICNo' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("ICNo")), "'", "&#39;") & "' " & IIf(intMode > 0 And Val(dtHdr.Rows(0).Item("ICNumber")) = 7, "", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='2' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
                    
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 0 Then
                ' ----- Vessel, ETD, & AWB No & Date -------------->
                If Trim(strpRowID) <> "" And Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
                    Response.Write("<tr>")
                    Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;AWB / BL&nbsp;</td>")
                    Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VesselID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("AWBNo") & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write(dtHdr.Rows(0).Item("AwbBlNo"))
                    If Trim(dtHdr.Rows(0).Item("hAwbNo")) <> "" Then Response.Write("&nbsp;(" & dtHdr.Rows(0).Item("hAwbNo") & ")")
                    If Not IsDBNull(dtHdr.Rows(0).Item("AwbBlDate")) Then
                        Response.Write("&nbsp;dated&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AwbBlDate"), intDtFormat))
                    End If
                    Response.Write("</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>")
                    Response.Write("&nbsp;" & IIf(IsDBNull(dtHdr.Rows(0).Item("VesselActETD")), "ETD", "Sailed-out") & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom' width='28%'>")
                    If Not IsDBNull(dtHdr.Rows(0).Item("VesselActETD")) Then
                        Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VesselActETD"), intDtFormat))
                    ElseIf Not IsDBNull(dtHdr.Rows(0).Item("VesselETD")) Then
                        Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VesselETD"), intDtFormat))
                    End If
                    Response.Write("&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='12%'>&nbsp;Vessel&nbsp;</td>")
                    Response.Write("<td class='BorderRight BorderBottom' width='18%'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VesselID") & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write(dtHdr.Rows(0).Item("VesselDescr"))
                    Response.Write("</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
            Else
                Response.Write("<tr>")
                Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Vessel</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("<input id='txtInvVesselDescr' name='txtInvVesselDescr' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("InvVesselDescr")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='2' />")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;AWB / BL&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("<input id='txtInvAWBNo' name='txtInvAWBNo' type='text' maxlength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("InvAWBNo")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%' TabIndex='1'>")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;BL Date&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtInvAWBDate", "hdInvAWBDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvAWBDate")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Container&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("<input id='txtInvContainerNo' name='txtInvContainerNo' type='text' maxlength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("InvContainerNo")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%' TabIndex='1'>")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~72")) = 1 Then
 
                Response.Write("<tr>")
                Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;ETA Destination</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtETAD", "hdETAD", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETAD")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;EW Date&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtEWDate", "hdEWDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EWDate")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            
            ' ------------------ Invoice Ref No. ------------------------------------------------>
            Response.Write("<tr>")
            Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Invoice Ref. No.</td>")
            Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
            Response.Write("<input type='text' id='txtInvRefNo' name='txtInvRefNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(intMode > 0, " ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("InvRefNo"), "'", "&#39;") & "' style='width: 100%'/>")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;&nbsp;</td>")
            Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
            Response.Write("")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderRight BorderBottom questext2' nowrap='nowrap' valign='middle' width='2%'>&nbsp;&nbsp;</td>")
            Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------------
            
            ' -------------------Status---------------------------------------------------------->

            If Trim(strpRowID) <> "" Then
                Response.Write("<tr><td class='FourPX' colspan='7'>&nbsp;</td></tr>")
                Response.Write("<tr bgcolor='lightyellow'>")
                Response.Write("<td align='center' valign='middle' colspan='7'>")
                        
                Dim blnCompliant As Boolean
                If Val(dtHdr.Rows(0).Item("POType")) < 20 Then
                    blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                    Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questext", "ErrorMessage Bold") & "'>")
                    Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                End If

                Response.Write("<a href='#PackDetails' class='questions' id='PackDetails1'>Packing Details</a><span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                Response.Write("<a href='#ShippingDetails' class='questions' id='Shipping1'>Shipping Details</a><span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                Response.Write("<a href='#InvoiceValues' class='questions' id='Values1'>Invoice Values</a><span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                Dim strCommText, strCommStyle As String
                strCommText = "" : strCommStyle = "questions"
                strCommText = POFxn.GetCommentText("66", strpRowID, strCommStyle, CommonFxn.User.ID, False)
                Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")
                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
		                

                Response.Write("<a href='javascript:CallEnclosures()' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")

                Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
        
            Response.Write("<tr><td colspan='7' class='FourPX'>&nbsp;")
            Response.Write("</td></tr>")
        %>
    </table>
    <!--===================================================================================================-->

     <!--===== TabList Div =====================================================================================-->
    <div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">
                    <li><a id = "exHdrItemDetails_a" onclick="MakeMeSelected(this.id,'exHdrItemDetails')"; ><strong>Item Details</strong></a></li>
                    <li><a id = "exHdrPackagingDetails_a" onclick="MakeMeSelected(this.id,'exHdrPackagingDetails')"; ><strong>Packing Details</strong></a></li>
                    <li><a id = "exHdrInvoiceValues_a" onclick="MakeMeSelected(this.id,'exHdrInvoiceValues')"; ><strong>Invoice Calculations</strong></a></li>
                    <li><a id = "exHdrShippingDetails_a" onclick="MakeMeSelected(this.id,'exHdrShippingDetails')"; ><strong>Shipping And Payment Terms</strong></a></li>            
                    <li><a id = "exHdrRemarks_a" onclick="MakeMeSelected(this.id,'exHdrRemarks')"; ><strong>Remarks</strong></a></li>            
                    <li><a id = "exHdrClaim_a" onclick="MakeMeSelected(this.id,'exHdrClaim')"; ><strong>Claims</strong></a></li>            
                </ul>
            </div>
         </td>
         <td class="scrollBtnContainer" align="left" style="display:none;" valign="bottom"> 
            <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
            <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
        </td>                    
       </tr>
    </table>
    </div>
    <!--===== TabList Container Div Start =====================================================================-->
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
    <%
        Response.Write("<input type='hidden' id='hdInvoice' value='" + dtHdr.Rows(0).Item("pRowID") + "' />")
        DisplayItemDetails()
       'If IsPOCommodity Then DisplayItemCommodities()
        DisplayPackDetails()
    %>
    <!--===================================================================================================-->
    <!--==== Invoice Values, DBK, & Taxes =================================================================-->
    <%If dtHdr.Rows(0).Item("pRowID") <> "" Then%>
    <%

        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "InvoiceValues")
        ' == Put Table Title ======================================================================================
        Response.Write("<table name='exHdrInvoiceValues' id='exHdrInvoiceValues' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

        Response.Write("<tr class='silver' height='20'>")
        Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
        Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "InvoiceValues" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgInvoiceValues' id='exImgInvoiceValues' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='15%' colspan='2' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
        Response.Write("&nbsp;<a id='InvoiceValues' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "InvoiceValues" & Chr(34) & ")'>")
        Response.Write("Invoice Calculations&nbsp;</td>")
        Response.Write("<td id='exInvoiceValuesInfo' name='exInvoiceValuesInfo' " _
            & " nowrap width='80%' align='center' valign='middle' class='BorderTopSilver ErrorMessage Bold'>")
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
        If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
        Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
        Response.Write("</td>")
        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "InvoiceValues" & Chr(34) & ",true)' " & _
            " nowrap align='center' valign='middle' style='cursor: pointer' " & _
            " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
        Response.Write("</tr>")
        ' =========================================================================================================

        Response.Write("<tr id='exInvoiceValues' name='exInvoiceValues' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td colspan='6' nowrap width=1%' valign='top' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
        ' Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
        Response.Write("<table cellspacing='0' cellpadding='2' width='" & (150 + 120 + IIf(intPOTypeID > 20, 150, 0) + 170 + IIf(IsInvoiceCurrencyForex, 170, 0)) & "px' border='0' align='center'>	")
        ' -- Currency & Conversion Rate -----------------------------
        Response.Write("<tr>")
        Response.Write("<td rowspan='2' colspan='3' width='150px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom'>")
        Response.Write("<a id='InvoiceValues' class='questext Bold SmallCaps' href='#Top'>Invoice Calculations</a>")
        ' Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "180" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='AncHomePage'>Currency</a>&nbsp;")
        Response.Write("</td>")
        Response.Write("<td width='120px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>Value in</td>")
        If IsInvoiceCurrencyForex Then
            Response.Write("<td width='150px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>Value in " & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name) & "</td>")
        End If
        If intPOTypeID = 26 Or intPOTypeID = 76 Then
            Response.Write("<td colspan='6' valign='middle' align='right' nowrap class='silver questext2 Bold'>")
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>Top</a>")
            Response.Write("&nbsp;</td>")
        Else
            Response.Write("<td colspan='3' width='170px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite questext2 Bold'>Invoice Calculations</td>")
            If intPOTypeID > 20 Then Response.Write("<td colspan='3' width='170px' valign='middle' align='center' nowrap class='silver BorderRightSilver BorderBottomWhite questext2 Bold'>FOB Calculations</td>")
            Response.Write("<td colspan='2' valign='middle' align='center' nowrap class='silver BorderRightSilver BorderBottomWhite questext2 Bold'>Use For</td>")
        End If
        Response.Write("</tr>")
                    
        ' -- Column Heading -----------------------------------------
        Response.Write("<tr>")
        Response.Write("<td width='120px' valign='middle' align='right' nowrap class='silver BorderLeftSilver BorderBottom questext2'>")
    %>
    <asp:DropDownList ID="cboCurrency" CssClass="silver" runat="server" Width="100%"
        Font-Size="X-Small" TabIndex='26'>
    </asp:DropDownList>
    <%
        If Not IsInvoiceCurrencyForex Then
            Response.Write("<input type='hidden' id='txtConRateINR' name='txtConRateINR' value='" & Format(dtHdr.Rows(0).Item("ConRateINR"), "0.00##") & "' />")
        End If
        Response.Write("</td>")
        If IsInvoiceCurrencyForex Then
            Response.Write("<td nowrap width='150px' valign='middle' align='center' class='silver BorderLeftSilver BorderBottom questext2'>")
            Response.Write("Conv. Rate:&nbsp;<input type='text' id='txtConRateINR' name='txtConRateINR' value='" & Format(dtHdr.Rows(0).Item("ConRateINR"), "0.00##") & "' " & IIf(intMode > 0, " onchange='CalcValue()' ", "readonly") & " class='InputBorder questext2 silver' style='width:60px;text-align:right' />")
            Response.Write("</td>")
        End If
        If intPOTypeID = 26 Or intPOTypeID = 76 Then
            Response.Write("<td colspan='6' valign='middle' align='right' nowrap class='silver BorderRightSilver questext2 Bold'>")
            Response.Write("<input type='button' name='btnInvoiceTaxDetails_AddRow' id='btnInvoiceTaxDetails_AddRow' onclick='InvoiceTaxDetails_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_AddRowDs' id='hdInvoiceTaxDetails_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_AddRowID' id='hdInvoiceTaxDetails_AddRowID' />")
            Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_Save' id='hdInvoiceTaxDetails_Save' />")
            If intMode > 0 Then Response.Write("<input type='button' id='btnAddComponent' name='btnAddComponent' value='Add Charge Components' onclick='javascript:InvoiceTaxDetails_OpenTaxComponentHelp()' class='InputButtonBorder XXSmall' style='WIDTH: 160px; HEIGHT: 20px' />")
            Response.Write("&nbsp;</td>")
        Else
            Response.Write("<td width='70px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>No Effect</td>")
            Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderBottom questext2 Bold'>Add</td>")
            Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>Less</td>")
            If intPOTypeID > 20 Then
                Response.Write("<td width='70px' valign='middle' align='center' nowrap class='silver BorderBottom questext2 Bold'>No Effect</td>")
                Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderBottom questext2 Bold'>Add</td>")
                Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>Less</td>")
            End If
            Response.Write("<td valign='middle' align='center' nowrap class='silver BorderBottom questext2 Bold'>")
            Response.Write("<input type='hidden' id='hdInvValueForMIS' name='hdInvValueForMIS' value='" & dtHdr.Rows(0).Item("InvValueForMIS") & "' >")
            Response.Write("MIS</td>")
            Response.Write("<td valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>")
            Response.Write("<input type='hidden' id='hdInvValueForCommissionNote' name='hdInvValueForCommissionNote' value='" & dtHdr.Rows(0).Item("InvValueForCommissionNote") & "' >")
            Response.Write("Commission</td>")
        End If
        Response.Write("</tr>")
        
        ' -- Values -------------------------------------------------
        
        If intPOTypeID = 26 Or intPOTypeID = 76 Then
            Response.Write("<tr>")
            Response.Write("<td valign='top' colspan='10' style='width: 99%' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottom'>")
            Response.Write("<table id='InvoiceTaxDetails_Table' name='InvoiceTaxDetails_Table' borderColor='silver' cellspacing='0' cellpadding='2' width='100%' border='0' ></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        Else
            Dim sAdditional As String
            sAdditional = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~1")) '' Section Added By Niraj 24-Aprl-2015 Dynamic Caption for Additional Charges 
            
            DisplayInvoiceValueRow("Goods Value", "GoodsValue", True, 1)
            DisplayInvoiceValueRow("Freight", "Freight", False, 0)
            DisplayInvoiceValueRow("Insurance", "Insurance", False, 0)
            DisplayInvoiceValueRow("Duty", "Duty", False, 0)
            DisplayInvoiceValueRow("Forwarding", "Forwarding", False, 0)
            DisplayInvoiceValueRow("Commission", "Commission", False, 0)
            DisplayInvoiceValueRow("Discount", "Discount", False, 0)
            DisplayInvoiceValueRow("Other Deductions", "OtherDdn", False, 0)
            DisplayInvoiceValueRow("Handling Charges", "HandlingCharges", False, 0)
            DisplayInvoiceValueRow(sAdditional, "AdditionalCharges", False, 0)
            DisplayInvoiceValueRow("PO Advances", "POAdvances", True , 0)
            DisplayInvoiceValueRow("Invoice Value", "InvoiceValue", True, 1)
            If intPOTypeID > 20 Then DisplayInvoiceValueRow("FOB Value", "FOBValue", True, 11)
        End If
        ' -------------------------------------------------------------------
        Response.Write("</table></td></tr>")
        Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
        Response.Write("</table>")
    %>
    <%End If%>
    <!--===================================================================================================-->
    <!--==== Claim Details ================================================================================-->
    <%   
       If(IsTabView = 0) Then DisplayClaim()
    %>
    <!--===================================================================================================-->
    <!--==== Shipment Details =============================================================================-->
    <% 
        If dtHdr.Rows(0).Item("pRowID") <> "" Then

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ShippingDetails")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrShippingDetails' id='exHdrShippingDetails' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ShippingDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgShippingDetails' id='exImgShippingDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'>")
            Response.Write("&nbsp;<a id='ShippingDetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ShippingDetails" & Chr(34) & ")'>")
            Response.Write("Shipping and Payment Terms&nbsp;</td>")
            Response.Write("<td id='exShippingDetails' name='exShippingDetails' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ShippingDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exShippingDetails' name='exShippingDetails' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
    %>
    <!--==== Shipment Details =============================================================================-->
    
    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <!----- Ship To, Ship Via, & Port of Loading ----------------------->
        <tr>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;<a href='javascript:OpenAssEntry(<%=Iif(intPOTypeID>50,2,0)%>,"#Address")'
                    class='questions'>Ship To</a>&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboShipTo" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboShipTo.Visible And cboShipTo.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboShipTo.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboShipTo.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom " nowrap="nowrap" valign="middle" width="2%">
                <%
                    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "175" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Ship Via</a>&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboShipvia" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboShipvia.Visible And cboShipvia.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboShipvia.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboShipvia.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                <%
                    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Port of Loading</a><sup>*</sup>&nbsp;")
                %>
            </td>
            <td class="BorderBottom" nowrap="nowrap" width="28%">
                <%
                    Response.Write("<input type='text' value='" & Replace(dtHdr.Rows(0).Item("PortofLoadingDescr"), "'", "&#39;") & "' name='txtPortofLoading' id='txtPortofLoading' readonly class='InputNoBorder questext2' style='width:85%;' />")
                    Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PortofLoading") & "' name='hdPortofLoadingID' id='hdPortofLoadingID' />")
                    If intMode > 0 Then
                        Response.Write("<img style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtPortofLoading" & Chr(34) & ", " & Chr(34) & "hdPortofLoadingID" & Chr(34) & ")' alt='Select Port of Loading' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                    End If
                    Response.Write("&nbsp;")
                %>
            </td>
        </tr>
        <!----- Bill To, Pre-Carrige By, & Port of Discharge ----------------------->
        <tr>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;<a href='javascript:OpenAssEntry(<%=Iif(intPOTypeID>50,2,0) %>,"#Address")'
                    class='questions'>Bill To</a>&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboBillTo" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboBillTo.Visible And cboBillTo.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboBillTo.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboBillTo.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;Pre-Carrige by&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <%
                    Response.Write("<input type='text' id='txtPCby' style='width:100%;' name='txtPCby' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("PreCarrigeBy")), "'", "&#39;") & "' />")
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                <%
                    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Port of Discharge</a><sup>*</sup>&nbsp;")
                %>
            </td>
            <td class="BorderBottom" nowrap="nowrap" width="28%">
                <%
                    Response.Write("<input type='text' value='" & Replace(dtHdr.Rows(0).Item("PortofDischargeDescr"), "'", "&#39;") & "' name='txtPortofDischrge' id='txtPortofDischrge' readonly class='InputNoBorder questext2' style='width:85%;' onfocus='CopyFinalDestination()' />")
                    Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PortofDischarge") & "' name='hdPortofDischrgeID' id='hdPortofDischrgeID' />")
                    If intMode > 0 Then
                        Response.Write("<img style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtPortofDischrge" & Chr(34) & ", " & Chr(34) & "hdPortofDischrgeID" & Chr(34) & ")' alt='Select Port of Loading' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                    End If
                    Response.Write("&nbsp;")
                %>
            </td>
        </tr>
        <!----- Shipping Bill, Place of Receipt, & Final Destination ----------------------->
        <tr>
            <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;Shipping Bill&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboShipping" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboShipping.Visible And cboShipping.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboShipping.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboShipping.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;Place of Receipt&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <%
                    Response.Write("<input type='text' id='txtPRecv' style='width:100%;' name='txtPRecv' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("PlaceReceipt")), "'", "&#39;") & "' />")
                %>
            </td>
            <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="12%">
                &nbsp;Final Destination&nbsp;
            </td>
            <td class="BorderBottom" nowrap="nowrap" width="28%">
                <%
                    Response.Write("<input type='text' id='txtFDestination' style='width:100%;' name='txtFDestination' id='txtFDestination' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("FinalDestinaton")), "'", "&#39;") & "' />")
                %>
            </td>
        </tr>
        <!----- Customer's Bank, Vendor's Bank, & Notify Party ------------->
        <tr>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                <%
                    If intPOTypeID > 50 Then
                        Response.Write("&nbsp;<a href='javascript:OpenAssEntry(2, " & Chr(34) & "#Address" & Chr(34) & ")' class='questions'>Our Bank</a>&nbsp;")
                    Else
                        Response.Write("&nbsp;<a href='javascript:OpenAssEntry(0, " & Chr(34) & "#Address" & Chr(34) & ")' class='questions'>Customer's Bank</a>&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboCustomerBank" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboCustomerBank.Visible And cboCustomerBank.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboCustomerBank.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboCustomerBank.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                <%
                    If intPOTypeID < 20 Or intPOTypeID > 50 Then
                        Response.Write("&nbsp;<a href='javascript:OpenAssEntry(1, " & Chr(34) & "#Address" & Chr(34) & ")' class='questions'>Vendor's Bank</a>&nbsp;")
                    Else
                        Response.Write("&nbsp;<a href='javascript:OpenAssEntry(2, " & Chr(34) & "#Address" & Chr(34) & ")' class='questions'>Our Bank</a>&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboVendorBank" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboVendorBank.Visible And cboVendorBank.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboVendorBank.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboVendorBank.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                &nbsp;<a href='javascript:OpenAssEntry(<%=Iif(intPOTypeID>50,2,0) %>,"#Address")'
                    class='questions'>Notify Party</a>&nbsp;
            </td>
            <td class="BorderBottom" nowrap="nowrap" width="28%">
                <asp:DropDownList ID="cboNotifyParty" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    
                    If Not cboNotifyParty.Visible And cboNotifyParty.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboNotifyParty.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboNotifyParty.Visible Then
                        Response.Write("&nbsp;")
                    End If                    
                %>
            </td>
        </tr>
        <!--------------------------LCno------------------------>
        <tr>
            <td width="2%" class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "170" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Payment Term</a>&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <asp:DropDownList ID="cboPayment" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex='26'>
                </asp:DropDownList>
                <%
                    If Not cboPayment.Visible And cboPayment.Items.Count > 0 Then
                        Response.Write("<span class='questext2'>" & cboPayment.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboPayment.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle">
                &nbsp;LC No.&nbsp;
            </td>
            <td class="BorderBottom">
                <%
                    Response.Write("<input type='text' id='txtLCNo' style='width:100%;' name='txtLCNo' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("LCNo")), "'", "&#39;") & "' />")
                %>
            </td>
            <td class="BorderRight BorderBottom questext2 BorderLeft questext2">
             <%
                 Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "160" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Shipment Terms</a>&nbsp;")
                %>
            </td>
            <td  class="BorderRight BorderBottom questext2">
            <asp:dropdownlist id="cboShipmentTerm" runat="server" Height="22" Width="100%" CssClass="questext2" TabIndex="115"></asp:dropdownlist>
			            <%
			                If Not cboShipmentTerm.Visible And cboShipmentTerm.Items.Count > 0 Then
			                    Response.Write("&nbsp;<span class='questext2'>" & cboShipmentTerm.SelectedItem.Text & "</span>&nbsp;")
			                ElseIf Not cboShipmentTerm.Visible Then
			                    Response.Write("&nbsp;")
                            End If
			            %>
            </td>
        </tr>

        <%If CommonFxn.GetValidationValue("104") > 0 Then %>
        <!----- Other f Vessel------------->
        <tr>
            <td class="BorderRight questext2" nowrap="nowrap" valign="middle" width="2%">
                &nbsp;<a href='javascript:OpenAssEntry(<%=Iif(intPOTypeID>50,2,0) %>,"#Address")'
                    class='questions'>Other Notify Party</a>&nbsp;
            </td>
            <td class="BorderRight" width="28%">
                <%                   
                    Response.Write("<input type='text' value='" & Replace(dtHdr.Rows(0).Item("OtherNotifyPartyDescr"), "'", "&#39;") & "' title='" & Replace(dtHdr.Rows(0).Item("OtherNotifyPartyDescr"), "'", "&#39;") & "' name='txtNotifyParty' id='txtNotifyParty' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder questext2' style='width:85%;' />")
                    Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("NotifyPartyIDs") & "' name='hdNotifyPartyIDs' id='hdNotifyPartyIDs' />")
                    Response.Write("<input type='hidden' id='txtDescrFromHelp2' name='txtDescrFromHelp2' value='' />")
                    Response.Write("<input type='hidden' id='hdIDFromHelp2' name='hdIDFromHelp2' value='' />")
                    Response.Write("<input type='button' id='btnDescrFromHelp' name='btnDescrFromHelp' value='' onclick='ValueSelectedFromHelp()' style='width:0px;height:0px;display:none' />")
                    If intMode > 0 Then
                        Dim AssoID, AssoType As String
                        If intPOTypeID > 50 Then
                            AssoID = "91" : AssoType = dtHdr.Rows(0).Item("CompanyID")
                        Else
                            AssoID = "01" : AssoType = dtHdr.Rows(0).Item("CustomerID")
                        End If
                        Response.Write("<img style='cursor: pointer' onclick='javascript:OpenNotifyPartyHelp(" & Chr(34) & AssoID & chr(34) & "," & chr(34) & AssoType & chr(34) & ")' alt='Select Notify Parties' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                    End If
                    Response.Write("&nbsp;")
                %>
            </td>       

                <%--Shipping Mark By Anoop ------------------------------------------------------------------------------------------------%>
       
               <td class="BorderRight BorderBottom questext2 BorderLeft questext2">
             <%
                 Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "065" & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>Shipping Mark</a>&nbsp;")
                %>
            </td>
            <td  class="BorderRight BorderBottom questext2">
            <asp:dropdownlist id="cboShippingMark" runat="server" Height="22" Width="100%" CssClass="questext2" TabIndex="11"></asp:dropdownlist>
			            <%
			                If Not cboShippingMark.Visible And cboShippingMark.Items.Count > 0 Then
			                    Response.Write("&nbsp;<span class='questext2'>" & cboShippingMark.SelectedItem.Text & "</span>&nbsp;")
			                ElseIf Not cboShippingMark.Visible Then
			                    Response.Write("&nbsp;")
			                End If
			            %>
            </td>
            <td class="BorderRight questext2" nowrap="nowrap" valign="middle" width="2%"></td>
            <td class="BorderRight" width="28%"></td>
            <td class="BorderRight questext2" nowrap="nowrap" valign="middle" width="12%"></td>
            <td class="BorderBottom" nowrap="nowrap" width="28%"></td>
        </tr>
    <%End If  %>
    </table>
    <%
        Response.Write("</td></tr>")
    %>
       
     <!--==== Remarks =============================================================================-->
    <% 
       

        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Remarks")
        ' == Put Table Title ======================================================================================
        Response.Write("<table name='exHdrRemarks' id='exHdrRemarks' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

        Response.Write("<tr class='silver' height='20'>")
        Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
        Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgRemarks' id='exImgRemarks' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'>")
        Response.Write("&nbsp;<a id='Remarks' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")'>")
        Response.Write("Remarks&nbsp;</td>")
        Response.Write("<td id='exRemarks' name='exRemarks' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
            & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver questext2'>")
        If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
        
        'Added update remark button for JNitin on 09-Dec-2015 By amit
        If (CommonFxn.GetOption("301031087")) Then
            Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px;' type='button' value='Update' onclick='javascript:UpdateRemarks(" & Chr(34) & btnUpdateRemarks.ClientID & Chr(34) & ")' />")
        End If
        
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Remarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exRemarks' name='exRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='Remarks_Hdr'  width='100%' height='100px'>")
            Response.Write("<tr>") ' dtHdr.Rows(0).Item("Remarks").ToString
            Response.Write("<td>")
            Response.Write("<textarea id='txtRemarks' name='txtRemarks' rows='5' class='inputNoBorder questext2' style='width:99%;height:100px'>" + remarks + "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        
        
        
    %>
    <!--==== Remarks =============================================================================-->
      <%
        Response.Write("</td></tr>")
        %>
     <%
        Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
        Response.Write("</table>")
    End If
    %>
    <!--===================================================================================================-->
    <!--==== Claim Details (if tab view then claim should be last) ========================================-->
    <%   
       If(IsTabView = 1) Then DisplayClaim()
    %>
    <!--===================================================================================================-->
    <!--===== TabList Container Div Close =============================================================-->
    </div>
    <!--===============================================================================================-->
    <!--==== Invoice Footer ===============================================================================-->
    <br /><br />
 <% 'Apply Header Footer 23June2015(By DK)
     FrontObject.GetPageFooter("DebitNoteEntry", False, True, 1, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
 %>

  <input type="button" name="btnUpdateInvoice" id="btnUpdateInvoice" value="Update Invoice No" runat="server"
        class="InputButtonBorder XXSmall" style="width: 160px; height: 20px; "
        tabindex='120'/>
    <input type="button" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden"
        tabindex='72' />
    <input type="button" name="btnUpdateRemarks" id="btnUpdateRemarks" value="Update" runat="server"
    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility:hidden"
    tabindex='72' />
    <input type="button" id="btnReady" name="btnReady" value="Ready" runat="server" class="InputButtonBorder XXSmall"
        style="width: 60px; height: 20px; visibility: hidden" />
    <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server"
        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
    <input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server"
        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
    <input type="button" id="btnRework" name="btnRework" value="Rework" runat="server"
        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
    <input type="submit" id="btnMRApproval" name="btnMRApproval" value="Approve" runat="server"
        class="InputButtonBorder XXSmall" style="width: 0px; height: 0px" />
    <input type="hidden" id="hdSelectedTab" name="hdSelectedTab" value="<%= Request("hdSelectedTab")%>"/>
    <input type="hidden" id="hdInvoicePackDetails_Save" name="hdInvoicePackDetails_Save" />
    <input type="hidden" id="hdDtlValues" name="hdDtlValues" />
    <input type='hidden' id='hdInvRowID' name='hdInvRowID' value='<%=strpRowID%>' />
    <input type="hidden" name='hdRefresh' id='hdRefresh' />
    <input type="hidden" name='hdLinkInvoiceToVessel' id='hdLinkInvoiceToVessel' value='' />
    <input type="hidden" id="hdAddPOItemID" name="hdAddPOItemID" />
    <input type="hidden" name='hdRemoveItem' id='hdRemoveItem' />
    <input type="hidden" name="txtCurencyID" id="txtCurrencyID" />
    <input type="hidden" name="txtShipViaID" id="txtShipViaID" />
    <input type="hidden" name="hdPOLogStatusID" id="hdPOLogStatusID" value="<%=dtHdr.Rows(0).Item("POLogStatusID") %>" />
    <input type="hidden" id="hdChangeReason" name="hdChangeReason" value="<%=dtHdr.Rows(0).Item("POLogStatusChangeID") & "|" & dtHdr.Rows(0).Item("POLogStatusChangeDescr") %>" />
    <input type='button' id='btnClaimSettle_OnSelected' name='btnClaimSettle_OnSelected'
        onclick='SelectClaimSettle_Add()' class="InputButtonBorder XXSmall" style='display: none' />
    <input type='hidden' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText'
        value='' />
    <input type='hidden' id='txtSelectClaimSettleID' name='txtSelectClaimSettleID' value='' />
    <input type='hidden' id='txtSelectClaimSettleInvID' name='txtSelectClaimSettleInvID'
        value='' />
    <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;height: 0px; visibility: hidden" type="Submit" />

    <!-------------------------------------------->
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
