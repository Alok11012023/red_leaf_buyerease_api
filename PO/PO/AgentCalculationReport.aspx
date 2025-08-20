<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AgentCalculationReport"
    CodeFile="AgentCalculationReport.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <link rel="stylesheet" href="https://stackpath.bootstrapcdn.com/bootstrap/4.4.1/css/bootstrap.min.css"
        integrity="sha384-Vkoo8x4CGsO3+Hhxv8T/Q5PaXtkKtu6ug5TOeNV6gBiFeWPGFN9MuhOf23Q9Ifjh"
        crossorigin="anonymous">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <script language="javascript">
        function addRow(tableID) {

            var table = document.getElementById(tableID);
            var rowCount = table.rows.length;
            var row = table.insertRow(rowCount);

            var colCount = table.rows[0].cells.length;

            for (var i = 0; i < colCount; i++) {

                var newcell = row.insertCell(i);

                newcell.innerHTML = table.rows[1].cells[i].innerHTML;

                switch (newcell.childNodes[0].type) {
                    case "text":
                        newcell.childNodes[0].value = "";
                        break;
                    case "checkbox":
                        newcell.childNodes[0].checked = false;
                        break;
                    case "select-one":
                        newcell.childNodes[0].selectedIndex = 0;
                        break;
                }
            }
        }

        function deleteRow(tableID) {

            try {
                var table = document.getElementById(tableID);
                var rowCount = table.rows.length;

                for (var i = 0; i < rowCount; i++) {
                    var row = table.rows[i];
                    var chkbox = row.cells[0].childNodes[0];
                    if (null != chkbox && true == chkbox.checked) {
                        if (rowCount <= 1) {
                            alert("Cannot delete all the rows.");
                            break;
                        }
                        table.deleteRow(i);
                        rowCount--;
                        i--;
                    }
                }
            } catch (e) {

            }
        }
    </script>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.0.2/dist/css/bootstrap.min.css"
        rel="stylesheet">
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.0.2/dist/js/bootstrap.bundle.min.js"></script>
    <style>
	/* Custom style */
    .accordion-button::after {
      background-image: url("data:image/svg+xml,%3csvg viewBox='0 0 16 16' fill='%23333' xmlns='http://www.w3.org/2000/svg'%3e%3cpath fill-rule='evenodd' d='M8 0a1 1 0 0 1 1 1v6h6a1 1 0 1 1 0 2H9v6a1 1 0 1 1-2 0V9H1a1 1 0 0 1 0-2h6V1a1 1 0 0 1 1-1z' clip-rule='evenodd'/%3e%3c/svg%3e");
      transform: scale(.7) !important;
    }
    .accordion-button:not(.collapsed)::after {
      background-image: url("data:image/svg+xml,%3csvg viewBox='0 0 16 16' fill='%23333' xmlns='http://www.w3.org/2000/svg'%3e%3cpath fill-rule='evenodd' d='M0 8a1 1 0 0 1 1-1h14a1 1 0 1 1 0 2H1a1 1 0 0 1-1-1z' clip-rule='evenodd'/%3e%3c/svg%3e");
    }
    .accordion-item:last-of-type .accordion-button.collapsed {
    
    border-bottom-right-radius: calc(.25rem - 1px);
    border-bottom-left-radius: calc(.25rem - 1px);
    background-color: #e2e2e2;
    border-top: silver thin solid;
    height: 6px;
    border-bottom: silver thin solid;
    font-size: 11px;
}

.accordion-item:first-of-type .accordion-button {
    border-top-left-radius: calc(.25rem - 1px);
    border-top-right-radius: calc(.25rem - 1px);
    background-color: #e2e2e2;
    border-top: silver thin solid;
    height: 6px;
    border-bottom: silver thin solid;
    font-size: 11px;
}
}
    
</style>
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div id="Div1" runat="server">
        <script type="text/javascript" language="javascript">
    //=================================================================
        var hdReason_ID = '';
        function OpenC1ReasonBox(){
            SetValueByID('txtChangeReason','','');
            jsC1Window_ShowWithOutUrl('c1WinControl2', '', 'Reason ...', 0, false, false, 400, 174,true);
            SetAttributeByID('txtChangeReason','','focus','');
        }

        function OpenReasonBox(Control, ReasonID, calledFrom){
            if (calledFrom == undefined) calledFrom = 0;
            var ShipedChange=GetValueByID('HdShippchanged');
            var LogApplicable=parseInt(GetValueByID('hdnModification'));
            if ((ShipedChange!=0) && (LogApplicable==1)){        
                hdReason_ID = ReasonID + '~' + GetValueByID(Control.id,(calledFrom == 1?'cbo':''));
                OpenC1ReasonBox();
            }
        }

        function OnReasonAccept(){
            if(IsBlank(GetValueByID('txtChangeReason'))){
                alert('Reason can not be blank.');
                SetAttributeByID('txtChangeReason','','focus','');
                return false;
            }
            SetValueByID(hdReason_ID.split('~')[0],'',GetValueByID('txtChangeReason') + '~' + (hdReason_ID.split('~').length > 1? hdReason_ID.split('~')[1]:''));
            jsC1Window_Hide('c1WinControl2');
        }

      function OpenModificationLog() {
      var ShipedChange=GetValueByID('HdShippchanged');
      var LogApplicable=parseInt(GetValueByID('hdnModification'));
      if ((ShipedChange!=0) && (LogApplicable==1)){
             var sParam = "HelpNo=70&IdField=hdModificationDesc&TextField=hdModification&BtnField=&TextAlso=T&FieldIndex=-1&optionID=301015109";
             OpenFormParamEx(jRootPath + '/PO/ModificationlogDtl.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes, left=200, width=370, height=170", 0);
         }
       }
    //=======================helpform===================================
    //Help form Added By Niraj 21-April-2015 for the Client Source One  
    function CallHelpformNotify2()
    {
    var sNotifyID1 = GetValueByID('hdNotifyID1');
    jsOpenHelp('230', 'hdNotifyDes2','hdNotifyID2','',"AssoHeader.pRowID not in ('"+ sNotifyID1 +"')")

    }

    function CallHelpformNotify1()
    {
    var sNotifyID2 = GetValueByID('hdNotifyID2');
    jsOpenHelp('230', 'hdNotifyDes1','hdNotifyID1','',"AssoHeader.pRowID not in ('"+ sNotifyID2 +"')")

    }
        // ================= Value Computation Functions =================================
			function GetCurrConvRate()
				{
				    <%If intMode = 0 Then Response.Write("return;" & vbNewLine) %>
				    var jValue;
				    
				    if(document.Form1.cboCurrency != null && document.Form1.txtConRateINR != null) 
				        {
                            jValue = POEntry.GetCurrencyConversionRate(document.Form1.cboCurrency.value).value;
                            if(jValue != null) document.Form1.txtConRateINR.value = jValue;
                        }
				    if( getNumeric(document.Form1.txtConRateINR.value) <= 0) document.Form1.txtConRateINR.value = 1;
				}
			function CalcValue()
				{
					var f = document.Form1;
				    document.Form1.txtConRateINR.value = getNumeric(document.Form1.txtConRateINR.value);
				    //if( getNumeric(document.Form1.txtConRateINR.value) <= 0) GetCurrConvRate();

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

					// Calculate Total Value
					CalcTotalValues();
				}
                
			function CalcDiffValues(jDir, objName)
				{
					var objForex, objINR;
					objForex = eval('document.Form1.txtv' + objName + '');
					//objINR = eval('document.Form1.txtv' + objName + 'INR');
                    //if(objINR == null || objForex == null) return;
                    if(objForex == null) return;

		            //if(getNumeric(document.Form1.txtConRateINR.value) <= 0) GetCurrConvRate();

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
                    CalcTotalPO();
                    CalcTotalFOB();
                }
                
			function CalcGoodsValue()
				{
                    // Calculate Goods & PO Value
                    if(document.Form1.txtvGoodsValue == null) return;

                    alert(txtvGoodsValue)

                    document.Form1.txtvGoodsValue.value = roundfloat(CalcArrayTotal(document.Form1.txtNetValue),2);
                    <%
                        If Val(strPOTypeID) = 26 Or Val(strPOTypeID) = 76 Then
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
                
            function POCalculations_SetRadioValue(rdVal, hdObj, jCalledFrom)
                { 
                    hdObj.value = rdVal;
					if(jCalledFrom==2) CalcTotalFOB();
					    else CalcTotalPO();
                }
                
			function CalcTotalPO()
				{
                var strAdv = GetValueByID('hdAdvanceMode');
    				var f=document.Form1;
    				if(f.txtvPOValue == null) return;
                    f.txtvPOValue.value = getNumeric(f.txtvGoodsValue.value) 
                        + ( (getInteger(f.hdPOFreight.value) == 2) ? 0 - getNumeric(f.txtvFreight.value) : ( (getInteger(f.hdPOFreight.value) == 1) ? getNumeric(f.txtvFreight.value) : 0 ) )
                        + ( (getInteger(f.hdPOInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsurance.value) : ( (getInteger(f.hdPOInsurance.value) == 1) ? getNumeric(f.txtvInsurance.value) : 0 ) )
                        + ( (getInteger(f.hdPODuty.value) == 2) ? 0 - getNumeric(f.txtvDuty.value) : ( (getInteger(f.hdPODuty.value) == 1) ? getNumeric(f.txtvDuty.value) : 0 ) )
                        + ( (getInteger(f.hdPOForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwarding.value) : ( (getInteger(f.hdPOForwarding.value) == 1) ? getNumeric(f.txtvForwarding.value) : 0 ) )
                        + ( (getInteger(f.hdPOCommission.value) == 2) ? 0 - getNumeric(f.txtvCommission.value) : ( (getInteger(f.hdPOCommission.value) == 1) ? getNumeric(f.txtvCommission.value) : 0 ) )
                        + ( (getInteger(f.hdPODiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscount.value) : ( (getInteger(f.hdPODiscount.value) == 1) ? getNumeric(f.txtvDiscount.value) : 0 ) )
                        + ( (getInteger(f.hdPOOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdn.value) : ( (getInteger(f.hdPOOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdn.value) : 0 ) )
                        + ( (getInteger(f.hdPOHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingCharges.value) : ( (getInteger(f.hdPOHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingCharges.value) : 0 ) )
                        + ( (getInteger(f.hdPOAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalCharges.value) : ( (getInteger(f.hdPOAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalCharges.value) : 0 ) );
                    f.txtvPOValue.value = roundfloat(f.txtvPOValue.value,2);;
                    if(f.txtvPOValueINR != null) {
                            f.txtvPOValueINR.value = getNumeric(f.txtvGoodsValueINR.value) 
                                + ( (getInteger(f.hdPOFreight.value) == 2) ? 0 - getNumeric(f.txtvFreightINR.value) : ( (getInteger(f.hdPOFreight.value) == 1) ? getNumeric(f.txtvFreightINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOInsurance.value) == 2) ? 0 - getNumeric(f.txtvInsuranceINR.value) : ( (getInteger(f.hdPOInsurance.value) == 1) ? getNumeric(f.txtvInsuranceINR.value) : 0 ) )
                                + ( (getInteger(f.hdPODuty.value) == 2) ? 0 - getNumeric(f.txtvDutyINR.value) : ( (getInteger(f.hdPODuty.value) == 1) ? getNumeric(f.txtvDutyINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOForwarding.value) == 2) ? 0 - getNumeric(f.txtvForwardingINR.value) : ( (getInteger(f.hdPOForwarding.value) == 1) ? getNumeric(f.txtvForwardingINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOCommission.value) == 2) ? 0 - getNumeric(f.txtvCommissionINR.value) : ( (getInteger(f.hdPOCommission.value) == 1) ? getNumeric(f.txtvCommissionINR.value) : 0 ) )
                                + ( (getInteger(f.hdPODiscount.value) == 2) ? 0 - getNumeric(f.txtvDiscountINR.value) : ( (getInteger(f.hdPODiscount.value) == 1) ? getNumeric(f.txtvDiscountINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOOtherDdn.value) == 2) ? 0 - getNumeric(f.txtvOtherDdnINR.value) : ( (getInteger(f.hdPOOtherDdn.value) == 1) ? getNumeric(f.txtvOtherDdnINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOHandlingCharges.value) == 2) ? 0 - getNumeric(f.txtvHandlingChargesINR.value) : ( (getInteger(f.hdPOHandlingCharges.value) == 1) ? getNumeric(f.txtvHandlingChargesINR.value) : 0 ) )
                                + ( (getInteger(f.hdPOAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalChargesINR.value) : ( (getInteger(f.hdPOAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalChargesINR.value) : 0 ) );
                            f.txtvPOValueINR.value = roundfloat(f.txtvPOValueINR.value,2);
                            alert(f.txtvPOValueINR.value)
                        }
                        if (strAdv==1){AdvShowPOValuesInfo();}
                        else {ShowPOValuesInfo();}
                    
				}

			function ShowPOValuesInfo()
				{
				    if(document.all.exPOValuesInfo == null) return;
				    
				    var jVal, str = '<%=strCurrencyTxt%>';
                    str = GetValueByID('cboCurrency', 'cbo');
				    if(document.Form1.cboCurrency != null) 
                    
                    if(document.Form1.txtvPOValue != null)
                            jVal = document.Form1.txtvPOValue.value;
                            
                    else jVal = InvoiceTaxDetails_GetFinalInvoiceValue();

//			        str += (IsBlank(str) ? '' : ' ') + Agentpontry.FormatPOAmount(jVal,2).value;
//			        document.all.exPOValuesInfo.innerHTML = str;

				}
				function AdvShowPOValuesInfo()
				{
          
				    if(document.all.exPOValuesInfo == null) return;
				    
				    var jVal, str = '<%=strCurrencyTxt%>';
                    str = GetValueByID('AdvcboCurrency', 'cbo');
				    if(document.Form1.AdvcboCurrency != null) 
                    
                    if(document.Form1.txtvPOValue != null)
                            jVal = document.Form1.txtvPOValue.value;
                    else jVal = InvoiceTaxDetails_GetFinalInvoiceValue();

			        str += (IsBlank(str) ? '' : ' ') + Agentpontry.FormatPOAmount(jVal,2).value;
			        document.all.exPOValuesInfo.innerHTML = str;
				}
				
			function CalcTotalFOB()
				{
                alert('ok1')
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
                        + ( (getInteger(f.hdFOBAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalCharges.value) : ( (getInteger(f.hdFOBAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalCharges.value) : 0 ) );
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
                                + ( (getInteger(f.hdFOBAdditionalCharges.value) == 2) ? 0 - getNumeric(f.txtvAdditionalChargesINR.value) : ( (getInteger(f.hdFOBAdditionalCharges.value) == 1) ? getNumeric(f.txtvAdditionalChargesINR.value) : 0 ) );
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
		                If Val(strPOTypeID) < 20 Then Response.Write("return;" & vbNewLine)
		                If Val(strPOTypeID) <> 26 And Val(strPOTypeID) <> 76 Then 
		                    Response.Write("if( document.Form1.chkDBKApplicable != null && !document.Form1.chkDBKApplicable.checked ) return;" & vbNewLine)
		                End If
		            %>
                    winObj = window.open("InvoiceDBKEntry.aspx?OptionID=<%=strOptionID%>&InvHdrID=<%=strpRowID%>");
		        }
		    
                //Set combo value======================
            function OnChangeCurrency()
                {   
                
                    var sCurrencyDs = GetValueByID('cboCurrency', 'cbo');
                    SetValueByID('tdCurrencyDs', 'html', sCurrencyDs);
                    
                    ShowPOValuesInfo();
                }
                 function OnChangeAdvCurrency()
                {   
                
                    var sCurrencyDs = GetValueByID('AdvcboCurrency', 'cbo');
                    SetValueByID('tdCurrencyDs', 'html', sCurrencyDs);
                    
                    AdvShowPOValuesInfo();
                }
		// ===============================================================================

        function PIReceived_OnCheck(iCalledFrom) {
            var IsChecked = GetValueByID('chkPIReceivedON', 'chk');

            if(iCalledFrom < 2) SetDateOnCheckByID('txtPIReceivedON', 'chkPIReceivedON', 0);
            SetAttributeByID('spnPIDate', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblPIDate', 'html', 'visibility', (IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnPINo', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('txtPINo', 'html', 'visibility', (IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnPIModifiedON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblPIModifiedON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnPISentON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblPISentON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
        }
        function PIReceived_OnDateChange() {
            SetCheckbobOnDateChangeByID('txtPIReceivedON', 'chkPIReceivedON', 0);
            PIReceived_OnCheck(2);
        }

        function LCNotRequired_OnCheck(iToggle)
        {
            var IsChecked;
            if(iToggle) {
                IsChecked = GetValueByID('chkLCNotRequired', 'chk');
                SetValueByID('chkLCNotRequired', 'chk', !IsChecked);
            }

            IsChecked = GetValueByID('chkLCNotRequired', 'chk');
            SetAttributeByID('spnLCExpectedON', 'html', 'visibility', (!IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblLCExpectedON', 'html', 'visibility', (!IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnLCReceivedON', 'html', 'visibility', (!IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblLCReceivedON', 'html', 'visibility', (!IsChecked ? '' : 'hidden'));
            LCReceived_OnCheck(2);           
        }

        function LCReceived_OnCheck(iCalledFrom) {
            var IsChecked = !GetValueByID('chkLCNotRequired', 'chk') && GetValueByID('chkLCReceivedON', 'chk');

            if(iCalledFrom < 2) SetDateOnCheckByID('txtLCReceivedON','chkLCReceivedON',0);
            SetAttributeByID('spnLCNumber', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('txtLCNo', 'html', 'visibility', (IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnLCDate', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblLCDate', 'html', 'visibility', (IsChecked ? '' : 'hidden'));

            SetAttributeByID('spnLCExpiryON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
            SetAttributeByID('tblLCExpiryON', 'html', 'visibility', (IsChecked ? '' : 'hidden'));
        }
        function LCReceived_OnDateChange() {
            SetCheckbobOnDateChangeByID('txtLCReceivedON', 'chkLCReceivedON', 0);
            LCReceived_OnCheck(2);
        }

	    function OpenPOWizard(jPOItemHdrID)
		    {
			    if (IsBlank(jPOItemHdrID)) return;
			        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POWizard.aspx?OptionID=<%=strOptionID%>&Mode=&POItemHdrRowID="+jPOItemHdrID+"&AcrossPO=0");
		    }

		function CallHistory()
		    { 
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=21&type=CH","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
		    }

		function GetContainerTEU()
		    {
		        if(document.Form1.cboContainer == null) return;
		        var jContainerID = document.Form1.cboContainer.value;
		        if(!IsBlank(jContainerID)) {
		                var jTEU = POEntry.GetContainerTEU(jContainerID).value;
		                if(jTEU != null) document.Form1.txtContainerTEU.value = jTEU;
		                document.Form1.txtContainerTEUDs.value = '';
		            }
		        document.Form1.txtContainerTEU.readOnly = !IsBlank(jContainerID);
		        document.Form1.txtContainerTEUDs.readOnly = !IsBlank(jContainerID);
		        document.Form1.txtContainerTEUDs.style.display = ( !IsBlank(jContainerID) ? 'none' : '');
		    }
    //-------------------------------------------------------------------------------------
		function EditItemDtls(jItemRowID)
		    {
                window.open("POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intmode%>&POID=<%=strpRowID%>&DtlID="+jItemRowID+"&ItemID=");
		    }
		function AddItem2PO()
			{
				window.open('POItemAddEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intMode%>&POID=<%=strpRowID%>&CustID=<%=dtHdr.Rows(0).Item("CustomerID")%>&VRID=<%=dtHdr.Rows(0).Item("VendorID")%>');
                // window.open("MadeUpHelpList.aspx?HelpNo=70&IdField=hdSetitemids&TextField=hdSetItem&TextAlso=T&FieldIndex=-1");
			}
   		function CallItemDtlForm()
		    {
                //    if(IsBlank(document.Form1.hdSetitemids.value)) return;

                //    var strItemID = document.Form1.hdSetitemids.value;
                //    var strItem = document.Form1.hdSetItem.value;

                //    document.Form1.hdSetitemids.value='';
                //    document.Form1.hdSetItem.value='';

                //    var arrIDs, arrText,strValue;

                //    arrIDs = strItemID.split("|");
                //    arrText = strItem.split("|");
                //    window.open('POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intmode%>&POID=<%=strpRowID%>&CustID=<%=dtHdr.Rows(0).Item("CustomerID")%>&VRID=<%=dtHdr.Rows(0).Item("VendorID")%>&DtlID=&ItemID='+arrIDs[0]+'');
		    }

        function AddSample2PO()
			{
				window.open('SampleRequestItemHelp.aspx?OptionID=<%=strOptionID%>&CustID=<%=Trim(dtHdr.Rows(0).Item("CustomerID"))%>&VRID=<%=Trim(dtHdr.Rows(0).Item("VendorID"))%>&POID=<%=Trim(strpRowID)%>&IdField=hdSetsampleids&TextField=hdSetSample&TextAlso=T&FieldIndex=-1');
			}

        function CallSampleDtlForm()
	        {
                    if(IsBlank(document.Form1.hdSetsampleids.value)) return;

		            var strSampleID = document.Form1.hdSetsampleids.value;
		            var strSample = document.Form1.hdSetSample.value;

		            document.Form1.hdSetsampleids.value='';
		            document.Form1.hdSetSample.value='';

		            var arrIDs, arrText,strValue;
    				
		            arrIDs = strSampleID.split("|");
		            arrText = strSample.split("|");
		            //alert(strItemID)
		            //EditItemDtls(arrIDs[0]);
		            window.open("POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intmode%>&POID=<%=strpRowID%>&DtlID=&SampleID="+arrIDs[0]+"");
	        }

        function AddSalesOrder2PO()
			{
				window.open('POSOHelp.aspx?OptionID=<%=strOptionID%>&POID=<%=Trim(strpRowID)%>');
			}
        function CallSalesOrderDtlForm()
            {
                    if(IsBlank(document.Form1.hdAddSOItem.value)) return;
                    var strVal = document.Form1.hdAddSOItem.value;
                    document.Form1.hdAddSOItem.value = '';
		            window.open("POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intmode%>&POID=<%=strpRowID%>&DtlID=&SalesOrderItemDtlID="+strVal+"");
            }


        function OpenInvoice(jPOItemHdrID)
            {
                <%
                    If Val(strPOTypeID) > 50 Then
                        Response.Write("alert('Open GRNs for PO Item Ref. '+jPOItemHdrID+'');" & vbNewLine)
                    Else
                        Response.Write("window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceNav.aspx?OptionID=301031000&param=&OpenMode=&POItemHdrID='+jPOItemHdrID+'');" & vbNewLine)
                    End If
                %>
                // window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceNav.aspx?OptionID=301031000&param=&OpenMode=&POItemHdrID="+jPOItemHdrID+"");
            }
		///----------Saving ----------------------
	
	
    	function PrintDocs(jrptType,jRowID,jModule,jMode)
    	    {
    	    if(jMode > 0)
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
		    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
    	    }
    	//---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=51&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo"))%>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                var strParam = '';
                strParam = "Buyer PO No. - " + "<%=Replace(Trim(dtHdr.Rows(0).Item("BuyerPONo")), "'", "&#39;")%>" + "; " + "Temp PO No. - " + "<%=Trim(dtHdr.Rows(0).Item("IIPONo"))%>" + "; " + "Customer - " + "<%=Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;")%>" + "; " + "Vendor - " + "<%=Replace(trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;")%>"
                //alert(strParam);
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=51&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&MoreParam="+strParam+"&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=51&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=51&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
        function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
		//=================================================================================
        
//        function CalcWtOpt()
//			{
//			    if(document.Form1.rdOPWt[0].checked)
//		            document.Form1.hdWeightUnit.value=0;
//		        else 
//		            document.Form1.hdWeightUnit.value=1;
//            }
        
        function CalculateCBMnWeight()
            {
                var strTemp = '', arrL, iPullFromItem = 0; 

                if(confirm('Do you wish to copy CBM & Weight from Item Master?')) iPullFromItem = 1;

                strTemp = POEntry.ComputeCBMnWeight('<%=strpRowID%>',iPullFromItem).value;
                
                arrVal = strTemp.split('|');
                document.Form1.txtTotalCBM.value = getNumeric(arrVal[0]);
                document.Form1.txtTotalWeight.value = getNumeric(arrVal[1]);
                if (getNumeric(arrVal[2]) == 0) 
                    {
                        document.Form1.rdOPWt[1].checked = false;
                        document.Form1.rdOPWt[0].checked = true;
                        document.Form1.hdWeightUnit.value=0;
                    }
                else
                    {
                        document.Form1.rdOPWt[0].checked = false;
                        document.Form1.rdOPWt[1].checked = true;
                        document.Form1.hdWeightUnit.value=1;
                    }
            }    
            
		function Close()
			{
				window.close();
			}
		function pLoad()
			{
				if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
				
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
						
				if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(940, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
		//--------------------------------------------------
			//--------------------------Js Added By vinay Rai------------------
            function ValidateNotify()
            {
           var e1 = document.getElementById("cboNotify1");
           var e2 = document.getElementById("cboNotify2");
           var Notify1 = e1.options[e1.selectedIndex].value;
           var Notify2 = e2.options[e2.selectedIndex].value;
           if (Notify1=="") { return true;}
           if (Notify2=="") { return true;}
           if (Notify1==Notify2)
           {
           alert("Notify1 and Notify2 cn't be same ");
           document.getElementById("cboNotify2").value="";
           return false;
           }
           return true;
           
            }
            
            //-----------------------------------------------------------------
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <div id="print-content">
        <script language="javascript">
            function OpenItemHelp(jHelpID, TxtText, txtID, BtnSelect) {
                var PODt = GetValueByID('txtBuyerPODt');
                if (IsBlank(PODt)) {
                    PODt = GetValueByID('txtReciptDate');
                }
                var sParam = "HelpNo=70&IdField=" + txtID + "&TextField=" + TxtText + "&BtnField=" + BtnSelect + "&EXISTITEM=<%=strExistingItem%>&TextAlso=T&FieldIndex=-1&optionID=301015000&CustID=<%=strCustID%>&VenID=<%=strVenID%>&PODt=" + PODt;
                OpenFormParamEx(jRootPath + '/PO/ItemHelplist.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes, left=200, width=750, height=600", 0);
            }
      
        </script>
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
        </asp:ScriptManager>
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
            <%  FrontObject.GetPageHeader("POEntry", False, False, 5, 1, strPOTypeDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
            <tr height='26'>
                <td align="left" colspan="3" valign="top" class="BorderLeft BorderBottom">
                    &nbsp;
                    <input type="submit" name="btnSavesend" id="btnSavesend" value="Save & Send" runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden"
                        tabindex='190' />
                    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden"
                        tabindex='192' />
                    <input type="button" name="btnCopy" id="btnCopy" value="Save As" runat="server" class="InputButtonBorder XXSmall"
                        style="width: 60px; height: 20px; visibility: hidden" tabindex='192' />
                    <input type="submit" id="btnHold" name="btnHold" value="Hold..." runat="server" class="InputButtonBorder XXSmall"
                        style="width: 60px; height: 20px; visibility: hidden" />
                    <input type="button" id="btnCancel" name="btnCancel" value="Cancel..." runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                    <input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                    <input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                    <input type="button" id="btnRework" name="btnRework" value="Rework" runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                    <input type="submit" id="btnApprove" name="btnApprove" value="Approve..." runat="server"
                        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                    <%  Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")%>
                    <%  Response.Write("<input type='hidden' id='hdAdvanceMode' name='hdAdvanceMode' value='" & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) & "'/>")%>
                </td>
                <td nowrap colspan='3' align='right' class="BorderBottom BorderRight">
                    <%-- <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                    CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                    VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />--%>
                    <span>
                        <img alt="" src="/BuyerEaseV2\sysImages\print.jpg" class="C1LeftImage" align="middle">
                        <input type="button" onclick="printDiv('print-content')" style="height: 27px; margin-bottom:10px; width: 59px;
                            background: #c7c7c7; border: solid 1px #999999; font-family: Verdana; font-weight: bold;
                            font-size: 11px;" value="Print" /></span>
                </td>
            </tr>
            <% If Not blnAdvancedMode Then%>
            <% If lblErrorMsg.Visible Then%>
            <tr>
                <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                        ForeColor="Red"></asp:Label>&nbsp;
                </td>
            </tr>
            <%End If%>
            <!--========== PO Header ==========================================================================-->
            <!-----PO Type, Company, & M R ----------------------->
            <tr>
                <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;PO Type&nbsp;
                </td>
                <td width="2%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboOrderType" runat="server" Height="22" Width="150px" Font-Size="X-Small"
                        TabIndex="1">
                    </asp:DropDownList>
                    <%
                        If Not cboOrderType.Visible And cboOrderType.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboOrderType.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboOrderType.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <%
                        Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COLIST" & Chr(34) & ")' class='questext'>Company</a>&nbsp;")
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="11">
                    </asp:DropDownList>
                    <%
                        If Not cboCompany.Visible And cboCompany.Items.Count > 0 Then
                            Response.Write("&nbsp;")
                            If Trim(dtHdr.Rows(0).Item("CompanyID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>")
                            Response.Write("" & cboCompany.SelectedItem.Text & "</a>&nbsp;")
                        ElseIf Not cboCompany.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;M R&nbsp;
                </td>
                <td width="28%" nowrap class="BorderRight BorderBottom questext2">
                    &nbsp;<a href="javascript:CallForm('MR', '<%=dtHdr.Rows(0).Item("MRTeam") %>')" class="AncHomePage"><%=dtHdr.Rows(0).Item("MR") %>&nbsp;</a>
                </td>
            </tr>
            <!----- Temporary PO No., Customer, & PO ID / Entry Date ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(Iif(Val(strPOTypeID) < 50,"72~21~21","72~31~31")))%>&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <%Response.Write("<input type='text' id='txtIIPONo' name='txtIIPONo' class='InputNoBorder questext2 Bold' " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(IIf(Val(strPOTypeID) < 50, "21", "31")), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("IIPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='2' />")%>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        If blnShowCustomer Then
                            Response.Write("&nbsp;Customer&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "&nbsp;")
                        End If
                    %>
                    <td width="46%" class="BorderRight BorderBottom">
                        <%
                            If blnShowCustomer Then
                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "</a>&nbsp;")
                            ElseIf blnShowCommercialInfo Then
                                Response.Write("<input id='txtCancelDtHdr1' name='txtCancelDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("DeliveryDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            Else
                                Response.Write("<input id='txtCancelDtHdr1' name='txtCancelDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            End If
                        %>
                    </td>
                    <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                        &nbsp;PO ID&nbsp;
                    </td>
                    <td width="28%" class="BorderRight BorderBottom questext2">
                        <%
                            Dim strValue, strToolTip As String
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtHdr.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                            strToolTip = ""
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")), "'", "&#039;") & "]'", "")
                            End If
                            Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</span>")
                            Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                            Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDt")) & "</span>")
                        %>
                    </td>
            </tr>
            <!----- Receipt Date, Department, & Vendor ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Iif(blnShowCustomer,"Receipt Date","Issue Date")%>&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <%
                        Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate")), , intMode > 0 AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~15")) = 0, True))
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <% 
                        If blnShowCustomer Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Department</a>&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "&nbsp;")
                        End If
                    %>
                    &nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <input id='hdDeptID' type="hidden" value='<%=dtHdr.Rows(0).Item("DeptID")%>' />
                    <asp:DropDownList ID="cboDepartment" runat="server" Height="22" Width="98%" CssClass="questext2">
                    </asp:DropDownList>
                    <%
                        If blnShowCustomer Then
                            If Not cboDepartment.Visible And cboDepartment.Items.Count > 0 Then
                                Response.Write("&nbsp;<span class='questext2'>" & cboDepartment.SelectedItem.Text & "</span>&nbsp;")
                            ElseIf Not cboDepartment.Visible Then
                                Response.Write("&nbsp;")
                            End If
                            '' Response.Write("&nbsp;" & dtHdr.Rows(0).Item("Department") & "&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("<input id='txtDelvTgtDtHdr1' name='txtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ConfirmDelDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />")
                        Else
                            Response.Write("<input id='txtDelvTgtDtHdr1' name='txtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ETD")) & "' readonly class='InputNoBorder questext2' style='width:75px' />")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <%
                        If blnShowVendor Then
                            Response.Write("&nbsp;Vendor&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "&nbsp;")
                        End If
                    %>
                    <td width="28%" class="BorderRight BorderBottom">
                        <%
                            If blnShowVendor Then
                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
                            ElseIf blnShowCommercialInfo Then
                                Response.Write("<input id='txtCancelDtHdr2' name='txtCancelDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("DeliveryDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            Else
                                Response.Write("<input id='txtCancelDtHdr2' name='txtCancelDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            End If
                        %>
                    </td>
            </tr>
            <!----- Buyer PO No., Buyer, & Vendor Contact ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))%>No.&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <table width="100" border="0" cellpadding="0" cellspacing="0">
                        <tr>
                            <td width="96%" class='BorderRight'>
                                <%Response.Write("<input type='text' id='txtBuyerPO' name='txtBuyerPO' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='4' />")%>
                            </td>
                            <td width="2%" class="BorderRight questext2">
                                &nbsp;Rev.&nbsp;
                            </td>
                            <td width="2%">
                                <%Response.Write("<input type='text' id='txtRevisionNumber' name='txtRevisionNumber' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("RevisionNumber"), "'", "&#39;") & "' style='width: 40px' TabIndex='4' />")%>
                            </td>
                        </tr>
                    </table>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        If blnShowCustomer Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Buyer</a>&nbsp;")
                        Else : Response.Write("&nbsp;Delivery " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & "&nbsp;")
                        End If
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%If blnShowCustomer Then%>
                    <asp:DropDownList ID="cboBuyer" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="14">
                    </asp:DropDownList>
                    <%
                        If Not cboBuyer.Visible And cboBuyer.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboBuyer.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboBuyer.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                    <%Else
                            Response.Write("<input id='txtExtDelvTgtDtHdr1' name='txtExtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExtendedDt")) & "' readonly class='InputNoBorder' style='width:90px' />")
                        End If%>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <%
                        If blnShowVendor Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Contact</a>&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "&nbsp;")
                        End If
                    %>
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <%If blnShowVendor Then%>
                    <asp:DropDownList ID="cboMerch" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="25" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboMerch.Visible And cboMerch.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboMerch.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboMerch.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                    <%
                    ElseIf blnShowCommercialInfo Then
                        Response.Write("<input id='txtDelvTgtDtHdr2' name='txtDelvTgtDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ConfirmDelDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' TabIndex='24' />")
                    Else
                        Response.Write("<input id='txtDelvTgtDtHdr2' name='txtDelvTgtDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ETD")) & "' readonly class='InputNoBorder questext2' style='width:75px' TabIndex='24' />")
                    End If%>
                </td>
            </tr>
            <!----- Buyer PO Date, Season, & Currency ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))%>Date&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <%
                        Response.Write(FrontObject.GetC1DateTextHTML("txtBuyerPODt", "hdBuyerPODt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt")), , intMode > 0))
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "005" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questext'>Season</a>&nbsp;")
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboSeason" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="16">
                    </asp:DropDownList>
                    <%
                        If Not cboSeason.Visible And cboSeason.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboSeason.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboSeason.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td width="2%" class="BorderRight BorderBottom" valign="middle">
                    &nbsp;<a href="javascript:CallForm('180', '')" class="questext">Currency</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboCurrency" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="26">
                    </asp:DropDownList>
                    <%
                        If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboCurrency.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboCurrency.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
            </tr>
            <!----- File Number, Project Name & PO Level ----------------------->
            <tr>
                <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%= IIf(Val(strPOTypeID) = 41, "Issue Date", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "14")))%>&nbsp;
                </td>
                <td nowrap width="28%" class="BorderRight BorderBottom questext2">
                    <%
                        Response.Write("<input id='txtFileNumber' name='txtFileNumber' type='text' value='" & Replace(dtHdr.Rows(0).Item("FileNumber"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='7' />")
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
                    &nbsp;<a href="javascript:CallForm('485', '')" class="questext">Project Name</a>&nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboProjectName" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="27" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboProjectName.Visible And cboProjectName.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboProjectName.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboPOLevel.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
                    &nbsp;<a href="javascript:CallForm('350', '')" class="questext">PO Level</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="cboPOLevel" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="27" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboPOLevel.Visible And cboPOLevel.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboPOLevel.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboPOLevel.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
            </tr>
            <!----PO Category, Shipment Target Date, Factory -------------->
            <tr>
                <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    &nbsp;<a href="javascript:CallForm('450', '')" class="questext">PO Category</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom questext2">
                    <asp:DropDownList ID="cboPOCategory" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="17" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboPOCategory.Visible And cboPOCategory.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboPOCategory.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboPOCategory.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=IIf(Val(strPOTypeID) = 41, "Issue Date", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")))%>&nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%
                        If Val(strPOTypeID) = 41 Then
                            Response.Write(FrontObject.GetC1DateTextHTML("txtVendorIssueDt", "hdVendorIssueDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorIssueDt")), , intMode > 0))
                        Else
                            Response.Write("<input id='txtETD' name='txtETD' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:90px' />&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                    &nbsp;<a href="javascript:CallForm('ASSOLIST', '02')" class="questext"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "61"))%></a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <%
                        '' Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28"))
                        '' Response.write("<input id='txtExtDelvTgtDtHdr' name='txtExtDelvTgtDt' type='text' maxLength='10' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExtendedDt")) & "' readonly class='InputNoBorder questext2' style='width:75px'>")
                        Response.Write("<input type='hidden' id='hdVendorID2' name='hdVendorID2' value='" & dtHdr.Rows(0).Item("VendorID2") & "' />")
                        Response.Write("<input id='hdVendor2' name='hdVendor2' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;") & "' " _
                        & " onclick='javascript:CallForm(" & Chr(34) & "VEN2" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID2") & Chr(34) & ")' " _
                        & " readonly class='InputNoBorder AncHomePage' style='width:90%' TabIndex='68' />")
                        If intMode <> 0 Then
                            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor2" & Chr(34) & ", " & Chr(34) & "hdVendorID2" & Chr(34) & ")' alt='Select Vendor Factory' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
                        End If
                    %>
                </td>
            </tr>
            <% If blnVendorAcceptance Then%>
            <tr>
                <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    &nbsp;<a href="#" class="questext">Vendor Accept status</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom questext2">
                    <asp:DropDownList ID="cboVendorAcceptStatus" runat="server" Height="22" Width="100%"
                        Font-Size="X-Small" TabIndex="17" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboVendorAcceptStatus.Visible And cboVendorAcceptStatus.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboPOCategory.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboVendorAcceptStatus.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;Vendor Accept Date&nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%
						   
                        Response.Write(FrontObject.GetC1DateTextHTML("txtVendorAcceptDate", "hdVendorAcceptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptDate")), , intMode > 0))
						
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;&nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                </td>
            </tr>
            <% End If%>
            <!--------------------------------------------------------------------->
            <!--------Agent Commision---------------------------------------------->
            <% If blnAgentCommission Then%>
            <tr>
                <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        If blnShowCustomer Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Agent</a>&nbsp;")
                        Else : Response.Write("&nbsp;Agent&nbsp;")
                        End If
                    %>
                </td>
                <td width="28%" class="BorderRight BorderBottom questext2">
                    <asp:DropDownList ID="cboAgent" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="17" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not cboAgent.Visible And cboAgent.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboAgent.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboPOCategory.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <!----------------------------------------------------- Change By Anoop For Revised Remark and Date for Apparel Sourcing ----------------->
                <% 
                    'If Val(strPOTypeID) > 50 And CommonFxn.GetOption("302015132") Then
                    If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~77")) > 0 Then%>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;Revise Remark &nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%
						   
                        Response.Write("<input type='text' id='txtRevisedRemark' name='txtRevisedRemark'class='InputNoBorder'value='" & Replace(dtHdr.Rows(0).Item("ReviseRemark"), "'", "&#39;") & "' style='width: 100%' TabIndex='4' />")
                    %>
                </td>
                <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                    &nbsp;Rev Date &nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <%
                        Response.Write(FrontObject.GetC1DateTextHTML("txtRevDate", "HDRevDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RevDate")), , intMode > 0))
						   
                    %>
                </td>
                <%Else%>
                <td class="BorderRight BorderBottom questext2" colspan="4" valign="middle">
                    &nbsp;
                </td>
                </td>
                <% End If%>
            </tr>
            <%End If%>
            <!--------------------------------------------------------------------->
            <tr>
                <td class="FourPX" valign="middle" colspan="6">
                    &nbsp;
                </td>
            </tr>
            <tr class='yellow'>
                <td align='center' valign='middle' colspan='6'>
                    <%
                        Dim blnCompliant As Boolean
                        If Val(strPOTypeID) < 20 Then
                            blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                            Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questext", "ErrorMessage Bold") & "'>")
                            Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        End If
                    %>
                    <a href="javascript:CallMoreDetails()" class='questext'>More Details</a><span class="questext2 XXSmall">&nbsp;|&nbsp;</span>
                    <%
                        Dim strCommText, strCommStyle As String
                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText("51", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                        Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                        ' Enclosures
                        Response.Write("<a href='javascript:CallMandEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("MandatoryEnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("MandatoryEnclCount"), "0") & " Mandatory Enclosure(s)</a>")
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:CallEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                        
                    %>
                </td>
            </tr>
            <tr>
                <td class='NinePX' colspan='6'>
                    &nbsp;
                </td>
            </tr>
            <%Else%>
            <% If lblErrorMsg.Visible Then%>
            <tr>
                <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                    <asp:Label ID="Label1" runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:Label>&nbsp;
                </td>
            </tr>
            <%End If%>
            <!--========== PO Header ==========================================================================-->
            <!-----PO Type, Company, & M R ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;PO Type&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="AdvcboOrderType" runat="server" Height="22" Width="150px" Font-Size="X-Small"
                        TabIndex="1">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboOrderType.Visible And AdvcboOrderType.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboOrderType.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboOrderType.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <%
                        Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COLIST" & Chr(34) & ")' class='questext'>Company</a>&nbsp;")
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="AdvcboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="11">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboCompany.Visible And AdvcboCompany.Items.Count > 0 Then
                            Response.Write("&nbsp;")
                            If Trim(dtHdr.Rows(0).Item("CompanyID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>")
                            Response.Write("" & AdvcboCompany.SelectedItem.Text & "</a>&nbsp;")
                        ElseIf Not AdvcboCompany.Visible Then
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("<input type='hidden' id='hdCompanyID' name='hdCompanyID' value='" & dtHdr.Rows(0).Item("CompanyID") & "' />")
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;M R&nbsp;
                </td>
                <td width="28%" nowrap class="BorderRight BorderBottom questext2">
                    &nbsp;<a href="javascript:CallForm('MR', '<%=dtHdr.Rows(0).Item("MRTeam") %>')" class="AncHomePage"><%=dtHdr.Rows(0).Item("MR") %>&nbsp;</a>
                </td>
            </tr>
            <!----- Temporary PO No., Customer, & PO ID / Entry Date ----------------------->
            <tr>
                <!----- Section Modified By Niraj fOR Rules and Policy 11 Mar 2015 ----------------------->
                <%
                    Response.Write("<td nowrap style='display: " & IIf(IautoGenCode = 1, "", "none") & "' width='2%' class='BorderLeft BorderRight  questext2' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "&nbsp;</td>")
                %>
                <%
                    Response.Write("<td nowrap style='display: " & IIf(IautoGenCode = 1, "", "none") & "'  width='2%' class='BorderRight '><input type='text' id='txtIIPONo' name='txtIIPONo' class='InputNoBorder questext2 Bold' " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(IIf(Val(strPOTypeID) < 50, "21", "31")), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("IIPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='2' /></td>")
                %>
                <!----- Section Modified By Niraj fOR Rules and Policy 11 Mar 2015 ----------------------->
                <td nowrap width="2%" class="BorderRight questext2" valign="middle" nowrap>
                    <%
                        If blnShowCustomer Then
                            Response.Write("&nbsp;Customer&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "&nbsp;")
                        End If
                    %>
                    <td width="46%" class="BorderRight">
                        <%
                            If blnShowCustomer Then
                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "</a>&nbsp;")
                                Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
                            ElseIf blnShowCommercialInfo Then
                                Response.Write("<input id='txtCancelDtHdr1' name='txtCancelDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("DeliveryDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            Else
                                Response.Write("<input id='txtCancelDtHdr1' name='txtCancelDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            End If
                        %>
                    </td>
                    <% Response.Write("<td nowrap  style='display: " & IIf(IautoGenCode = 1, "", "none") & "'  width='2%' class='BorderRight questext2' valign='middle'>&nbsp;PO ID&nbsp;</td> ")%>
                    <% Response.Write("<td style='display: " & IIf(IautoGenCode = 1, "", "none") & "' width='28%' class='BorderRight questext2'>")%>
                    <%
                        'Dim strValue, strToolTip As String
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtHdr.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")), "'", "&#039;") & "]'", "")
                        End If
                        Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</span>")
                        Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                        Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDt")) & "</span>")
                    %>
                </td>
            </tr>
            <!----- Receipt Date, Department, & Vendor ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom BorderTop questext2"
                    valign="middle">
                    &nbsp;<%=Iif(blnShowCustomer,"Receipt Date","Issue Date")%>&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderTop BorderBottom">
                    <%
                        Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate")), , intMode > 0 AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~15")) = 0, True))
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom BorderTop questext2" valign="middle">
                    <% 
                        If blnShowCustomer Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Department</a>&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "&nbsp;")
                        End If
                    %>
                    &nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom BorderTop">
                    <asp:DropDownList ID="AdvcboDepartment" runat="server" Height="22" Width="98%" CssClass="questext2">
                    </asp:DropDownList>
                    <%
                        If blnShowCustomer Then
                            If Not AdvcboDepartment.Visible And AdvcboDepartment.Items.Count > 0 Then
                                Response.Write("&nbsp;<span class='questext2'>" & AdvcboDepartment.SelectedItem.Text & "</span>&nbsp;")
                            ElseIf Not AdvcboDepartment.Visible Then
                                Response.Write("&nbsp;")
                            End If
                            '' Response.Write("&nbsp;" & dtHdr.Rows(0).Item("Department") & "&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("<input id='txtDelvTgtDtHdr1' name='txtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ConfirmDelDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />")
                        Else
                            Response.Write("<input id='txtDelvTgtDtHdr1' name='txtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ETD")) & "' readonly class='InputNoBorder questext2' style='width:75px' />")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom BorderTop questext2" valign="middle">
                    <%
                        If blnShowVendor Then
                            Response.Write("&nbsp;Vendor&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "&nbsp;")
                        End If
                    %>
                    <td width="28%" class="BorderRight BorderBottom BorderTop">
                        <%
                            If blnShowVendor Then
                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
                            ElseIf blnShowCommercialInfo Then
                                Response.Write("<input id='txtCancelDtHdr2' name='txtCancelDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("DeliveryDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            Else
                                Response.Write("<input id='txtCancelDtHdr2' name='txtCancelDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' />&nbsp;")
                            End If
                        %>
                    </td>
            </tr>
            <!----- Buyer PO No., Buyer, & Vendor Contact ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))%>No.&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <table width="100" border="0" cellpadding="0" cellspacing="0">
                        <tr>
                            <td width="96%" class='BorderRight'>
                                <%--<input type="text" runat="server" id="txtBuyerPO" name="txtBuyerPO" class="InputNoBorder" "<% IIf(intMode > 0, "", "readonly") %>" value='<%=Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "&#39;") %>' style="width: 150px" TabIndex="4" />
                                --%>
                                <%Response.Write("<input type='text' id='txtBuyerPO' name='txtBuyerPO' onblur=ValidatePono('" & strpRowID & "') class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='4' />")%>
                            </td>
                            <td width="2%" class="BorderRight questext2">
                                &nbsp;Rev.&nbsp;
                            </td>
                            <td width="2%">
                                <%Response.Write("<input type='text' id='txtRevisionNumber' name='txtRevisionNumber' maxlength='50' readonly class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("RevisionNumber"), "'", "&#39;") & "' style='width: 40px' TabIndex='4' />")%>
                            </td>
                        </tr>
                    </table>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        If blnShowCustomer Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Buyer</a>&nbsp;")
                        Else : Response.Write("&nbsp;Delivery " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & "&nbsp;")
                        End If
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%If blnShowCustomer Then%>
                    <asp:DropDownList ID="AdvcboBuyer" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="14">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboBuyer.Visible And AdvcboBuyer.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboBuyer.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboBuyer.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                    <%Else
                            Response.Write("<input id='txtExtDelvTgtDtHdr1' name='txtExtDelvTgtDtHdr1' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExtendedDt")) & "' readonly class='InputNoBorder' style='width:90px' />")
                        End If%>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    <%
                        If blnShowVendor Then
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Contact</a>&nbsp;")
                        ElseIf blnShowCommercialInfo Then
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;")
                        Else
                            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "&nbsp;")
                        End If
                    %>
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <%If blnShowVendor Then%>
                    <asp:DropDownList ID="AdvcboMerch" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="25" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboMerch.Visible And AdvcboMerch.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboMerch.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboMerch.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                    <%
                    ElseIf blnShowCommercialInfo Then
                        Response.Write("<input id='txtDelvTgtDtHdr2' name='txtDelvTgtDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ConfirmDelDt")) & "' readonly class='InputNoBorder questext2' style='width:75px' TabIndex='24' />")
                    Else
                        Response.Write("<input id='txtDelvTgtDtHdr2' name='txtDelvTgtDtHdr2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ETD")) & "' readonly class='InputNoBorder questext2' style='width:75px' TabIndex='24' />")
                    End If%>
                </td>
            </tr>
            <!----- Buyer PO Date, Season, & Currency ----------------------->
            <tr>
                <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))%>Date&nbsp;
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom">
                    <%
                        Response.Write(FrontObject.GetC1DateTextHTML("txtBuyerPODt", "hdBuyerPODt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt")), , intMode > 0))
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                    nowrap>
                    <%
                        Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "005" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questext'>Season</a>&nbsp;")
                    %>
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="AdvcboSeason" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="16">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboSeason.Visible And AdvcboSeason.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboSeason.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboSeason.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td width="2%" class="BorderRight BorderBottom" valign="middle">
                    &nbsp;<a href="javascript:CallForm('180', '')" class="questext">Currency</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="AdvcboCurrency" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="26">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboCurrency.Visible And AdvcboCurrency.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboCurrency.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboCurrency.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
            </tr>
            <!-----  PO Level  Shipment----------------------->
            <tr>
                <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
                    &nbsp;<a href="javascript:CallForm('350', '')" class="questext">PO Level</a>&nbsp;
                </td>
                <td width="28%" class="BorderRight BorderBottom">
                    <asp:DropDownList ID="AdvcboPOLevel" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                        TabIndex="27" valign="Top">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboPOLevel.Visible And AdvcboPOLevel.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboPOLevel.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboPOLevel.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;<%=IIf(Val(strPOTypeID) = 41, "Issue Date", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")))%>&nbsp;
                </td>
                <td width="46%" class="BorderRight BorderBottom">
                    <%
                        If Val(strPOTypeID) = 41 Then
                            Response.Write(FrontObject.GetC1DateTextHTML("txtVendorIssueDt", "hdVendorIssueDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorIssueDt")), , intMode > 0))
                        Else
                            Response.Write("<input id='txtETD' name='txtETD' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ShipTargetDt")) & "' readonly class='InputNoBorder questext2' style='width:90px' />&nbsp;")
                        End If
                    %>
                </td>
                <td colspan="2" class="BorderRight BorderBottom questext2">
                </td>
            </tr>
            <!----PO Category,  Target Date, Factory -------------->
            <!--------------------------------------------------------------------->
            <!------------------------Section Added By Niraj For Advance Field 11 Mar 2015 --------------------------------------------->
            <%
                Response.Write("<tr id='tradv' name='tradv'  " _
    & " style='display: " & IIf(intAdvField = 1, "", "none") & "'>")
            %>
            </tr> </tr>
            <td class="BorderLeft BorderBottom BorderRight questext2" colspan="12" nowrap="nowrap"
                style="width: 2%" valign="middle">
                <%
                    intExShowAdvfield = FrontObject.GetFormConfig(dtFormConfig, "Advfield")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Advfield" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgAdvfield' id='exImgAdvfield' />")

                    Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "Advfield" & Chr(34) & ")'/>")
                    Response.Write("Advance Field</a>&nbsp;")
                %>
            </td>
            <!------------------File Number, Project Name & Factory --->
            <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
            %>
            </tr>
            <td class="BorderLeft BorderRight BorderBottom questext2" valign="middle" width="2%">
                &nbsp;<%= IIf(Val(strPOTypeID) = 41, "Issue Date", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "14")))%>&nbsp;
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap width="28%">
                <%
                    Response.Write("<input id='txtFileNumber' name='txtFileNumber' type='text' value='" & Replace(dtHdr.Rows(0).Item("FileNumber"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='7' />")
                %>
            </td>
            <td class="BorderRight BorderBottom" nowrap valign="middle" width="2%">
                &nbsp;<a class="questext" href="javascript:CallForm('485', '')">Project Name</a>&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="46%">
                <asp:DropDownList ID="AdvcboProjectName" runat="server" Font-Size="X-Small" Height="22"
                    TabIndex="27" valign="Top" Width="100%">
                </asp:DropDownList>
                <%
                    If Not AdvcboProjectName.Visible And AdvcboProjectName.Items.Count > 0 Then
                        Response.Write("&nbsp;<span class='questext2'>" & AdvcboProjectName.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not AdvcboProjectName.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap valign="middle" width="2%">
                &nbsp;<a class="questext" href="javascript:CallForm('ASSOLIST', '02')">Factory</a>&nbsp;
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <%
                    '' Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28"))
                    '' Response.write("<input id='txtExtDelvTgtDtHdr' name='txtExtDelvTgtDt' type='text' maxLength='10' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExtendedDt")) & "' readonly class='InputNoBorder questext2' style='width:75px'>")
                    Response.Write("<input type='hidden' id='hdVendorID2' name='hdVendorID2' value='" & dtHdr.Rows(0).Item("VendorID2") & "' />")
                    Response.Write("<input id='hdVendor2' name='hdVendor2' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;") & "' " _
                    & " onclick='javascript:CallForm(" & Chr(34) & "VEN2" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID2") & Chr(34) & ")' " _
                    & " readonly class='InputNoBorder AncHomePage' style='width:90%' TabIndex='68' />")
                    If intMode <> 0 Then
                        Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor2" & Chr(34) & ", " & Chr(34) & "hdVendorID2" & Chr(34) & ")' alt='Select Vendor Factory' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
                    End If
                %>
            </td>
            <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
            %>
            <!------------------PO Category --->
            <tr>
                <td class="BorderLeft BorderRight BorderBottom questext2" valign="middle" nowrap
                    width="2%">
                    &nbsp;<a class="questext" href="javascript:CallForm('450', '')">PO Category</a>&nbsp;
                </td>
                <td class="BorderRight BorderBottom questext2" width="28%">
                    <asp:DropDownList ID="AdvcboPOCategory" runat="server" Font-Size="X-Small" Height="22"
                        TabIndex="17" valign="Top" Width="100%">
                    </asp:DropDownList>
                    <%
                        If Not AdvcboPOCategory.Visible And AdvcboPOCategory.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & AdvcboPOCategory.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not AdvcboPOCategory.Visible Then
                            Response.Write("&nbsp;")
                        End If
                    %>
                </td>
                <td class="BorderRight BorderBottom questext2" colspan="4">
                </td>
                <!---------------- --------End Section Added By Niraj For Advance Field 11 Mar 2015------------------------------------------>
                <tr>
                    <td class="FourPX" colspan="6" valign="middle">
                        &nbsp;
                    </td>
                </tr>
                <tr class="yellow">
                    <td align="center" colspan="6" valign="middle">
                        <%
                            Dim blnCompliant As Boolean
                            If Val(strPOTypeID) < 20 Then
                                blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                                Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questext", "ErrorMessage Bold") & "'>")
                                Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")
                                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                            End If
                        %><a class="questext" href="javascript:CallMoreDetails()">More Details</a><span class="questext2 XXSmall">&nbsp;|&nbsp;</span>
                        <%
                            Dim strCommText, strCommStyle As String
                            strCommText = "" : strCommStyle = ""
                            strCommText = POFxn.GetCommentText("51", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                            Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                            ' Enclosures
                            Response.Write("<a href='javascript:CallMandEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("MandatoryEnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("MandatoryEnclCount"), "0") & " Mandatory Enclosure(s)</a>")
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                            Response.Write("<a href='javascript:CallEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                            Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                                & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                                & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                            Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                        
                        %>
                    </td>
                </tr>
                <tr>
                    <td class="NinePX" colspan="6">
                        &nbsp;
                    </td>
                </tr>
                <%End If%></tr>
        </table>
        <!--===============================================================================================-->
        <!--===== TabList Div =====================================================================================-->
        <div style="padding: 0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%">
                <tr>
                    <td class="tablistWrapper">
                        <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>">
                            <ul id="tabUL1">
                                <li><a id = "exHdrPOItemDetails_a" onclick="MakeMeSelected(this.id,'exHdrPOItemDetails')"; ><strong>Item Details</strong></a></li>
                            <li><a id = "exHdrPOValues_a" onclick="MakeMeSelected(this.id,'exHdrPOValues')"; ><strong>PO Calculations</strong></a></li>
                            <li><a id = "exHdrClaim_a" onclick="MakeMeSelected(this.id,'exHdrClaim')"; ><strong>Claim Committed</strong></a></li>
                            <li><a id = "exHdrPOTeamList_a" onclick="MakeMeSelected(this.id,'exHdrPOTeamList')"; ><strong>Team - Roles & Responsibilities</strong></a></li>
                            <li><a id = "exHdrPODetails_a" onclick="MakeMeSelected(this.id,'exHdrPODetails')"; ><strong>PO Details</strong></a></li>
                            <li><a id = "exHdrPORemarks_a" onclick="MakeMeSelected(this.id,'exHdrPORemarks')"; ><strong>Remarks</strong></a></li>
                            </ul>
                        </div>
                    </td>
                    <td class="scrollBtnContainer" align="left" style="display: none;" valign="bottom">
                        <span class="exHdrbtnScrollLeft" style="display: none;" onmousedown="javascript:scrollTab('tabUL1','left')">
                        </span><span class="exHdrbtnScrollRight" style="display: none;" onmousedown="javascript:scrollTab('tabUL1','right')">
                        </span>
                    </td>
                </tr>
            </table>
        </div>
        <!--===== TabList Container Div Start =====================================================================-->
        <div class="accordion" id="myAccordion1" style="background-color: #c0c0c0;">
            <div class="accordion-item">
                <h2 class="accordion-header" id="h1">
                    <button type="button" class="accordion-button collapsed" data-bs-toggle="collapse"
                        data-bs-target="#collapseOne1">
                        <b>Brief Details</b></button>
                </h2>
                <div id="collapseOne1" class="accordion-collapse collapse" data-bs-parent="#myAccordion1">
                    <div class="card-body">
                        <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0; width: 102%; margin-left: -15px; margin-right: -43px !important;","")%>">
                            <!--========== Item Details =======================================================================-->
                            <% If Not blnAdvancedMode Then%>
                            <% 
                                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemDetails")
                                Response.Write("<table name='exHdrPOItemDetails' id='exHdrPOItemDetails' " _
                                       & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                                       & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
                                ' -- Item Header --------------------------------------
                                Response.Write("<tr class='silver' height='22'>")
                                Response.Write("<td colspan='" & (12 + IIf(blnPrePack, 5, 0) + IIf(blnShowCommercialInfo Or Val(strPOTypeID) = 41, 2, 0) + IIf(HasSORef, 1, 0)) & "' class='BorderLeftSilver BorderTopSilver'>")
                                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                                 " onclick='ShowTree(" & Chr(34) & "POItemDetails" & Chr(34) & ", true)' " & _
                                 " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                         & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                                 " name='exImgPOItemDetails' id='exImgPOItemDetails' />")
                                Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemDetails" & Chr(34) & ", true)'>")
                                Response.Write("Item Details</a>")
                                Response.Write("</td>")

                                Response.Write("<td id='exPOItemDetailsNot' name='exPOItemDetailsNot' " _
                                                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                                                & " colspan='6' align='right' class='BorderTopSilver'>&nbsp;</td>")

                                Response.Write("<td id='exPOItemDetails' name='exPOItemDetails' " _
                                                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                                                & " colspan='" & IIf(IsMRPEnabled, 8, 7) & "' align='right' class='BorderTopSilver'>&nbsp;")
                                If intMode <> 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041") Then
                                    If Not blnAdvancedMode Then
                                        Response.Write("<a width='20%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                                        If dtItemHdr.Rows.Count > 0 Then
                                            Response.Write("<input type='hidden' id='hdItemRepeat' name='hdItemRepeat' value='" & Val(dtItemHdr.Rows(0).Item("ItemRepeat")) & "' />")
                                            Response.Write("<input type=radio id='rdItemRepeat' name='rdItemRepeat' value='0' " & IIf(Val(dtItemHdr.Rows(0).Item("ItemRepeat")) = 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetRadioLabel(document.Form1.rdItemRepeat[0],document.Form1.hdItemRepeat)' ", " disabled ") & " TabIndex='358' />")
                                            Response.Write("<a class='AncHomePage XXSmall' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdItemRepeat[0],document.Form1.hdItemRepeat)'", "") & " />New Item</a>")
                                            Response.Write("&nbsp;")
                                            Response.Write("<input type=radio id='rdItemRepeat' name='rdItemRepeat' value='1' " & IIf(Val(dtItemHdr.Rows(0).Item("ItemRepeat")) <> 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetRadioLabel(document.Form1.rdItemRepeat[1],document.Form1.hdItemRepeat)' ", " disabled ") & " TabIndex='358' />")
                                            Response.Write("<a class='AncHomePage XXSmall' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdItemRepeat[1],document.Form1.hdItemRepeat)'", "") & " />Repeat Item</a>")
                                            Response.Write("&nbsp;</a>")
                                        End If
                                        Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                                        Response.Write("<a href='javascript:AddItem2PO()' class='AncHomePage XXSmall'>Add Item to PO</a>")
                                    Else
                                        Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdNewItemDesc" & Chr(34) & ", " & Chr(34) & "hdNewItemID" & Chr(34) & ", " & Chr(34) & "btnHelpSelected" & Chr(34) & ")' ' class='AncHomePage XXSmall'>Add Item to PO</a>")
                                    End If
                                    ''   
                                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                                End If
                                ' Response.Write("</td>")
                                ' Response.Write("<td colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

                                If intMode <> 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "042") Then
                                    Response.Write("<a href='javascript:" & IIf(Val(strPOTypeID) < 50, "AddSample2PO()", "AddSalesOrder2PO()") & "' class='AncHomePage XXSmall'>" & IIf(Val(strPOTypeID) < 50, "Add Sample to PO", "Add Sales Order to PO") & "</a>")
                                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                                End If
                                Response.Write("</td>")
                                Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
                                Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
                                Response.Write("</tr>")
		        
                                ' -- Item Details -------------------------------------
                                Dim intLoop, intSrNo, intAllCommentCount, intUnreadCommentCount As Integer
                                Dim dblItAmount, dblOrderQty, dblShippedQty, dblAmount, dblWeight, dblCBM As Double
                                Dim strValID, strTemp, strAnchor, strValue1, strValue2, strItemRef, strItemBody As String
                                Dim dr() As DataRow

                                strAnchor = "" : strValID = "@#$%^&" : intSrNo = 0 : dblOrderQty = 0 : dblAmount = 0 : dblWeight = 0 : dblCBM = 0 : dblShippedQty = 0 : dblM_CBM = 0

                                ' ------ Format Column Headings ----------------------------------------------
                                Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderTopWhite silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                                Response.Write("<td align='center' colspan='5' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Set<br />Code</td>")
                                If blnPrePack Then
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Item No</td>")
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Material No</td>")
                                End If
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'><a href='javascript:CallForm(" & Chr(34) & "ITEM" & Chr(34) & ")' class='AncHomePage XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "†</a></td>")
                                If HasSORef Then
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Purchase<br/>Order No.</td>")
                                End If
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Particulars</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Quantity<br />per Set</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' colspan='2'>Quantity<br />Ordered</td>")
                                If blnPrePack Then
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>PPK Qty</td>")
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>PPK Total</td>")
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>PPK Price</td>")
                                End If
                                If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Price</td>")
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Amount</td>")
                                End If
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Inspected</br>Qty</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & IIf(Val(strPOTypeID) > 50, "Received", "Shipped") & "<br />Qty</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Delivery<br />Date")
                                dr = dtItemHdr.Select("Status = 0")
                                ' If intMode > 0 And dr.Length > 1 Then
                                If dr.Length > 1 Then
                                    If intMode > 0 Or dtHdr.Rows(0).Item("TeamMode") > 0 Or dtHdr.Rows(0).Item("IsTnAOwner") > 0 Then
                                        Response.Write("&nbsp;<img style='cursor: pointer' alt='Quick Update Wizard' title='Quick Update Wizard' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:OpenPOWizard(" & Chr(34) & dr(intLoop).Item("pRowID") & Chr(34) & ")' />")
                                    End If
                                End If
                                Response.Write("</td>")
                                ' Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "</td>")
                                ' Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</td>")
                                '-------- Added CBM & Weight in Table Item ----------------------------------------------------------------
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>CBM</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Master CBM</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Weight</td>")
	           
                                ' Written By Virendra Singh 09-2014
                                ' Due To Add MRP Module
                                '---------- ADD MRP Header Cell----------------'
                                If (IsMRPEnabled) Then
                                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>MRP</td>")
                                End If
	            
                                '-----------------------------------------------------------------------------------------------------------
                                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>TnA</td>")
                                Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=CheckedId('chkRemove','chk',this.checked,true) />")
                                Response.Write("</td>")
                                Response.Write("</tr>")
                                ' ----------------------------------------------------------------------------
	            
                                If dtItemHdr.Rows.Count > 0 Then
			    
                                    ' ------ Format Item Table ---------------------------------------------------
                                    For intLoop = 0 To dtItemHdr.Rows.Count - 1

                                        ' ------ Build Item Ref ------------------------------------------------------
                                        strItemRef = ""
                                        strValue = IIf(Val(strPOTypeID) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
			                
                                        If Trim(strValue) <> "" Then
                                            strItemRef &= Trim(strValue)
                                            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) & ")"
                                        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) = "" Then
                                            strItemRef &= Trim(dtItemHdr.Rows(intLoop).Item("ItemSet"))
                                        Else
                                            strItemRef &= FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2)
                                            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) & ")"
                                        End If
                                        ' ----------------------------------------------------------------------------

                                        dr = dtItemHdr.Select("pRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'")
                                        strTemp = IIf(dr.Length > 1, " rowspan='" & dr.Length & "'", "")
                                        strAnchor = "<a href='javascript:EditItemDtls(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")' class='AncHomePage XXSmall'>"

                                        Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                                     & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

                                        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                            ' Sr No.
                                            intSrNo += 1
                                            Response.Write("<td align='right' valign='top' class='BorderLeftSilver BorderRight BorderBottom XXSmall' " & strTemp & ">&nbsp;" & Format(intSrNo, "0") & ".&nbsp;</td>")

                                            ' Hot Status
                                            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                            Response.Write("<img style='cursor: pointer' alt='Set Item Visibility' " _
                                                & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(intLoop).Item("HotStatus"))) & "' " _
                                                & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                                                & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                                            Response.Write("</td>")

                                            ' Icon
                                            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                                            Response.Write("&nbsp;<img title='" & strValue2 & "' alt='" & strValue2 & "' src='" & strValue & "' />")
                                            Response.Write("</td>")

                                            ' Comment 
                                            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                                & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & "," _
                                                & Chr(34) & "52" & Chr(34) & "," _
                                                & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) _
                                                        & " - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2) _
                                                        & Chr(34) & "," _
                                                & Chr(34) & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. - " & Replace(Trim(dtHdr.Rows(0).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " - " & Trim(dtHdr.Rows(0).Item("IIPONo")) & "; " _
                                                        & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "; ", "") _
                                                        & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                                        & "SKU - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                                        & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) & "; " _
                                                        & IIf(blnShowCustomer, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                                        & IIf(blnShowVendor, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                                        & Chr(34) & ")"

                                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                                            strValue1 = POFxn.GetCommentIcon("52", Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                                            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                                            Response.Write("</td>")

                                            ' Enclosures
                                            Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom XXSmall' " & strTemp & ">")
                                            If dtItemHdr.Rows(intLoop).Item("EnclCount") > 0 Then
                                                strValue = "javascript:EditItemDtls(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
                                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                                strValue2 = Format(dtItemHdr.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)"
                                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                                            Else
                                                Response.Write("&nbsp;")
                                            End If
                                            Response.Write("</td>")
                                            '--------------------------------------------------------------

                                        End If

                                        ' ------ Build Tooltip Text --------------------------------------------------
                                        strItemBody = ""
                                        If blnShowCustomer And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                                        If blnShowVendor And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                                        If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                                        If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"

                                        strToolTip = ""
                                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                            strToolTip = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                                & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoop).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                                                & "] " _
                                                & "body=[<span>" & strItemBody & "</span>]'"
                                        End If
                                        ' ----------------------------------------------------------------------------

			                
                                        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                            ' Set Code
                                            Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom questext2' " & strTemp & ">")
                                            If Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) <> "" Then Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(intLoop).Item("ItemID") & Chr(34) & ")'>")
                                            Response.Write(strItemRef & "</a>&nbsp;</td>")
                                        End If
	                    
                                        If blnPrePack Then
                                            ' PPK Item No
                                            Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                            Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")'>")
                                            Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("PPKItemNo")))
                                            Response.Write("</a>&nbsp;</td>")
	                    
                                            ' PPK Material No
                                            Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                            Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")'>")
                                            Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("PPKMaterialNo")))
                                            Response.Write("</a>&nbsp;</td>")
                                        End If
	                    
                                        ' Item Code
                                        Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                        Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")'>")
                                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                            Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")))
                                        Else
                                            Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("ItemNo"), 2))
                                        End If
                                        If Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) & ")")
                                        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) & ")")

                                        ' Purchase Order No.
                                        If HasSORef Then
                                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                                            Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SOID") & Chr(34) & "," & Chr(34) & "301015000" & Chr(34) & ")'>")
                                            Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("SONo")))
                                            Response.Write("</a>&nbsp;</td>")
                                        End If
                        
                                        'Item Description
                                        Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                        Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Particulars") & "</a>&nbsp;")
                                        If Trim(dtItemHdr.Rows(intLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                                   & "Images\" & Trim(dtItemHdr.Rows(intLoop).Item("ItemImageName"))
                                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                                 "&Width=120&Height=120"
                                            Response.Write("<br/><img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                                             & " onclick='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' />")
                                        End If
                                        Response.Write("</td>")
				            
                                        ' Qty per set
                                        Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom'>&nbsp;")
                                        Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("QtySet"), "#,##0.##") & "</a> ")
                                        Response.Write("<input type='hidden' name='hdItemQCQty' id='hdItemQCQty' value='" & dtItemHdr.Rows(intLoop).Item("QCQty") & "' /> ")
                                        Response.Write("</td>")

                                        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                            If dtItemHdr.Rows(intLoop).Item("Status") <> "50" Then
                                                If blnShowCommercialInfo Then
                                                    dblItAmount = dtItemHdr.Rows(intLoop).Item("ItemAmount")
                                                Else
                                                    dblItAmount = dtItemHdr.Rows(intLoop).Item("Qty") * dtItemHdr.Rows(intLoop).Item("PurPrice")
                                                End If
                                                dblOrderQty += dtItemHdr.Rows(intLoop).Item("Qty")
                                                dblShippedQty += dtItemHdr.Rows(intLoop).Item("ShippedQty")
                                                dblAmount += dblItAmount
                                            Else
                                                dblItAmount = dtItemHdr.Rows(intLoop).Item("ItemAmount")
                                            End If
			                    
                                            ' Order Qty
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                            Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("Qty"), "#,##0.##") & "</a> ")
                                            Response.Write("<input type='hidden' name='txtQCQty' id='txtQCQty' value='" & Format(dtItemHdr.Rows(intLoop).Item("SetQCQty"), "#,##0.##") & "' /> ")
                                            Response.Write("</td>")
				                
                                            ' Unit
                                            Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                            Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Unit") & "</a> ")
                                            Response.Write("</td>")
				                
	                          
                                            If blnPrePack Then
                                                ' PPK Qty
                                                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                                Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("PPKQty"), "#,##0.##") & "</a> ")
                                                Response.Write("</td>")
	                        
	                        
                                                ' PPK Total
                                                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                                Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("PPKTotal"), "#,##0.##") & "</a> ")
                                                Response.Write("</td>")
	                        
                                                ' PPK Price
                                                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                                Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("PPKPrice"), "#,##0.##") & "</a> ")
                                                Response.Write("</td>")
                                            End If
	                        
                                            If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                                ' Price
                                                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                                Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item(IIf(blnShowCommercialInfo, "Price", "PurPrice")), "#,##0.####") & "</a> ")
                                                Response.Write("</td>")
    				                
                                                ' Amount
                                                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                                Response.Write("" & strAnchor & Format(dblItAmount, "#,##0.##") & "</a> ")
                                                Response.Write("</td>")
                                            End If

                                            ' Inspected Qty
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                            If dtItemHdr.Rows(intLoop).Item("InspectedQty") > 0 Then
                                                Response.Write("<a class='questext' style='cursor:pointer;' href='javascript:jsCallMasterForm(" & Chr(34) & "QRE" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(intLoop).Item("QRHdrID") & Chr(34) & ",1,1)'>")
                                            End If
                                            Response.Write(Format(dtItemHdr.Rows(intLoop).Item("InspectedQty"), "#,##0.##") & "</a>")
                                            Response.Write("</td>")

                                            ' Shipped Qty
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                            Response.Write("<a class='questext' href='javascript:OpenInvoice(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")'>")
                                            Response.Write(Format(dtItemHdr.Rows(intLoop).Item("ShippedQty"), "#,##0.##") & "</a>")
                                            Response.Write("</td>")

                                            ' ------ Build Tooltip Text --------------------------------------------------
                                            strItemBody = ""
                                            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
                               
                                                strItemBody &= "<span class=ErrorMessage>" _
                                                & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & ":</b> " _
                                                & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) _
                                                & "</span><br />"
                                                '     If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) & "<br />"
                                            End If
                                            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD")) & "<br />"
                                            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) & "<br />"
                                            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
                                                strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) & "</span><br />"
                                            End If
                                            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory")) & "<br />"
                                            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("DeliveryDt")) & "<br />"
                                            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("InDCDate")) & "<br />"
                                            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("InStoreDate")) & "<br />"
                                            If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                                            If Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")), "'", "&#039;") & "<br />"
                                            If Trim(dtItemHdr.Rows(intLoop).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                                            If Trim(dtItemHdr.Rows(intLoop).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PortofLoading")), "'", "&#039;") & "<br />"
                                            If Trim(dtItemHdr.Rows(intLoop).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                                            If Trim(dtItemHdr.Rows(intLoop).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("Destination")), "'", "&#039;") & "<br />"

                                            strToolTip = ""
                                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                                strToolTip = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                                    & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoop).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                                                    & "] " _
                                                    & "body=[<span>" & strItemBody & "</span>]'"
                                            End If
                                            ' ----------------------------------------------------------------------------
                                            ' Ship Via
                                            Response.Write("<td " & strToolTip & " nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Shipvia") & "</a>&nbsp;")
                                            Response.Write("</td>")
				                
                                            ' Delivery Date
                                            Response.Write("<td " & strToolTip & " nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            Response.Write("" & strAnchor & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDeliveryDt")) & "</a>&nbsp;")
                                            Response.Write("</td>")
				                
                                            ' Customer Reference
                                            ' Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            ' Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("CustomerItemRef") & "</a>&nbsp;")
                                            ' Response.Write("</td>")
				                
                                            ' Vendor Reference
                                            ' Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            ' Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("VendorItemRef") & "</a>&nbsp;")
                                            ' Response.Write("</td>")
			                    
                                            ' CBM
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            Response.Write("" & strAnchor & Format(Val(dtItemHdr.Rows(intLoop).Item("CBM")) * Val(dtItemHdr.Rows(intLoop).Item("Qty")), "##0.###") & "</a>")
                                            Response.Write("</td>")
                                            dblCBM += Val(Val(dtItemHdr.Rows(intLoop).Item("CBM")) * Val(dtItemHdr.Rows(intLoop).Item("Qty")))
			                    
                                            ' Master CBM
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            Response.Write("" & strAnchor & If(Val(dtItemHdr.Rows(intLoop).Item("OPQty")) < 1, "0", Format(Val(dtItemHdr.Rows(intLoop).Item("OPCBM")) * (Val(dtItemHdr.Rows(intLoop).Item("Qty")) / Val(dtItemHdr.Rows(intLoop).Item("OPQty"))), "##0.###")) & "</a>")
                                            Response.Write("</td>")
                                            If Val(dtItemHdr.Rows(intLoop).Item("OPQty")) > 0 Then
                                                dblM_CBM += Val(Val(dtItemHdr.Rows(intLoop).Item("OPCBM")) * (Val(dtItemHdr.Rows(intLoop).Item("Qty")) / Val(dtItemHdr.Rows(intLoop).Item("OPQty"))))
                                            End If
                            
                                            ' Weight
                                            Dim ItemWeight As Double
                                            Dim strWeightUnit As String
                                            ItemWeight = Val(Val(dtItemHdr.Rows(intLoop).Item("Qty")) * Val(dtItemHdr.Rows(intLoop).Item("Weight")))
                                            strWeightUnit = IIf(Val(ItemWeight) > 0, IIf(dtItemHdr.Rows(intLoop).Item("WeightUnit") = 0, "Kgs", "Lbs"), "")
                                            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                            Response.Write("" & strAnchor & Format(Val(ItemWeight), "##0.###") & " " & strWeightUnit & "</a>")
                                            Response.Write("</td>")
                                            dblWeight += ItemWeight
                                        End If
                                        ' Written By Virendra Singh 09-2014
                                        ' Due To Add MRP Module
                                        ' --- Show MRP Cells -----------------------------------------------
                                        arrMRP = dtItemHdr.Rows(intLoop).Item("POMRPMessage").ToString().Split("|")
                                        strMRPActivity = arrMRP(0)
                                        If IsMRPEnabled Then
                                            If Trim(strMRPActivity) <> "" Then
                                                Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & Chr(34) & "," & 0 & ")' class='ErrorMessage XXSmall'>" & Trim(strMRPActivity) & "</a>&nbsp;</a>")
                                                Response.Write("</td>")
                                            Else
                                                If arrMRP.Length > 1 Then
                                                    strMRPActivity &= arrMRP(1)
                                                End If
                                                If arrMRP.Length > 2 Then
                                                    strMRPHdrID = arrMRP(2)
                                                End If
	                            
                                                Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                                Response.Write("<a class='AncHomePage XXSmall' href='javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & Chr(34) & "," & 1 & "," & Chr(34) & strMRPHdrID & Chr(34) & ")'>" & Trim(strMRPActivity) & "</a>&nbsp;</a>")
                                                Response.Write("</td>")
                                            End If
                                        End If
                                        ' ------ Validate TnA Generation ---------------------------------------------
                                        strValue2 = Trim(dtItemHdr.Rows(intLoop).Item("POTnAMessage"))
                                        ' ----------------------------------------------------------------------------

                                        '-------------- TnA Activity ------------------------------
                                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                                        If Trim(strValue2) <> "" Then
                                            Response.Write("<span class='ErrorMessage XXSmall'>" & strValue2 & "</span>")
                                        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("TnAID")) = "" Then
                                            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' class='ErrorMessage XXSmall'>Production Route missing</a>")
                                        ElseIf IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then
                                            ' If intMode > 0 And Val(dtHdr.Rows(0).Item("Status")) = 0 And dtItemHdr.Rows(intLoop).Item("Status") = 0 Then
                                            If dtHdr.Rows(0).Item("IsTnAOwner") > 0 _
                                                    And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) _
                                                    And dtItemHdr.Rows(intLoop).Item("Status") = 0 Then
                                                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>Generate</a>")
                                            End If
                                        Else
                                            Response.Write("<div nowrap>")
	                        
                                            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>")

                                            ' Comment 
                                            intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""

                                            intAllCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                                            If intAllCommentCount < 1 Then
                                                strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty)
                                            Else
                                                intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                                                If intUnreadCommentCount > 0 Then
                                                    strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed)
                                                    strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                                                Else
                                                    strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon)
                                                End If
                                                strValue2 &= Format(intAllCommentCount, "#") & " "
                                            End If
                                            strValue2 &= "Comments"
                                            Response.Write("&nbsp;<img alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' />")

                                            Response.Write("<img border='0' src='" & IIf(dtItemHdr.Rows(intLoop).Item("TnAIncompleteCount") = 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)) & "'/>")
                                            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt")) & "")
                                            Response.Write("</a>&nbsp;")
                                            If CommonFxn.User.ContactType < 1 Then
                                                strValue = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ")"
                                                strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Wizard)
                                                Response.Write("<img alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                            End If
                                            Response.Write("</div>")
                                        End If
                                        Response.Write("&nbsp;</td>")

                                        ' Select Checkbox
                                        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                            Response.Write("<td align='center' valign='top' class='BorderRightSilver BorderBottom' " & strTemp & ">&nbsp;")
                                            If intMode > 0 Then
                                                Response.Write("<input type='checkbox' name='chkRemove' id='chkRemove' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "|" & dtItemHdr.Rows(intLoop).Item("ItemSet") & "' />")
                                            End If
                                            Response.Write("</td>")
                                        End If
	                   
                                        Response.Write("</tr>")
                                        strValID = dtItemHdr.Rows(intLoop).Item("pRowID")
                                    Next
                                End If

                                ' ------ Format Footer -------------------------------------------------------
                                Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                       & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                                Response.Write("<td colspan='" & 9 + IIf(blnPrePack, 2, 0) + IIf(HasSORef, 1, 0) & "' align='left' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
	            
                                If Val(CommonFxn.GetValidationValue(10)) > 0 Then
                                    Dim k As Integer = Val(CommonFxn.GetValidationValue(10))
                                    For intLoop = 0 To k
                                        strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & (51 + intLoop).ToString("00")))
                                        If Trim(strValue) = "" Then strValue = "Visibility " & (intLoop)
                                        Response.Write("&nbsp;&nbsp;<img src='" & POFxn.GetPOItemVisibilityIcon(intLoop) & "' />")
                                        Response.Write("<span class='questext2'>" & strValue & ";</span>&nbsp;")
                                    Next
                                End If
                                dtHdr.Rows(0).Item("vGoodsValue") = Format(dblAmount, "#,##0.##")
                                Response.Write("</td>")
                                Response.Write("<td nowrap align='right' id='TotalOrdQty' class='BorderRight BorderTop Bold questext2'> &nbsp;" & Format(dblOrderQty, "#,##0.##") & "</td>")
                                Response.Write("<td nowrap align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;</td>")
                
                                If blnPrePack Then
                                    Response.Write("<td nowrap colspan='3' align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;</td>")
                                End If
                
                                If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                    Response.Write("<td colspan='2' align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;" & Format(dblAmount, "#,##0.##") & "</td>")
                                End If
                                Response.Write("<td nowrap align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;</td>")
                                Response.Write("<td nowrap align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;" & Format(dblShippedQty, "#,##0.##") & "</td>")
                                Response.Write("<td colspan='" & 7 + IIf(blnPrePack, 5, 0) & "' align='right' class='BorderTop BorderRightSilver'>")
                                Response.Write("<input id='hdSetItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallItemDtlForm()' type='text' name='hdSetItem' />")
                                Response.Write("<input id='hdSetSample' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallSampleDtlForm()' type='text' name='hdSetSample' />")
                                Response.Write("<input id='hdAddSOItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallSalesOrderDtlForm()' type='text' name='hdAddSOItem' />")
                                Response.Write("<input type='hidden' name='hdSetitemids' id='hdSetitemids' />")
                                Response.Write("<input type='hidden' name='hdSaveItemDtl' id='hdSaveItemDtl'/>")
                                Response.Write("<input type='hidden' name='hdSetsampleids' id='hdSetsampleids'/> ")
                                Response.Write("<input type='hidden' name='hdSaveSampleDtl' id='hdSaveSampleDtl'/>")
                            %>
                            <%Else%>
                            <% 
                                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemDetails")
                                Response.Write("<table name='exHdrPOItemDetails' id='exHdrPOItemDetails' " _
                                       & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                                       & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
                                ' -- Item Header --------------------------------------
                                Response.Write("<tr class='silver' height='22'>")
                                Response.Write("<td colspan='" & (11 + IIf(blnShowCommercialInfo Or Val(strPOTypeID) = 41, 2, 0)) & "' class='BorderLeftSilver BorderTopSilver'>")
                                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                                 " onclick='ShowTree(" & Chr(34) & "POItemDetails" & Chr(34) & ", true)' " & _
                                 " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                         & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                                 " name='exImgPOItemDetails' id='exImgPOItemDetails' />")
                                Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemDetails" & Chr(34) & ", true)'>")
                                Response.Write("Item Details</a>")
                                Response.Write("</td>")

                                Response.Write("<td id='exPOItemDetailsNot' name='exPOItemDetailsNot' " _
                                                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                                                & " colspan='6' align='right' class='BorderTopSilver'>&nbsp;</td>")

                                Response.Write("<td id='exPOItemDetails' name='exPOItemDetails' " _
                                                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                                                & " colspan='" & IIf(IsMRPEnabled, 7, 6) & "' align='right' class='BorderTopSilver'>&nbsp;")
                                If intMode <> 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041") Then
                                    If Not blnAdvancedMode Then
                                        Response.Write("<a href='javascript:AddItem2PO()' class='AncHomePage XXSmall'>Add Item to PO</a>")
                                    Else
                                        Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdNewItemDesc" & Chr(34) & ", " & Chr(34) & "hdNewItemID" & Chr(34) & ", " & Chr(34) & "btnHelpSelected" & Chr(34) & ")' ' class='AncHomePage XXSmall'>Add Item to PO</a>")
                                    End If
	                    
	                
	               
	               
                                    ''
	                
                                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                                End If
                                ' Response.Write("</td>")
                                ' Response.Write("<td colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

                                If intMode <> 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "042") Then
                                    Response.Write("<a href='javascript:" & IIf(Val(strPOTypeID) < 50, "AddSample2PO()", "AddSalesOrder2PO()") & "' class='AncHomePage XXSmall'>" & IIf(Val(strPOTypeID) < 50, "Add Sample to PO", "Add Sales Order to PO") & "</a>")
                                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                                End If
                                Response.Write("</td>")
                                Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
                                Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
                                Response.Write("</tr>")
	            
	            
                                ''Added By 
                                Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                                Response.Write("<td width=100%' align='center' valign='middle'  colspan='14'>")
                                Response.Write("<table id='ProductPOAddItem_Table' name = 'ProductPOAddItem_Table' border='0' style='width:100%'></table>")
                                Response.Write("</td")
                                Response.Write("</tr>")
		        
                                ' -- Item Details -------------------------------------
                                'Dim intLoop, intSrNo, intAllCommentCount, intUnreadCommentCount As Integer
                                'Dim dblItAmount, dblOrderQty, dblShippedQty, dblAmount, dblWeight, dblCBM As Double
                                'Dim strValID, strTemp, strAnchor, strValue1, strValue2, strItemRef, strItemBody As String
                                'Dim dr() As DataRow

                                'strAnchor = "" : strValID = "@#$%^&" : intSrNo = 0 : dblOrderQty = 0 : dblAmount = 0 : dblWeight = 0 : dblCBM = 0 : dblShippedQty = 0

                                '' ------ Format Column Headings ----------------------------------------------
                                'Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                '             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                                'Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderTopWhite silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                                'Response.Write("<td align='center' colspan='5' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Set<br />Code</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'><a href='javascript:CallForm(" & Chr(34) & "ITEM" & Chr(34) & ")' class='AncHomePage XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "†</a></td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Particulars</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Quantity<br />per Set</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' colspan='2'>Quantity<br />Ordered</td>")
                                'If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                '    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Price</td>")
                                '    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Amount</td>")
                                'End If
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & IIf(Val(strPOTypeID) > 50, "Received", "Shipped") & "<br />Qty</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Delivery<br />Date")
                                'dr = dtItemHdr.Select("Status = 0")
                                '' If intMode > 0 And dr.Length > 1 Then
                                'If dr.Length > 1 Then
                                '    If intMode > 0 Or dtHdr.Rows(0).Item("TeamMode") > 0 Or dtHdr.Rows(0).Item("IsTnAOwner") > 0 Then
                                '        Response.Write("&nbsp;<img style='cursor: pointer' alt='Quick Update Wizard' title='Quick Update Wizard' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:OpenPOWizard(" & Chr(34) & dr(intLoop).Item("pRowID") & Chr(34) & ")' />")
                                '    End If
                                'End If
                                'Response.Write("</td>")
                                '' Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "</td>")
                                '' Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</td>")
                                ''-------- Added CBM & Weight in Table Item ----------------------------------------------------------------
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>CBM</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Weight</td>")
	           
                                '' Written By Virendra Singh 09-2014
                                '' Due To Add MRP Module
                                ''---------- ADD MRP Header Cell----------------'
                                'If (IsMRPEnabled) Then
                                '    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>MRP</td>")
                                'End If
	            
                                ''-----------------------------------------------------------------------------------------------------------
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>TnA</td>")
                                'Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>&nbsp;</td>")
                                'Response.Write("</tr>")
                                ' ----------------------------------------------------------------------------
	            
                                'If dtItemHdr.Rows.Count > 0 Then
                                '    Dim strExistingItem As String
                                '    strExistingItem = "''"
	                
                                '    ' ------ Format Item Table ---------------------------------------------------
                                '    For intLoop = 0 To dtItemHdr.Rows.Count - 1

                                '        strExistingItem = strExistingItem + "," + "'" + dtItemHdr.Rows(intLoop).Item("ItemID") + "'" ''Added By niraj for bind existing item
                                '        ' ------ Build Item Ref ------------------------------------------------------
                                '        strItemRef = ""
                                '        strValue = IIf(Val(strPOTypeID) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
			                
                                '        If Trim(strValue) <> "" Then
                                '            strItemRef &= Trim(strValue)
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) & ")"
                                '        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) = "" Then
                                '            strItemRef &= Trim(dtItemHdr.Rows(intLoop).Item("ItemSet"))
                                '        Else
                                '            strItemRef &= FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2)
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescr")) & ")"
                                '        End If
                                '        ' ----------------------------------------------------------------------------

                                '        dr = dtItemHdr.Select("pRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'")
                                '        strTemp = IIf(dr.Length > 1, " rowspan='" & dr.Length & "'", "")
                                '        strAnchor = "<a href='javascript:EditItemDtls(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")' class='AncHomePage XXSmall'>"

                                '        Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                '                     & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

                                '        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                '            ' Sr No.
                                '            intSrNo += 1
                                '            Response.Write("<td align='right' valign='top' class='BorderLeftSilver BorderRight BorderBottom XXSmall' " & strTemp & ">&nbsp;" & Format(intSrNo, "0") & ".&nbsp;</td>")

                                '            ' Hot Status
                                '            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                '            Response.Write("<img style='cursor: pointer' alt='Set Item Visibility' " _
                                '                & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(intLoop).Item("HotStatus"))) & "' " _
                                '                & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                                '                & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                                '            Response.Write("</td>")

                                '            ' Icon
                                '            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                '            strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                                '            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                                '            Response.Write("&nbsp;<img title='" & strValue2 & "' alt='" & strValue2 & "' src='" & strValue & "' />")
                                '            Response.Write("</td>")

                                '            ' Comment 
                                '            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                '                & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & "," _
                                '                & Chr(34) & "52" & Chr(34) & "," _
                                '                & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) _
                                '                        & " - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2) _
                                '                        & Chr(34) & "," _
                                '                & Chr(34) & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. - " & Replace(Trim(dtHdr.Rows(0).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                '                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " - " & Trim(dtHdr.Rows(0).Item("IIPONo")) & "; " _
                                '                        & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "; ", "") _
                                '                        & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                '                        & "SKU - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                '                        & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) & "; " _
                                '                        & IIf(blnShowCustomer, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                '                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                '                        & IIf(blnShowVendor, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                '                        & Chr(34) & ")"

                                '            intAllCommentCount = 0 : intUnreadCommentCount = 0
                                '            strValue1 = POFxn.GetCommentIcon("52", Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                                '            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                                '            Response.Write("<td nowrap align='center' valign='top' class='BorderBottom XXSmall' " & strTemp & ">")
                                '            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                                '            Response.Write("</td>")

                                '            ' Enclosures
                                '            Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom XXSmall' " & strTemp & ">")
                                '            If dtItemHdr.Rows(intLoop).Item("EnclCount") > 0 Then
                                '                strValue = "javascript:EditItemDtls(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
                                '                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                '                strValue2 = Format(dtItemHdr.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)"
                                '                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                                '            Else
                                '                Response.Write("&nbsp;")
                                '            End If
                                '            Response.Write("</td>")
                                '            '--------------------------------------------------------------

                                '        End If

                                '        ' ------ Build Tooltip Text --------------------------------------------------
                                '        strItemBody = ""
                                '        If blnShowCustomer And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                                '        If blnShowVendor And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                                '        If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                                '        If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"

                                '        strToolTip = ""
                                '        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                '            strToolTip = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                '                & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoop).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                                '                & "] " _
                                '                & "body=[<span>" & strItemBody & "</span>]'"
                                '        End If
                                '        ' ----------------------------------------------------------------------------

			                
                                '        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                '            ' Set Code
                                '            Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom questext2' " & strTemp & ">")
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) <> "" Then Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(intLoop).Item("ItemID") & Chr(34) & ")'>")
                                '            Response.Write(strItemRef & "</a>&nbsp;</td>")
                                '        End If
				            
                                '        ' Item Code
                                '        Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                '        Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")'>")
                                '        Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(intLoop).Item("ItemNo"), 2))
                                '        If Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) & ")")
                                '        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) & ")")

                                '        'Item Description
                                '        Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom'>")
                                '        Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Particulars") & "</a>&nbsp;")
                                '        If Trim(dtItemHdr.Rows(intLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                                '            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                '                   & "Images\" & Trim(dtItemHdr.Rows(intLoop).Item("ItemImageName"))
                                '            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                '                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                '                 "&Width=120&Height=120"
                                '            Response.Write("<br/><img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                                '             & " onclick='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' />")
                                '        End If
                                '        Response.Write("</td>")
				            
                                '        ' Qty per set
                                '        Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom'>&nbsp;")
                                '        Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("QtySet"), "#,##0.##") & "</a> ")
                                '        Response.Write("<input type='hidden' name='hdItemQCQty' id='hdItemQCQty' value='" & dtItemHdr.Rows(intLoop).Item("QCQty") & "' /> ")
                                '        Response.Write("</td>")

                                '        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                '            If dtItemHdr.Rows(intLoop).Item("Status") <> "50" Then
                                '                If blnShowCommercialInfo Then
                                '                    dblItAmount = dtItemHdr.Rows(intLoop).Item("ItemAmount")
                                '                Else
                                '                    dblItAmount = dtItemHdr.Rows(intLoop).Item("Qty") * dtItemHdr.Rows(intLoop).Item("PurPrice")
                                '                End If
                                '                dblOrderQty += dtItemHdr.Rows(intLoop).Item("Qty")
                                '                dblShippedQty += dtItemHdr.Rows(intLoop).Item("ShippedQty")
                                '                dblAmount += dblItAmount
                                '            Else
                                '                dblItAmount = dtItemHdr.Rows(intLoop).Item("ItemAmount")
                                '            End If
			                    
                                '            ' Order Qty
                                '            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                '            Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item("Qty"), "#,##0.##") & "</a> ")
                                '            Response.Write("<input type='hidden' name='txtQCQty' id='txtQCQty' value='" & Format(dtItemHdr.Rows(intLoop).Item("SetQCQty"), "#,##0.##") & "' /> ")
                                '            Response.Write("</td>")
				                
                                '            ' Unit
                                '            Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                '            Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Unit") & "</a> ")
                                '            Response.Write("</td>")
				                
                                '            If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                '                ' Price
                                '                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                '                Response.Write("" & strAnchor & Format(dtItemHdr.Rows(intLoop).Item(IIf(blnShowCommercialInfo, "Price", "PurPrice")), "#,##0.####") & "</a> ")
                                '                Response.Write("</td>")
    				                
                                '                ' Amount
                                '                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                '                Response.Write("" & strAnchor & Format(dblItAmount, "#,##0.##") & "</a> ")
                                '                Response.Write("</td>")
                                '            End If

                                '            ' Shipped Qty
                                '            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">&nbsp;")
                                '            Response.Write("<a class='questext' href='javascript:OpenInvoice(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowID") & Chr(34) & ")'>")
                                '            Response.Write(Format(dtItemHdr.Rows(intLoop).Item("ShippedQty"), "#,##0.##") & "</a>")
                                '            Response.Write("</td>")

                                '            ' ------ Build Tooltip Text --------------------------------------------------
                                '            strItemBody = ""
                                '            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
                                '                strItemBody &= "<span class=ErrorMessage>" _
                                '                & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & ":</b> " _
                                '                & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) _
                                '                & "</span><br />"
                                '            End If
                                '            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD")) & "<br />"
                                '            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) & "<br />"
                                '            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
                                '                strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) & "</span><br />"
                                '            End If
                                '            If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory")) & "<br />"
                                '            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("DeliveryDt")) & "<br />"
                                '            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("InDCDate")) & "<br />"
                                '            If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("InStoreDate")) & "<br />"
                                '            If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")), "'", "&#039;") & "<br />"
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PortofLoading")), "'", "&#039;") & "<br />"
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                                '            If Trim(dtItemHdr.Rows(intLoop).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("Destination")), "'", "&#039;") & "<br />"

                                '            strToolTip = ""
                                '            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                '                strToolTip = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                '                    & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoop).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoop).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                                '                    & "] " _
                                '                    & "body=[<span>" & strItemBody & "</span>]'"
                                '            End If
                                '            ' ----------------------------------------------------------------------------
                                '            ' Ship Via
                                '            Response.Write("<td " & strToolTip & " nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("Shipvia") & "</a>&nbsp;")
                                '            Response.Write("</td>")
				                
                                '            ' Delivery Date
                                '            Response.Write("<td " & strToolTip & " nowrap align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            Response.Write("" & strAnchor & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDeliveryDt")) & "</a>&nbsp;")
                                '            Response.Write("</td>")
				                
                                '            ' Customer Reference
                                '            ' Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            ' Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("CustomerItemRef") & "</a>&nbsp;")
                                '            ' Response.Write("</td>")
				                
                                '            ' Vendor Reference
                                '            ' Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            ' Response.Write("" & strAnchor & dtItemHdr.Rows(intLoop).Item("VendorItemRef") & "</a>&nbsp;")
                                '            ' Response.Write("</td>")
			                    
                                '            ' CBM
                                '            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            Response.Write("" & strAnchor & Format(Val(dtItemHdr.Rows(intLoop).Item("CBM")) * Val(dtItemHdr.Rows(intLoop).Item("Qty")), "##0.###") & "</a>")
                                '            Response.Write("</td>")
                                '            dblCBM += Val(Val(dtItemHdr.Rows(intLoop).Item("CBM")) * Val(dtItemHdr.Rows(intLoop).Item("Qty")))
			                    
                                '            ' Weight
                                '            Dim ItemWeight As Double
                                '            Dim strWeightUnit As String
                                '            ItemWeight = Val(Val(dtItemHdr.Rows(intLoop).Item("Qty")) * Val(dtItemHdr.Rows(intLoop).Item("Weight")))
                                '            strWeightUnit = IIf(Val(ItemWeight) > 0, IIf(dtItemHdr.Rows(intLoop).Item("WeightUnit") = 0, "Kgs", "Lbs"), "")
                                '            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderBottom' " & strTemp & ">")
                                '            Response.Write("" & strAnchor & Format(Val(ItemWeight), "##0.###") & " " & strWeightUnit & "</a>")
                                '            Response.Write("</td>")
                                '            dblWeight += ItemWeight
                                '        End If
                                '        ' Written By Virendra Singh 09-2014
                                '        ' Due To Add MRP Module
                                '        ' --- Show MRP Cells -----------------------------------------------
                                '        arrMRP = dtItemHdr.Rows(intLoop).Item("POMRPMessage").ToString().Split("|")
                                '        strMRPActivity = arrMRP(0)
                                '        If IsMRPEnabled Then
                                '            If Trim(strMRPActivity) <> "" Then
                                '                Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                '                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & Chr(34) & "," & 0 & ")' class='ErrorMessage XXSmall'>" & Trim(strMRPActivity) & "</a>&nbsp;</a>")
                                '                Response.Write("</td>")
                                '            Else
                                '                If arrMRP.Length > 1 Then
                                '                    strMRPActivity &= arrMRP(1)
                                '                End If
                                '                If arrMRP.Length > 2 Then
                                '                    strMRPHdrID = arrMRP(2)
                                '                End If
	                            
                                '                Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                '                Response.Write("<a class='ErrorMessage XXSmall' href='javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & Chr(34) & "," & 1 & "," & Chr(34) & strMRPHdrID & Chr(34) & ")'>" & Trim(strMRPActivity) & "</a>&nbsp;</a>")
                                '                Response.Write("</td>")
                                '            End If
                                '        End If
                                '        ' ------ Validate TnA Generation ---------------------------------------------
                                '        strValue2 = Trim(dtItemHdr.Rows(intLoop).Item("POTnAMessage"))
                                '        ' ----------------------------------------------------------------------------

                                '        '-------------- TnA Activity ------------------------------
                                '        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                                '        If Trim(strValue2) <> "" Then
                                '            Response.Write("<span class='ErrorMessage XXSmall'>" & strValue2 & "</span>")
                                '        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("TnAID")) = "" Then
                                '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' class='ErrorMessage XXSmall'>Production Route missing</a>")
                                '        ElseIf IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then
                                '            ' If intMode > 0 And Val(dtHdr.Rows(0).Item("Status")) = 0 And dtItemHdr.Rows(intLoop).Item("Status") = 0 Then
                                '            If dtHdr.Rows(0).Item("IsTnAOwner") > 0 _
                                '                    And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) _
                                '                    And dtItemHdr.Rows(intLoop).Item("Status") = 0 Then
                                '                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>Generate</a>")
                                '            End If
                                '        Else
                                '            Response.Write("<div nowrap>")
	                        
                                '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>")

                                '            ' Comment 
                                '            intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""

                                '            intAllCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                                '            If intAllCommentCount < 1 Then
                                '                strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty)
                                '            Else
                                '                intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                                '                If intUnreadCommentCount > 0 Then
                                '                    strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed)
                                '                    strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                                '                Else
                                '                    strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon)
                                '                End If
                                '                strValue2 &= Format(intAllCommentCount, "#") & " "
                                '            End If
                                '            strValue2 &= "Comments"
                                '            Response.Write("&nbsp;<img alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' />")

                                '            Response.Write("<img border='0' src='" & IIf(dtItemHdr.Rows(intLoop).Item("TnAIncompleteCount") = 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)) & "'/>")
                                '            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt")) & "")
                                '            Response.Write("</a>&nbsp;")
                                '            If CommonFxn.User.ContactType < 1 Then
                                '                strValue = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ")"
                                '                strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Wizard)
                                '                Response.Write("<img alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                '            End If
                                '            Response.Write("</div>")
                                '        End If
                                '        Response.Write("&nbsp;</td>")

                                '        ' Select Checkbox
                                '        If Trim(strValID) <> dtItemHdr.Rows(intLoop).Item("pRowID") Then
                                '            Response.Write("<td align='center' valign='top' class='BorderRightSilver BorderBottom' " & strTemp & ">&nbsp;")
                                '            If intMode > 0 Then
                                '                Response.Write("<input type='checkbox' name='chkRemove' id='chkRemove' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "|" & dtItemHdr.Rows(intLoop).Item("ItemSet") & "' />")
                                '            End If
                                '            Response.Write("</td>")
                                '        End If
	                   
                                '        Response.Write("</tr>")
                                '        strValID = dtItemHdr.Rows(intLoop).Item("pRowID")
                                '    Next
                                'End If

                                ' ------ Format Footer -------------------------------------------------------
                                Response.Write("<tr id='exPOItemDetails' name='exPOItemDetails' " _
                                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                                Response.Write("<td colspan='9' align='left' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
	            
                                If Val(CommonFxn.GetValidationValue(10)) > 0 Then
                                    Dim k As Integer = Val(CommonFxn.GetValidationValue(10))
                                    For intLoop = 0 To k
                                        strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & (51 + intLoop).ToString("00")))
                                        If Trim(strValue) = "" Then strValue = "Visibility " & (intLoop)
                                        Response.Write("&nbsp;&nbsp;<img src='" & POFxn.GetPOItemVisibilityIcon(intLoop) & "' />")
                                        Response.Write("<span class='questext2'>" & strValue & ";</span>&nbsp;")
                                    Next
                                End If
                                ''dtHdr.Rows(0).Item("vGoodsValue") = Format(dblAmount, "#,##0.##")
                                Response.Write("</td>")
                                '' Response.Write("<td nowrap align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;" & Format(dblOrderQty, "#,##0.##") & "</td>")
                                Response.Write("<td nowrap align='left' class='BorderRight BorderTop Bold questext2'>Total Amount : <input id='txtTotalAmt' readonly style='WIDTH: 80px; HEIGHT: 15px' value='0' type='text' name='txtTotalAmt' /> </td>") '' Added By Niraj For Total Amount 17 Mar 2015
                                If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then
                                    ''Response.Write("<td colspan='2' align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;" & Format(dblAmount, "#,##0.##") & "</td>")
                                End If
                                ''Response.Write("<td nowrap align='right' class='BorderRight BorderTop Bold questext2'>&nbsp;" & Format(dblShippedQty, "#,##0.##") & "</td>")
                                Response.Write("<td colspan='7' align='right' class='BorderTop BorderRightSilver'>")
                                Response.Write("<input id='hdSetItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallItemDtlForm()' type='text' name='hdSetItem' />")
                                Response.Write("<input id='hdSetSample' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallSampleDtlForm()' type='text' name='hdSetSample' />")
                                Response.Write("<input id='hdAddSOItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallSalesOrderDtlForm()' type='text' name='hdAddSOItem' />")
                                Response.Write("<input type='hidden' name='hdSetitemids' id='hdSetitemids' />")
                                Response.Write("<input type='hidden' name='hdSaveItemDtl' id='hdSaveItemDtl'/>")
                                Response.Write("<input type='hidden' name='hdSetsampleids' id='hdSetsampleids'/> ")
                                Response.Write("<input type='hidden' name='hdSaveSampleDtl' id='hdSaveSampleDtl'/>")
                            %>
                            <%End If%>
                            <input type='submit' name='btnSetUpdate' id='btnSetUpdate' value='Update Item Status'
                                class='InputButtonBorder XXSmall' style='width: 110px; height: 20px' runat='server' />
                            <input type='submit' name='btnSetHold' id='btnSetHold' value='Hold...' class='InputButtonBorder XXSmall'
                                style='width: 60px; height: 20px' runat='server' />
                            <%
                                If btnSetCancel.Visible Then
                                    Response.Write("<input type='button' name='btnCancelReason' id='btnCancelReason' value='Cancel...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='CancelPO(" & Chr(34) & btnSetCancel.ClientID & Chr(34) & ")' />")
                                End If
                            %>
                            <input type='submit' name='btnSetClose' id='btnSetClose' value='Close...' class='InputButtonBorder XXSmall'
                                style='width: 60px; height: 20px' runat='server' />
                            <input type='submit' name='btnSetRework' id='btnSetRework' value='Rework...' class='InputButtonBorder XXSmall'
                                style='width: 60px; height: 20px' runat='server' />
                            <input type='submit' name='btnSetDelete' id='btnSetDelete' value='Delete...' class='InputButtonBorder XXSmall'
                                style='width: 60px; height: 20px' runat='server' />
                            <input type='button' name='btnSetCancel' id='btnSetCancel' value='Cancel...' class='InputButtonBorder XXSmall'
                                style='width: 0px; height: 0px; display: none' runat='server' />
                            <%
                                Response.Write("&nbsp;</tD>")
                                Response.Write("</tr>")
                                Response.Write("<tr><td colspan='" & (19 + IIf(blnShowCommercialInfo Or Val(strPOTypeID) = 41, 2, 0) + IIf(blnPrePack, 5, 0)) & "' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
                                Response.Write("</table>")
                                ' ===============================================================================================
                                DisplayPOCalculation()
                                DisplayPOClaimValueRow()
                                Response.Write("<table width='100%'>")
                                Response.Write("<tr>")
                                Response.Write("<td width='100%' valign='top' colspan='2'>")
                                DisplayTeamList()
                                Response.Write("</td>")
                                Response.Write("</tr>")
                                Response.Write("</table>")
			    
                                ' ===== More Detail =============================================================================
                                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POMoreDetails")
                            %>
                            <table id="exHdrPODetails" name="exHdrPODetails" cellpadding="1" cellspacing="0"
                                width="100%" border="0">
                                <tr class="silver" height="22">
                                    <td nowrap align="left" colspan="9" class='BorderLeftSilver BorderRight BorderTopSilver'>
                                        <%
                                            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                                             " onclick='ShowTree(" & Chr(34) & "POMoreDetails" & Chr(34) & ", true)' " & _
                                             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                                             " name='exImgPOMoreDetails' id='exImgPOMoreDetails' />")
                                            Response.Write("&nbsp;<a id='MoreDetails' name='MoreDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POMoreDetails" & Chr(34) & ", true)'>")
                                            Response.Write("PO Details</a>")
                                        %>
                                    </td>
                                    <td align="right" valign="middle" class='BorderRightSilver BorderTopSilver'>
                                        <% If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")%>
                                        &nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;
                                    </td>
                                </tr>
                                <!-------- Customer's Code, Color Code, PO Verified ON, & LC Not Required ----------------------------->
                                <tr id='exPOMoreDetails' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        &nbsp;Customer's Code&nbsp;
                                    </td>
                                    <td width="28%" nowrap class="BorderRight BorderBottom">
                                        <%
                                            Response.Write("<input type='text' id='txtCustomerCode' name='txtCustomerCode' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("CustomerCode"), "'", "&#39;") & "' style='width: 100%' TabIndex='112' />")
                                        %>
                                    </td>
                                    <%
                                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                                            Dim strSrc = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif"
                                            Response.Write("<td width='2%' nowrap class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Color Code&nbsp;</td>")
                                            Response.Write("<td width='48%' colspan='3' nowrap class='BorderRight BorderBottom'>")
                                    %>
                                    <asp:DropDownList ID="cboColorCode" runat="server" Height="22" Width="80px" CssClass="questext2">
                                    </asp:DropDownList>
                                    <%
                                        If Not cboColorCode.Visible And cboColorCode.Items.Count > 0 Then
                                            Response.Write("&nbsp;<span class='questext2'>" & cboColorCode.SelectedItem.Text & "</span>&nbsp;")
                                        ElseIf Not cboColorCode.Visible Then
                                            Response.Write("&nbsp;")
                                        End If
                                    %>
                                    <%
                                        If dtHdr.Rows(0).Item("Count") <> 0 Then
                                            Response.Write("<IMG style='CURSOR: pointer' alt='Color History' src='" & strSrc & "' onclick='CallHistory()'>")
                                        End If
                                        Response.Write("</td>")
                                    Else
                                        Response.Write(" <td nowrap colspan='4' class=' BorderBottom BorderRight'>&nbsp;&nbsp;</td>")
                                    End If
                                    %>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2 Bold"
                                        valign="middle">
                                        &nbsp;PO Verified&nbsp;
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0'><tr>")
                                            If intMode > 0 Then
                                                Response.Write("<td width='1%' nowrap>")
                                                Response.Write("<input type='checkbox' id='chkPOVerifiedON' name='chkPOVerifiedON' value='1' " _
                                                     & " " & IIf(IsDBNull(dtHdr.Rows(0).Item("POVerifiedON")), "", " checked ") & " " _
                                                     & " " & IIf(intMode > 0, " onclick=javascript:SetDateOnCheckByID('txtPOVerifiedON','chkPOVerifiedON',0) ", " disabled ") & " />")
                                                Response.Write("&nbsp;</td>")
                                            End If
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtPOVerifiedON", "hdPOVerifiedON", _
                                                CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("POVerifiedON")), , intMode > 0, False, , True, _
                                                "SetCheckbobOnDateChangeByID(" & Chr(34) & "txtPOVerifiedON" & Chr(34) & "," & Chr(34) & "chkPOVerifiedON" & Chr(34) & ",0)"))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2 Bold"
                                        valign="middle">
                                        &nbsp;Letter of Credit (LC)&nbsp;
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom questext2">
                                        <%
                                            Response.Write("<input type='checkbox' id='chkLCNotRequired' name='chkLCNotRequired' value='1' " _
                                                    & " " & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) < 1, "", " checked ") & " " _
                                                    & " " & IIf(intMode > 0, " onclick='javascript:LCNotRequired_OnCheck(false)' ", " disabled ") & " />&nbsp;")
                                            If intMode > 0 Then Response.Write("<a class='questext' href='javascript:LCNotRequired_OnCheck(true)' >")
                                            Response.Write("Not Required</a>&nbsp;")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Bill To, Ship To, PI Received, & LC Expected On ------------------------>
                                <tr id='exPOMoreDetails' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td class="BorderLeftSilver BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        <%
                                            If blnShowCustomer Then
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Bill To</a>&nbsp;")
                                            Else
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Bill To</a>&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboBillAddress" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="114">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboBillAddress.Visible And cboBillAddress.Items.Count > 0 Then
                                                Response.Write("&nbsp;" & cboBillAddress.SelectedItem.Text & "&nbsp;")
                                            ElseIf Not cboBillAddress.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        <%
                                            If blnShowCustomer Then
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Ship To</a>&nbsp;")
                                            Else
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Ship To</a>&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td colspan="3" class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboShipAddress" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="113">
                                        </asp:DropDownList>
                                        <%
                                            If intShipToCount > 1 Then
                                                Response.Write("&nbsp;multiple&nbsp;")
                                            ElseIf Not cboShipAddress.Visible And cboShipAddress.Items.Count > 0 Then
                                                Response.Write("&nbsp;" & cboShipAddress.SelectedItem.Text & "&nbsp;")
                                            ElseIf Not cboShipAddress.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2 Bold"
                                        valign="middle">
                                        &nbsp;PI Received&nbsp;
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0'><tr>")
                                            If intMode > 0 Then
                                                Response.Write("<td width='1%' nowrap>")
                                                Response.Write("<input type='checkbox' id='chkPIReceivedON' name='chkPIReceivedON' value='1' " _
                                                    & " " & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "", " checked ") & " " _
                                                    & " " & IIf(intMode > 0, " onclick='javascript:PIReceived_OnCheck(0)' ", " disabled ") & " />")
                                                Response.Write("&nbsp;</td>")
                                            End If
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIReceivedON", "hdPIReceivedON", _
                                                CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIReceivedON")), , intMode > 0, False, , True, "PIReceived_OnDateChange()"))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnLCExpectedON' name='spnLCExpectedON' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0, "visibility:hidden;", "") & "'>Expected ON:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblLCExpectedON' name='tblLCExpectedON' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0, "visibility:hidden;", "") & "' ><tr>")
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpectedON", "hdLCExpectedON", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("LCExpectedON")), , intMode > 0))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Price Term, Payment Term, PI Date, & LC Received ON -------------------------->
                                <tr id='exPOMoreDetails' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" width="2%"
                                        valign="middle">
                                        &nbsp;<a href="javascript:CallForm('165', '')" class="questext">Price Term</a>&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom">
                                        <asp:DropDownList ID="cboPriceTerm" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="116">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboPriceTerm.Visible And cboPriceTerm.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboPriceTerm.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboPriceTerm.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;<a href="javascript:CallForm('170', '')" class="questext">Payment Term</a>&nbsp;
                                    </td>
                                    <td colspan="<%=Iif(Val(strPOTypeID)=41,1,3)%>" class="BorderRight BorderBottom">
                                        <asp:DropDownList ID="cboPayTerm" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="117">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboPayTerm.Visible And cboPayTerm.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboPayTerm.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboPayTerm.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <%If Val(strPOTypeID) = 41 Then%>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;<a href="javascript:CallForm('170', '')" class="questext">Vendor</a>&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom">
                                        <asp:DropDownList ID="cboPurPayTerm" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="117">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboPurPayTerm.Visible And cboPurPayTerm.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboPurPayTerm.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboPurPayTerm.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <%End If%>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        align="right" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnPIDate' name='spnPIDate' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "'>PI Date:</span>&nbsp;")
                                        %>
                                    </td>
                                    <td class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblPIDate' name='tblPIDate' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "' ><tr>")
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIDate", "hdPIDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIDate")), , intMode > 0))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnLCReceivedON' name='spnLCReceivedON' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0, "visibility:hidden;", "") & "'>Received ON:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblLCReceivedON' name='tblLCReceivedON' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0, "visibility:hidden;", "") & "' ><tr>")
                                            If intMode > 0 Then
                                                Response.Write("<td nowrap width='1%'>")
                                                Response.Write("<input type='checkbox' id='chkLCReceivedON' name='chkLCReceivedON' value='1' " _
                                                    & " " & IIf(IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "", " checked ") & " " _
                                                    & " " & IIf(intMode > 0, " onclick='javascript:LCReceived_OnCheck(0)' ", " disabled ") & " />")
                                                Response.Write("&nbsp;</td>")
                                            End If
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCReceivedON", "hdLCReceivedON", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("LCReceivedON")), , _
                                                intMode > 0, False, , , "LCReceived_OnDateChange()"))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Forwarder, Shipment Term, Ship Term Days, PI No, & LC No. -------------------------->
                                <tr id='exPOMoreDetails' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td class="BorderLeftSilver BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        <%
                                            If Val(strPOTypeID) < 50 Then
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>")
                                            Else
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>")
                                            End If
                                            Response.Write("Forwarder</a>&nbsp;")
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboForwarder" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="117">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboForwarder.Visible And cboForwarder.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboForwarder.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboForwarder.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;<a href="javascript:CallForm('160', '')" class="questext">Shipment Term</a>&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom">
                                        <input type='hidden' name='hdShipTermChangeReason' id="hdShipTermChangeReason" />
                                        <asp:DropDownList ID="cboShipmentTerm" runat="server" Height="22" Width="100%" onchange="javascript:OpenReasonBox(this,'hdShipTermChangeReason',1);"
                                            CssClass="questext2" TabIndex="115">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboShipmentTerm.Visible And cboShipmentTerm.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboShipmentTerm.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboShipmentTerm.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;<%=IIf(blnPadding And blnShowCommercialInfo, "Padding", "")%>&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom">
                                        <%
                                            Response.Write("<input type='text' name='txtPaddingDays' id='txtPaddingDays' value='" & dtHdr.Rows(0).Item("PaddingDays") & "' onblur='checkNumeric(this, 0)' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:80px;text-align:right;" & IIf(blnShowCommercialInfo And blnPadding, "", "visibility:hidden") & "' TabIndex='118' />&nbsp;<span class='XXSmall'>days</span>")
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnPINo' name='spnPINo' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "'>PI Number:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<input id='txtPINo' name='txtPINo' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("PINo"), "'", "&#39;") & "' class='InputBorder questext2' style='width:106px; height:20px;" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "'/>")
                                            '' PI Print
                                            If Trim(dtHdr.Rows(0).Item("PIHdrID")) <> "" Then
                                                Response.Write("<img style='cursor:pointer' " _
                                                & "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/Print.jpg' " _
                                                & "onclick='javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("PIHdrID")) & Chr(34) & ", " & Chr(34) & "PI" & Chr(34) & ", " & Chr(34) & "PISheet_Entry" & Chr(34) & ")' />")
                                            End If
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnLCNumber' name='spnLCNumber' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "'>LC Number:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<input id='txtLCNo' name='txtLCNo' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("LCNo"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:106px; height:20px; " & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "' tabindex='121' />")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Conf. Delivery Date; Container, TEU, PI Modified On & LC Date -------------------------->
                                <tr id='Tr1' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        <%
                                            If blnShowCommercialInfo Then
                                                If IsDBNull(dtItemDt.Rows(0).Item("ExtendedDt")) Then
                                                    Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;")
                                                Else
                                                    Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & "&nbsp;")
                                                End If
                                            End If
                                        %>
                                        &nbsp;
                                    </td>
                                    <td width="28%" nowrap class="BorderRight BorderBottom">
                                        <%
                                            If blnShowCommercialInfo Then
                                                If IsDBNull(dtItemDt.Rows(0).Item("ExtendedDt")) Then
                                                    strValue = CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ConfirmDelDt"))
                                                Else
                                                    strValue = CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExtendedDt"))
                                                End If
                                                Response.Write("<input id='txtDelTgtDtFtr2' name='txtDelTgtDtFtr2' type='text' maxLength='11' value='" & strValue & "' readonly class='InputNoBorder questext2' style='width:75px'>")
                                            End If
                                        %>
                                        &nbsp;
                                    </td>
                                    <td width="2%" nowrap class="BorderRight BorderBottom questext2" valign="middle">
                                        &nbsp;Container&nbsp;
                                    </td>
                                    <td width="28%" nowrap class="BorderRight BorderBottom">
                                        <asp:DropDownList ID="cboContainer" onchange="GetContainerTEU()" runat="server" Height="22"
                                            Width="100%" CssClass="questext2" TabIndex="123">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboContainer.Visible And cboContainer.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboContainer.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboContainer.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;TEU&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <%
                                            Response.Write("<input id='txtContainerTEU' name='txtContainerTEU' type='text' maxlength='8' value='" & Format(Val(dtHdr.Rows(0).Item("ContainerTEU")), "##0.###") & "' " & IIf(intMode <> 0 And Trim(cboContainer.SelectedValue) = "", "", "readonly") & " class='InputBorder questext2' style='width:80px; text-align :right; margin-right: 4px;' onblur='checkNumeric(this, 0)' tabindex='124' />")
                                            Response.Write("&nbsp;<input id='txtContainerTEUDs' name='txtContainerTEUDs' type='text' maxlength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("ContainerTEUDs")), "'", "&#39;") & "' " & IIf(intMode <> 0 And Trim(cboContainer.SelectedValue) = "", "", "readonly") & " class='InputBorder questext2' style='width:60px; " & IIf(intMode <> 0 And Trim(cboContainer.SelectedValue) = "", "", "display:none;") & "' tabindex='125' />")
                                        %>
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        align="right" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnPIModifiedON' name='spnPIModifiedON' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "'>Modified ON:</span>&nbsp;")
                                        %>
                                    </td>
                                    <td class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblPIModifiedON' name='tblPIModifiedON' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "' ><tr>")
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIModifiedON", "hdPIModifiedON", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIModifiedON")), , intMode > 0))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnLCDate' name='spnLCDate' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "'>Date of Issue:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblLCDate' name='tblLCDate' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "' ><tr>")
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCDate", "hdLCDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("LCDate")), , intMode > 0))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Ex Factory, Weight, PI Sent On, & LC Expiry -------------------------------->
                                <tr id='Tr2' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24"))%>&nbsp;
                                    </td>
                                    <td width="28%" nowrap class="BorderRight BorderBottom">
                                        <%
                                            Response.Write("<input id='txtExFactoryDt' name='txtExFactoryDt' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item("ExFactory")) & "' readonly class='InputNoBorder questext2' style='width:75px'>")
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;Weight&nbsp;
                                    </td>
                                    <td colspan='2' class="BorderRight BorderBottom questext2">
                                        <%
                                            Response.Write("<input type='text' id='txtTotalWeight' name='txtTotalWeight' value='" & Format(dtHdr.Rows(0).Item("POHdrWeight"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:90px;text-align:right' TabIndex='132' />")
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        <%
                                            Response.Write("<input type=radio id='rdOPWt' name='rdOPWt' value='0' " & IIf(dtHdr.Rows(0).Item("POHdrWeightUnit") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOPWt[0], document.Form1.hdWeightUnit)'' TabIndex='133' />")
                                            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[0], document.Form1.hdWeightUnit)'", "") & " />Kgs</a>")
                                            Response.Write("&nbsp;")
                                            Response.Write("<input type=radio id='rdOPWt' name='rdOPWt' value='1' " & IIf(dtHdr.Rows(0).Item("POHdrWeightUnit") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOPWt[1], document.Form1.hdWeightUnit)'' TabIndex='134' />")
                                            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[1], document.Form1.hdWeightUnit)'", "") & " />Lbs</a>")
                                            Response.Write("<input type='hidden' id='hdWeightUnit' name='hdWeightUnit' value='" & dtHdr.Rows(0).Item("POHdrWeightUnit") & "' >")
                                            Response.Write("&nbsp;")
                                        %>
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        align="right" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnPISentON' name='spnPISentON' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "'>Sent ON:</span>&nbsp;")
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblPISentON' name='tblPISentON' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")), "visibility:hidden;", "") & "' ><tr>")
                                            If intMode > 0 Then
                                                Response.Write("<td width='1%' nowrap>")
                                                Response.Write("<input type='checkbox' id='chkPISentON' name='chkPISentON' value='1' " _
                                                    & " " & IIf(IsDBNull(dtHdr.Rows(0).Item("PISentON")), "", " checked ") & " " _
                                                    & " " & IIf(intMode > 0, " onclick=javascript:SetDateOnCheckByID('txtPISentON','chkPISentON',0) ", " disabled ") & " />")
                                                Response.Write("&nbsp;</td>")
                                            End If
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtPISentON", "hdPISentON", _
                                                 CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PISentON")), , intMode > 0, False, , True, _
                                                "SetCheckbobOnDateChangeByID(" & Chr(34) & "txtPISentON" & Chr(34) & ", " & Chr(34) & "chkPISentON" & Chr(34) & ", 0)"))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                    <td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" align="right"
                                        width="2%" valign="middle">
                                        <%
                                            Response.Write("&nbsp;<span id='spnLCExpiryON' name='spnLCExpiryON' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "'>LC Expiry ON:</span>&nbsp;</td>")
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <%
                                            Response.Write("<table id='tblLCExpiryON' name='tblLCExpiryON' cellspacing='0' cellpadding='0' valign='middle' width= '100%' border='0' style='" & IIf(Val(dtHdr.Rows(0).Item("LCNotRequired")) > 0 Or IsDBNull(dtHdr.Rows(0).Item("LCReceivedON")), "visibility:hidden;", "") & "' ><tr>")
                                            Response.Write("<td width='1%'>")
                                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpiryON", "hdLCExpiryON", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("LCExpiryON")), , intMode > 0))
                                            Response.Write("</td>")
                                            Response.Write("<td width='98%'>&nbsp;</td>")
                                            Response.Write("</tr></table>")
                                        %>
                                    </td>
                                </tr>
                                <!-------- Delivery Date, CBM & Vendor's Bank, Cusomter's Bank -------------------------------->
                                <tr id='Tr3' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & IIf(blnShowCommercialInfo, "21", "23")))%>&nbsp;
                                    </td>
                                    <td width="28%" nowrap class="BorderRight BorderBottom">
                                        <%Response.Write("<input id='txtCancelDt2' name='txtCancelDt2' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemDt.Rows(0).Item(IIf(blnShowCommercialInfo, "DeliveryDt", "ShipTargetDt"))) & "' readonly class='InputNoBorder questext2' style='width:75px;" & IIf(blnShowCommercialInfo, "", "visibility:hidden") & "'>&nbsp;")%>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;CBM&nbsp;
                                    </td>
                                    <td colspan='2' class="BorderRight BorderBottom questext2">
                                        <%
                                            Response.Write("<input id='txtTotalCBM' name='txtTotalCBM' type='text' maxlength='10' value='" & Format(Val(dtHdr.Rows(0).Item("POHdrCBM")), "##0.###") & "' " & IIf(intMode <> 0, "", "readonly") & " class='InputBorder questext2' style='width:90px; text-align :right' onblur='checkNumeric(this, 0)' tabindex='131' />")
                                        %>
                                        &nbsp;Master CBM
                                        <%
                                            Response.Write("<input id='txtMasterCBM' name='txtMasterCBM' type='text' maxlength='10' value='" & Format(Val(dblM_CBM), "##0.###") & "' readonly class='InputBorder questext2' style='width:80px; text-align :right' onblur='checkNumeric(this, 0)' tabindex='131' />")
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        <%
                                            If intMode > 0 Then
                                                Response.Write("<input type='button' name='btnReCalculate' id='btnReCalculate' value='Re-Compute CBM' class='InputButtonBorder XXSmall' style='WIDTH: 110px; HEIGHT: 18px' onclick='javascript:CalculateCBMnWeight()' />")
                                            End If
                                        %>
                                        &nbsp;
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        <%
                                            If Val(strPOTypeID) > 50 Or (Val(strPOTypeID) < 20 And CommonFxn.GetValidationValue(79) < 1) Then
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Vendor's Bank</a>&nbsp;")
                                            Else
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Our Bank</a>&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <asp:DropDownList ID="cboVendorBank" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="122">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboVendorBank.Visible And cboVendorBank.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboVendorBank.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboVendorBank.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        <%
                                            If Val(strPOTypeID) < 50 Then
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Customer's Bank</a>&nbsp;")
                                            Else
                                                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ", " & Chr(34) & "#Address" & Chr(34) & ")' class='questext'>Our Bank</a>&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                        <asp:DropDownList ID="cboCustomerBank" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="122">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboCustomerBank.Visible And cboCustomerBank.Items.Count > 0 Then
                                                Response.Write("&nbsp;<span class='questext2'>" & cboCustomerBank.SelectedItem.Text & "</span>&nbsp;")
                                            ElseIf Not cboCustomerBank.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                </tr>
                                <!-------- Notify Party i and Notify Party 2 -------------------------------->
                                <tr id='Tr4' name='exPOMoreDetails' style='display: <%=IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none")%>'>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                        &nbsp;Notify Party I&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboNotify1" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="114" onchange="javascript:ValidateNotify();">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboNotify1.Visible And cboNotify1.Items.Count > 0 Then
                                                Response.Write("&nbsp;" & cboNotify1.SelectedItem.Text & "&nbsp;")
                                            ElseIf Not cboNotify1.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;Notify Party II&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboNotify2" runat="server" Height="22" Width="95%" CssClass="questext2"
                                            TabIndex="114" onchange="javascript:ValidateNotify();">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboNotify2.Visible And cboNotify2.Items.Count > 0 Then
                                                Response.Write("&nbsp;" & cboNotify2.SelectedItem.Text & "&nbsp;")
                                            ElseIf Not cboNotify2.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                                        &nbsp;Warehouse&nbsp;
                                    </td>
                                    <td class="BorderRight BorderBottom questext2">
                                        <asp:DropDownList ID="cboWareHause" runat="server" Height="22" Width="100%" CssClass="questext2"
                                            TabIndex="114">
                                        </asp:DropDownList>
                                        <%
                                            If Not cboWareHause.Visible And cboWareHause.Items.Count > 0 Then
                                                Response.Write("&nbsp;" & cboWareHause.SelectedItem.Text & "&nbsp;")
                                            ElseIf Not cboWareHause.Visible Then
                                                Response.Write("&nbsp;")
                                            End If
                                        %>
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                    </td>
                                    <td width="2%" nowrap class="BorderLeftSilver BorderRight BorderBottom questext2"
                                        valign="middle">
                                    </td>
                                    <td width="18%" nowrap class="BorderRightSilver BorderBottom">
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="10" class="FourPX BorderTopSilver">
                                        &nbsp;
                                    </td>
                                </tr>
                            </table>
                            <!--===============================================================================================-->
                            <!--===== PO Level Remarks ========================================================================-->
                            <%
                                If blnShowCommercialInfo = True Then
                                    DisplayRemarks()
                                End If
			    
                            %>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        <br />
        <%--Agent Calculation Commission Setup Start--%>
        <div class="accordion" id="myAccordion">
            <div class="accordion-item">
                <h2 class="accordion-header" id="headingOne">
                    <button type="button" class="accordion-button collapsed" data-bs-toggle="collapse"
                        data-bs-target="#collapseOne">
                        <b>Agent Details</b></button></h2>
                <div id="collapseOne" class="accordion-collapse collapse" data-bs-parent="#myAccordion">
                <div class="card-body">
            <div class="GridviewDiv">
                <asp:GridView runat="server" ID="gvDetails" AutoPostBack="true" ShowFooter="true"
                    AllowPaging="true" PageSize="10" AutoGenerateColumns="false" OnRowDataBound="OnRowDataBound"
                    ShowHeaderWhenEmpty="true" OnRowDeleting="gvDetails_RowDeleting">
                    <HeaderStyle CssClass="headerstyle" />
                    <Columns>
                        <asp:BoundField DataField="rowid" HeaderText="Row Id" ReadOnly="true" Visible="false" />
                        <asp:TemplateField HeaderText="Item">
                            <ItemTemplate>
                                <asp:DropDownList ID="ddlItem" Style="width: 250px; height: 30px" runat="server"
                                    Font-Size="X-Small" TabIndex="43">
                                </asp:DropDownList>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Liasion Agency">
                            <ItemTemplate>
                                <asp:DropDownList ID="ddlAgency" OnSelectedIndexChanged="ddlAgency_SelectedIndexChanged"
                                    AutoPostBack="true" Style="width: 250px; height: 30px" runat="server" Font-Size="X-Small"
                                    TabIndex="43">
                                </asp:DropDownList>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Agent Type">
                            <ItemTemplate>
                                <asp:DropDownList ID="ddlSaleCommissiontype" Style="width: 250px; height: 30px" runat="server"
                                    Font-Size="X-Small" TabIndex="43">
                                </asp:DropDownList>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Sales Commission">
                            <ItemTemplate>
                                <asp:TextBox ID="txtCommission" onkeypress="return onlyNumbers(this);" MaxLength="3"
                                    Width="250px" runat="server" Style="height: 30px; font-size: 10px;" class="form-control"></asp:TextBox>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Total Amount">
                            <ItemTemplate>
                                <asp:TextBox ID="txtAmount" onkeypress="return onlyNumbers(this);" MaxLength="3"
                                    placeholder="Total Amount..." Width="250px" runat="server" Style="height: 30px;
                                    font-size: 10px;" class="form-control"></asp:TextBox>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="&nbsp;">
                            <ItemTemplate>
                                <asp:Button ID="btnAdd" runat="server" Text="Add" AutoPostback="false" OnClick="btnAdd_Click" />
                                <%--<input id="Submit1" type="submit" value="Add" runat="server" onserverclick="btnAdd_Click" />--%>
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:CommandField ShowDeleteButton="true" />
                    </Columns>
                </asp:GridView>
                
                      <table>
  
  <tr>
    <td style="width:300px;">&nbsp;</td>
    <td style="width:250px;">&nbsp;</td>
    <td style="width:250px;">&nbsp;</td>
   <td style="width:200px;">&nbsp;</td>
   <td style="width:200px; font-size: 12px; margin-left: 55px;"><b>Total Amount</b></td>
    <td><asp:TextBox ID="txtTtotalAmount" onkeypress="return onlyNumbers(this);"  placeholder="Total Amount..."  MaxLength="3" Width="250px" runat="server" Style="height: 30px;font-size: 10px; margin-top: 5px; margin-right: 55px;" class="form-control"></asp:TextBox></td>
  </tr>
  
  
</table>


            </div>
        </div>
                </div>
            </div>
        </div>
        
        <%--Agent Calculation Commission Setup End--%>
        <!--===============================================================================================-->
        <br />
        <%  FrontObject.GetPageFooter("POENTRY", False, True, 5, 1, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")%>
        <input type="hidden" name="hdStatus" id="hdStatus" />
        <input type="hidden" id="hdUPCValid" name="hdUPCValid" value='' />
        <input type="hidden" name="hdColorValue" id="hdColorValue" value="<%=dtHdr.Rows(0).Item("ColorID") %>" />
        <input type="hidden" name="hdColorRemarks" id="hdColorRemarks" value="" />
        <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
        <input type='button' id='btnClaimSettle_OnSelected' name='btnClaimSettle_OnSelected'
            onclick='SelectClaimSettle_Add()' style='display: none' />
        <input type='hidden' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText'
            value='' />
        <input type='hidden' id='txtSelectClaimSettleID' name='txtSelectClaimSettleID' value='' />
        <input type='hidden' id='txtSelectClaimSettlePOID' name='txtSelectClaimSettlePOID'
            value='' />
        <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;
            height: 0px; visibility: hidden" type="Submit" />
        <!-- --------------aDDED BY nIRAJ----------------------------------------------------------->
        <input type='hidden' name='hdNewItemID' id='hdNewItemID' />
        <input type='hidden' name='hdNewItemDesc' id='hdNewItemDesc' />
        <input type='hidden' name='hdDuplicate' id='hdDuplicate' runat="server" />
        <asp:HiddenField ID="hdnModification" runat="server" />
        <asp:HiddenField ID="HdShippchanged" runat="server" />
        <input type='hidden' name='hdModificationDesc' id="hdModificationDesc" />
        <input type='hidden' name="hdModification" id="hdModification" />
        <input type='button' name='btnHelpSelected' id='btnHelpSelected' onclick='Item_HelpSelected()'
            style='width: 0px; height: 0px; visibility: hidden' />
        <!-- ------------------------------------------------------------------------->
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
        <cw1:C1Window ID="c1WinControl2" runat="server" StartPosition="Manual" AllowMove="True"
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
            <ContentTemplate>
                <div style='padding: 6px 4px 6px 4px; border: 1px solid #ccc; font-size: 11px; font-weight: bold;
                    background-color: #efefef; color: #555'>
                    Please Enter Reason for Change:</div>
                <div style='padding: 0px 2px 0px 2px; border: 1px solid #ccc; border-top: none;'>
                    <textarea style='width: 99%; outline: none; resize: none; border: none;' rows='5'
                        id='txtChangeReason' name='txtChangeReason'></textarea></div>
                <div style='padding: 6px; text-align: center; background-color: #efefef;'>
                    <input type='button' onclick='OnReasonAccept()' value='Ok' /></div>
            </ContentTemplate>
        </cw1:C1Window>
        <!-- -------------------------------------------------------------------------- -->
        <script type="text/javascript">
            function printDiv(divName) {
                var printContents = document.getElementById(divName).innerHTML;
                w = window.open();
                w.document.write(printContents);
                w.print();
                w.close();
            }
        </script>
    </div>
    </form>
</body>
</html>
