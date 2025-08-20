<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SetMultipleAgentCommission"
    CodeFile="SetMultipleAgentCommission.aspx.vb" %>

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
                        }
                        if (strAdv==1){AdvShowPOValuesInfo();}
                        else {ShowPOValuesInfo();}
                    
				}
                function isNumber(evt, obj)
                      {
                                   var charCode = (evt.which) ? evt.which : event.keyCode
                        var value = obj.value;
                        var dotcontains = value.indexOf(".") != -1;
                        if (dotcontains)
                            if (charCode == 46) return false;
                        if (charCode == 46) return true;
                        if (charCode > 31 && (charCode < 48 || charCode > 57))
                            return false;
                        return true;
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
//                    kks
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
        <%  FrontObject.GetPageHeader("SETMULTIPLEAGENTCOMMISSION", False, False, 5, 1, strPOTypeDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        <tr height='26'>
            <td align="left" colspan="5" valign="top" class="BorderLeft BorderBottom">
                &nbsp;
             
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
            <td nowrap colspan='3' align='right' class="BorderBottom BorderRight" style="display: flex;justify-content: end;">
                <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                    CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                    VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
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
   
    <br />
    <!--========Set Multiple Agent Commission With PO==================================================================================--->
                 <div style="border: #e2e2e2 1px solid; padding: 10px 0;">
             <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                   
            <div>
             <asp:Label ID="Label2" runat="server" Font-Size="12px"><b>Sale Commission Type</b></asp:Label>
            
                    <asp:DropDownList ID="cboSaleCommissionType" Style="width: 280px; height: 25px" runat="server" Font-Size="X-Small" TabIndex="43"> </asp:DropDownList>
            </div>
            
            </td>
                                             
               </tr>
            </table>
            </div>
   
             <div style=" padding-top: 10px; padding-left: 8px;">
                        <asp:GridView runat="server" ID="gvDetails" AutoPostBack="true" ShowFooter="true"
                            AllowPaging="true" PageSize="10" AutoGenerateColumns="false" OnRowDataBound="OnRowDataBound"
                            ShowHeaderWhenEmpty="true" OnRowDeleting="gvDetails_RowDeleting" BorderStyle="Solid" BorderColor="#e2e2e2" BorderWidth="1">
                            <HeaderStyle CssClass="headerstyle"/>
                            <Columns>
                                <asp:BoundField DataField="rowid" HeaderText="Row Id" ReadOnly="true" Visible="false" />
                                <asp:TemplateField HeaderText="Liasion Agency">
                                    <ItemTemplate>
                                        <asp:DropDownList ID="ddlAgency" Style="width: 380px; height: 25px" runat="server"
                                            Font-Size="X-Small" TabIndex="43">
                                        </asp:DropDownList>
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="Agent Type" Visible="false">
                                    <ItemTemplate>
                                        <asp:DropDownList ID="ddlSaleCommissiontype" Style="width: 380px; height: 25px" runat="server"
                                            Font-Size="X-Small" TabIndex="43">
                                        </asp:DropDownList>
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="Sales Commission" >
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtCommission" onkeypress="return isNumber(event,this);" MaxLength="5"
                                            placeholder="Commission..." Width="80px" runat="server" Style="height:24px;
                                            font-size: 10px;" class="form-control"></asp:TextBox>
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="&nbsp;">
                                    <ItemTemplate>
                                        <asp:Button ID="btnAdd" runat="server" Text="Add" AutoPostback="false" OnClick="btnAdd_Click" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:CommandField ShowDeleteButton="true" />
                            </Columns>
                        </asp:GridView>
                    </div> 
    
    </div>
  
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
    </form>
</body>
</html>
