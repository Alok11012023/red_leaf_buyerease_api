<%@ Page Language="VB" AutoEventWireup="false" CodeFile="POItemEntry.aspx.vb" Inherits="BuyerEaseBH.POItemEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat ="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">

    <div runat ="server" >

            <script type="text/javascript" language="javascript">
            var hdReason_ID = '';
            function OpenC1ReasonBox(){
                SetValueByID('txtChangeReason','','');
                jsC1Window_ShowWithOutUrl('c1WinControl2', '', 'Reason ...', 0, false, false, 400, 174,true);
                SetAttributeByID('txtChangeReason','','focus','');
            }

            function OpenReasonBox(Control, ReasonID, calledFrom){
                if (calledFrom == undefined)
                    calledFrom = 0;           
                hdReason_ID = ReasonID + '~' + GetValueByID(Control.id,(calledFrom == 1?'cbo':''));
                OpenC1ReasonBox();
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

            //Added by vinay For Divine================================
            function OpenModificationLog() {
            var Price=parseFloat(GetValueByID('hdPrice'));
            var LogApplicable=parseInt(GetValueByID('hdnModification'));
            if ((Price>0) && (LogApplicable==1)){
             var sParam = "HelpNo=70&IdField=hdModificationDesc&TextField=hdModification&BtnField=&TextAlso=T&FieldIndex=-1&optionID=301015109";
             OpenFormParamEx(jRootPath + '/PO/ModificationlogDtl.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes, left=200, width=370, height=170", 0);
         }
         }
            //-----------------------by vijay for GMax -------------------------------
            function SetItemPercValue()
            {
                var cbo1 = document.getElementById('CboPercentForItem');
                if (cbo1 == null ) return;
                var cbovalue=cbo1.options[cbo1.selectedIndex].value;
                //alert(cbovalue);
                var txt1=document.getElementById('txtItemPercForItem');
                if (txt1 == null ) return;                
                var displayType = true;
                           
                if(cbovalue == 2) { //Manual                
                    txt1.value=0;
                    txt1.readOnly = true ;                    
                    SetAttributeByID('trDist','','display','none');  
                    displayType = true;                   
                }
                else {  
                    txt1.readOnly = false ; 
                    SetAttributeByID('trDist','','display','');  
                    displayType = false;                                        
                                                         
                    if(cbovalue == 0){ //Percent                    
                        txt1.value=100;
                        txt1.readOnly = true ;                        
                    }                    
                }

                // ----- If single Color -----
                <% 
                    Dim blnShipToBreakup As Boolean
                    If Trim(strpRowID) <> "" And dtItemHdr.Rows(0).Item("Qty") > 0 And dtShipToQty.Rows.Count < 1 Then
                        blnShipToBreakup = False
                    Else
                        blnShipToBreakup = dtShipTo.Rows.Count > 1
                    End If

                    If Not blnShipToBreakup Then
                        If dtSetSizes.Rows.Count > 1 Then
                            For intRatio = 0 To dtSetSizes.Rows.Count - 1
                                strSzID=""                            
                                strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                                Response.Write(" SetAttributeByID('txtOrderQty" & strSzID & "','','readOnly', !displayType);" & vbNewLine)
                            Next
                            Response.Write(" SetAttributeByID('txtOrderQty','','readOnly', displayType);" & vbNewLine)
                        End If        
                    End If
                %>
                // ---------------------------

                if(document.Form1.txtShipToOrderQty != null)
                    if(document.Form1.txtShipToOrderQty.length == null)
                        document.Form1.txtShipToOrderQty.readOnly = displayType;
                    else                        
                        for(i=0;i<document.Form1.txtShipToOrderQty.length;i++)                                                            
                            document.Form1.txtShipToOrderQty[i].readOnly = displayType; 
            }

 

            //-----------------------by vijay for GMax -------------------------------

       //----------------added by Vivek 29-April-2015 for Montrose-------------------
            
            function changeValueofOrderQtynvalue()
            {
            var PPKQty = GetValueByID('txtppqty');
            var PPkprice = GetValueByID('txtppprice');
            var TPPKQty = GetValueByID('txttppack');
            
            //SetValueByID('txtOrderQty', '', TPPKQty);
            var ordrvalue = PPkprice * TPPKQty;
           
            SetValueByID('txtTotalAmt', '', ordrvalue);
            }

            // ---End------ by Vivek 29-April-2015 for Montrose


            //Alert for QA -  Added By Niraj 25-Apr-2015 - Client Source One
            function AlertQAwork()
            {
            var Smsg = "";
            var sdtype = ""
            var sQrID = GetValueByID('hdQrID') //QRID
            var sBuyerPoDate = GetValueByID('txtReciptDate') //ReceiptDate
            var sDelDate = GetValueByID('txtDelvTgtDt') //Delivery Date
            var spotype =  GetValueByID('hdpotype') // Potype
            sdtype ="D" //For Delivery Date Caption
            if (IsBlank(sDelDate)) {
             var sDelDate = GetValueByID('txtConfirmDelDt') //Confirm Delivery Date
             sdtype ="C" // For Confirm Delivery Date Caption
            }
            if (!IsBlank(sQrID) && !IsBlank(sBuyerPoDate) && !IsBlank(sDelDate)) {
                       Smsg = POItemEntry.ValidateQr(sQrID, sBuyerPoDate, sDelDate, sdtype, spotype).value;
            if(!IsBlank(Smsg)) {
                  alert(Smsg);
            }
         }
            else {
            }
         }

            //For set Amount type in hidden field added by Niraj 22-Aprl-2015 onchnage cbo
            function SetAmountType(cboId, HdID) {
                 SetComboBoxByID(cboId, HdID, '')
                 }

        //======== Logistic Details =================================================
        function jsRefreshLogisticDetails(sSRID)
        {
            if(IsBlank(sSRID)) return;
            var arr, strVal, iVal;
                    
            // Get Logistic Details From SR
    	    strVal = POItemEntry.GetLogisticDetailsFromSR(sSRID).value;
            if(strVal == null || IsBlank(strVal)) return;

            // Set Sales Order Ref
            arr = strVal.split('|');
            if(arr.length < 53) return;

            iVal = (getNumeric(arr[0]) > 0 ? 1 : 0);
            SetRadioLabel(document.Form1.rdOPWt[iVal], document.Form1.hdWeightUnit);

            iVal = (getNumeric(arr[22]) > 0 ? 1 : 0);
            SetDimnRadio(document.Form1.rdOPDimn[iVal]);

            // --- Item Details ----------------------------------            
            if(arr.length > 1) SetValueByID('txtIDescr', '', allTrim(arr[1]));
            if(arr.length > 3) SetValueByID('txtIDimn0', '', getNumeric(arr[3]));
            if(arr.length > 4) SetValueByID('txtIDimn1', '', getNumeric(arr[4]));
            if(arr.length > 5) SetValueByID('txtIDimn2', '', getNumeric(arr[5]));
            if(arr.length > 6) SetValueByID('txtItemBarCode', '', allTrim(arr[6]));
            if(arr.length > 7) SetValueByID('txtItemBarCodeValue', '', allTrim(arr[7]));
            if(arr.length > 8) SetValueByID('txtWeight', '', getNumeric(arr[8]));
            if(arr.length > 9) SetValueByID('txtCBM', '', getNumeric(arr[9]));            

            // --- Inner Details ----------------------------------            
            if(arr.length > 11) SetValueByID('txtIPDescr', '', allTrim(arr[11]));
            if(arr.length > 13) SetValueByID('txtIPDimn0', '', getNumeric(arr[13]));
            if(arr.length > 14) SetValueByID('txtIPDimn1', '', getNumeric(arr[14]));
            if(arr.length > 15) SetValueByID('txtIPDimn2', '', getNumeric(arr[15]));
            if(arr.length > 16) SetValueByID('txtInnerBarCode', '', allTrim(arr[16]));
            if(arr.length > 17) SetValueByID('txtInnerBarCodeValue', '', allTrim(arr[17]));
            if(arr.length > 18) SetValueByID('txtIWt', '', getNumeric(arr[18]));
            if(arr.length > 19) SetValueByID('txtICBM', '', getNumeric(arr[19]));
            if(arr.length > 20) SetValueByID('txtIQty', '', getNumeric(arr[20]));

            // --- Master Details ----------------------------------            
            if(arr.length > 21) SetValueByID('cboMPType', '', allTrim(arr[21]));
            if(arr.length > 23) SetValueByID('txtOPDimn0', '', getNumeric(arr[23]));
            if(arr.length > 24) SetValueByID('txtOPDimn1', '', getNumeric(arr[24]));
            if(arr.length > 25) SetValueByID('txtOPDimn2', '', getNumeric(arr[25]));
            if(arr.length > 26) SetValueByID('txtBarCode', '', allTrim(arr[26]));
            if(arr.length > 27) SetValueByID('txtBarCodeValue', '', allTrim(arr[27]));
            if(arr.length > 28) SetValueByID('txtOWt', '', getNumeric(arr[28]));
            if(arr.length > 29) SetValueByID('txtOCBM', '', getNumeric(arr[29]));
            if(arr.length > 30) SetValueByID('txtOQty', '', getNumeric(arr[30]));

            // --- Pallet Details ----------------------------------
            if(arr.length > 31) SetValueByID('txtPalletDescr', '', allTrim(arr[31]));
            if(arr.length > 33) SetValueByID('txtPalletDimn0', '', getNumeric(arr[33]));
            if(arr.length > 34) SetValueByID('txtPalletDimn1', '', getNumeric(arr[34]));
            if(arr.length > 35) SetValueByID('txtPalletDimn2', '', getNumeric(arr[35]));
            if(arr.length > 36) SetValueByID('txtPalletBarCode', '', allTrim(arr[36]));
            if(arr.length > 37) SetValueByID('txtPalletBarCodeValue', '', allTrim(arr[37]));
            if(arr.length > 38) SetValueByID('txtPalletWt', '', getNumeric(arr[38]));
            if(arr.length > 39) SetValueByID('txtPalletCBM', '', getNumeric(arr[39]));
            if(arr.length > 40) SetValueByID('txtPalletQty', '', getNumeric(arr[40]));

            // --- Inner Pack & Master Pack Margins ----------------
            if(arr.length > 42) SetValueByID('txtIPMargin0', '', getNumeric(arr[42]));
            if(arr.length > 43) SetValueByID('txtIPMargin1', '', getNumeric(arr[43]));
            if(arr.length > 44) SetValueByID('txtIPMargin2', '', getNumeric(arr[44]));

            if(arr.length > 46) SetValueByID('txtIPNo0', '', getNumeric(arr[46]));
            if(arr.length > 47) SetValueByID('txtIPNo1', '', getNumeric(arr[47]));
            if(arr.length > 48) SetValueByID('txtIPNo2', '', getNumeric(arr[48]));

            if(arr.length > 50) SetValueByID('txtOPMargin0', '', getNumeric(arr[50]));
            if(arr.length > 51) SetValueByID('txtOPMargin1', '', getNumeric(arr[51]));
            if(arr.length > 52) SetValueByID('txtOPMargin2', '', getNumeric(arr[52]));

		    // SetRadioLabel(objRd);
            CopyFieldValue(document.Form1.txtItemBarCode, document.Form1.txtBarCodeCaption)
		    CopyFieldValue(document.Form1.txtItemBarCodeValue, document.Form1.txtUPC)

            CalcItemCBM()
		    CalcInnerPackCBM();
		    CalcMasterPackCBM();
		    CalcPalletCBM();
        }
        //===========================================================================
        function SetHotStatus(jVal)
        {
            SetRadioLabel(document.Form1.rdHotStatus[jVal],document.Form1.hdHotStatus);
            document.all.imgHotStatus.src = GetPOItemVisibility(getNumeric(document.Form1.hdHotStatus.value), <%=Val(CommonFxn.GetValidationValue(10))%>);
        }
        //======== Sales Order Reference ============================================
        function SetSalesOrderCheckBox()
            {
                var str='';
                if(document.Form1.chkSOItemDtl == null) return;
                if(document.Form1.chkSOItemDtl.disabled) return;

                document.Form1.chkSOItemDtl.style.visibility = '';
                
                if(document.Form1.chkSOItemDtl.checked)
                        {

                            str = "&nbsp;<a href='javascript:CallSalesOrder()' class='AncHomePage'>";
                            str += ( !IsBlank(document.Form1.hdSOBuyerPONo.value) ? allTrim(document.Form1.hdSOBuyerPONo.value) : allTrim(document.Form1.hdSOID2.value) );
                            if(!IsBlank(document.Form1.hdSODeliveryDate.value))
                                {
                                    str +=  ' Deliver by: ' + allTrim(document.Form1.hdSODeliveryDate.value);
                                }
                                else
                                    {
                                        if(!IsBlank(document.Form1.hdSOReciptDate.value))
                                            str += ' Received on: ' + allTrim(document.Form1.hdSOReciptDate.value);
                                    }
                            str += "</a>";
                        }
                    else
                        {
                            str = '&nbsp;NONE&nbsp;';
                        }
                document.all.divSOItemDtl.innerHTML = str;
            }

        function AddSalesOrder2PO()
		    {
			    window.open('POSOHelp.aspx?OptionID=<%=strOptionID%>&POID=<%=Trim(strHdrID)%>&POItemHdrID=<%=Trim(strpRowID)%>');
		    }
        function CallSalesOrderDtlForm()
            {
                    if(IsBlank(document.Form1.hdAddSOItem.value)) return;
                    var arr, strVal = document.Form1.hdAddSOItem.value;
                    document.Form1.hdAddSOItem.value = '';
                    
                    arr = strVal.split('~');
                    if(IsBlank(arr[0])) return;
                    
                    // Get Sales Order Ref
    		        strVal = POItemEntry.GetSalesOrderRef(arr[0]).value;
                    if(IsBlank(strVal)) return;

                    // Set Sales Order Ref
                    arr = strVal.split('~');
                    if(arr.length < 7) return;
                    document.Form1.hdSOItemDtlID.value = arr[0];
                    document.Form1.hdSOItemHdrID.value = arr[1];
                    document.Form1.hdSOID.value = arr[2];
                    document.Form1.hdSOID2.value = arr[3];
                    document.Form1.hdSOBuyerPONo.value = arr[4];
                    document.Form1.hdSOReciptDate.value = arr[5];
                    document.Form1.hdSODeliveryDate.value = arr[6];

                    // Show Sales Order Ref
                    document.Form1.chkSOItemDtl.style.visibility = '';
                    document.Form1.chkSOItemDtl.checked = true;
                    SetSalesOrderCheckBox();
            }

        //======== Loadability ======================================================
    function OnLoadabilityItemQtyChange()
        {
            document.Form1.txtItQtyContainer.value = getInteger(document.Form1.txtItQtyContainer.value);

            CalcLoadability(document.Form1.txtIQty, document.Form1.txtIPQtyContainer);
            CalcLoadability(document.Form1.txtOQty, document.Form1.txtOPQtyContainer);
            CalcLoadability(document.Form1.txtPalletQty, document.Form1.txtPalletQtyContainer);
        }
    function CalcLoadability(objQty, objConQty)
        {
            objQty.value = getInteger(objQty.value);
            if(objConQty != null) objConQty.value = ( (getInteger(objQty.value)>0) ? getInteger(document.Form1.txtItQtyContainer.value) / getInteger(objQty.value) : 0);
        }
    // ===========================================================================

    // ========================= Item / Qty Functions ============================
        function CalAmount()
    	    {
    	        <% If Trim(dtSetSizes.Rows(0).Item("SizeID")) <> "" Then Response.Write("return;" & vbNewLine) %>
		        document.Form1.txtOrderQty.value = getNumeric(document.Form1.txtOrderQty.value);
                document.Form1.txtOrderQtyHdr.value = getNumeric(document.Form1.txtOrderQty.value);
		        document.Form1.txtPrice.value = getNumeric(document.Form1.txtPrice.value);
    	        document.Form1.txtAmount.value = roundfloat(getNumeric(document.Form1.txtOrderQty.value) * getNumeric(document.Form1.txtPrice.value), 2);
    	    }

        function CalPurAmount()
    	    {
    	        <% If Val(strPOTypeID) <> 41 Or Trim(dtSetSizes.Rows(0).Item("SizeID")) <> "" Then Response.Write("return;" & vbNewLine) %>
    	        if(document.Form1.txtPurPrice == null || document.Form1.txtPurAmount == null) return;
		        document.Form1.txtPurPrice.value = getNumeric(document.Form1.txtPurPrice.value);
		        document.Form1.txtPurAmount.value = roundfloat(getNumeric(document.Form1.txtOrderQty.value) * getNumeric(document.Form1.txtPurPrice.value), 2);
    	    }
             function CalCommissionAmount()
    	    {
//    	        <% If Val(strPOTypeID) <> 41 Or Trim(dtSetSizes.Rows(0).Item("SizeID")) <> "" Then Response.Write("return;" & vbNewLine) %>
    	        if(document.Form1.txtPurPrice == null || document.Form1.txtPurAmount == null || document.Form1.txtAmount == null || document.Form1.txtCommissionAgentPage == null) return;
		        document.Form1.txtPurPrice.value = getNumeric(document.Form1.txtPurPrice.value);
		        document.Form1.txtCommissionAgentPage.value = roundfloat(getNumeric(document.Form1.txtAmount.value) - getNumeric(document.Form1.txtPurAmount.value), 2);
//                SetAmountType('cboAgentCommType','hdAgentCommType');
                SetValueByID('cboAgentCommType', 'cboidx', 1);
                SetValueByID('hdAgentCommType', '', 1);

    	    }
	    function CalcSetOrderQty()
		    {
                var i, jSetOrderQty=0;
		        jSetOrderQty = getNumeric(document.Form1.txtOrderQty.value);
                document.Form1.txtOrderQtyHdr.value = jSetOrderQty;
                CalAmount();
                CalPurAmount();
                CalCommissionAmount();

                if(document.Form1.txtItemQty == null) return;

                if(document.Form1.txtItemQty.length == null)
                        document.Form1.txtItemOrderQty.value = getNumeric(document.Form1.txtItemQty.value) * jSetOrderQty;
                    else
                        {
                            for(i=0;i<document.Form1.txtItemQty.length;i++)
                                    document.Form1.txtItemOrderQty[i].value = getNumeric(document.Form1.txtItemQty[i].value) * jSetOrderQty;
                        }
		    }

	    function CalcShipToOrderQty()
		    {
                var i, jSetOrderQty=0;
                
                if(document.Form1.txtShipToOrderQty == null) return;
                if(document.Form1.txtShipToOrderQty.length == null) {
                            document.Form1.txtShipToOrderQty.value = getNumeric(document.Form1.txtShipToOrderQty.value);
                            jSetOrderQty += getNumeric(document.Form1.txtShipToOrderQty.value);
                        }
                    else
                        {
                            for(i=0;i<document.Form1.txtShipToOrderQty.length;i++) {
                                    document.Form1.txtShipToOrderQty[i].value = getNumeric(document.Form1.txtShipToOrderQty[i].value);
                                    jSetOrderQty += getNumeric(document.Form1.txtShipToOrderQty[i].value);
                                }
                        }
		        document.Form1.txtOrderQty.value = jSetOrderQty;
                CalcSetOrderQty();
		    }

//Added By Deepak 27July2015---Start
  function CalcShipToOrderQty_ColorWiseStyle()
		    {
                var i, jSetOrderQty=0;
                
                if(document.Form1.txtShipToOrderQty == null) return;
                if(document.Form1.txtShipToOrderQty.length == null) {
                            document.Form1.txtShipToOrderQty.value = getNumeric(document.Form1.txtShipToOrderQty.value);
                            jSetOrderQty += getNumeric(document.Form1.txtShipToOrderQty.value);
                        }
                    else
                        {
                            for(i=0;i<document.Form1.txtShipToOrderQty.length;i++) {
                                    document.Form1.txtShipToOrderQty[i].value = getNumeric(document.Form1.txtShipToOrderQty[i].value);
                                    jSetOrderQty += getNumeric(document.Form1.txtShipToOrderQty[i].value);
                                    <%If bln_Divine_ItemDistribution Then %>
                                        CalculateSize_PortWiseStyle(i,getNumeric(document.Form1.txtShipToOrderQty[i].value));
                                    <% Else %>
                                        CalculateSize_ColorWiseStyle(i,getNumeric(document.Form1.txtShipToOrderQty[i].value));                                            
                                    <%End If %>
                                }
                        }
		        document.Form1.txtOrderQty.value = jSetOrderQty;
                CalcSetOrderQty();
		    }


function CalculateSize_ColorWiseStyle(iRow,TQty)
{
var Value_Distrubation=0,Color_TotalShipToQty=0,intDstr=0,Color_CalQty=0; 
 var cboDistribution = document.getElementById('CboPercentForItem');
if (cboDistribution == null ) return;
var cbovalue=cboDistribution.options[cboDistribution.selectedIndex].value;
 var txtDistr=getNumeric(GetValueByID('txtItemPercForItem'));
if (cbovalue==1)
            {
            <%
             

              For intRatio = 0 To dtSetSizes.Rows.Count - 1
              strSzID=""
              If dtSetSizes.Rows.Count > 1 Then
              strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
              End If

               strFld = "document.Form1.txtDistr" & strSzID & ""
               strSzID2= "document.Form1.txtShipToOrderQty" & strSzID & ""
               Response.Write("Value_Distrubation = getNumeric(" & strFld & ".value);" & vbNewLine)

               Response.Write(" if (getNumeric(Value_Distrubation)==0)  { document.Form1.txtOrderQty" & strSzID &".value=0; }" & vbNewLine)

               Response.Write("intDstr=intDstr+Value_Distrubation;" & vbNewLine)
               
               Response.Write(" if (intDstr>txtDistr)  {alert('Total Ditribution can not be greater than 100% !!'); " & strFld & ".value=0; return;}" & vbNewLine)
               Response.Write("Color_TotalShipToQty=(getNumeric(TQty)*getNumeric(Value_Distrubation)/getNumeric(txtDistr));" & vbNewLine)
               Response.Write("" & strSzID2 &"[iRow].value=Math.round(Color_TotalShipToQty); " & vbNewLine)

               Response.Write(" var TSizeWiseQty=0; " & vbNewLine)
               Response.Write(" for(var ii=0;ii<document.Form1.txtShipToOrderQty"& strSzID &".length;ii++) { " & vbNewLine)
               Response.Write(" document.Form1.txtShipToOrderQty"& strSzID &"[ii].value = getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
               Response.Write(" TSizeWiseQty += getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
               Response.Write(" } " & vbNewLine)
               Response.Write("document.Form1.txtOrderQty" & strSzID &".value=Math.round(TSizeWiseQty); " & vbNewLine)

              Next
          
            %>
            }
            else if(cbovalue==0)
            {
            <%
           

             For intRatio = 0 To dtSetSizes.Rows.Count - 1
             strSzID=""
             If dtSetSizes.Rows.Count > 1 Then
             strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
             End If
               strFld = "document.Form1.txtDistr" & strSzID & ""
               strSzID2= "document.Form1.txtShipToOrderQty" & strSzID & ""
               Response.Write("Value_Distrubation = getNumeric(" & strFld & ".value);" & vbNewLine)
               
               Response.Write(" if (getNumeric(Value_Distrubation)==0)  { document.Form1.txtOrderQty" & strSzID &".value=0; }" & vbNewLine)

               Response.Write("intDstr=intDstr+Value_Distrubation;" & vbNewLine)
               Response.Write(" if (intDstr>100) {alert('Total Ditribution can not be greater than 100% !!'); " & strFld & ".value=0; return;}" & vbNewLine)
               
               Response.Write("Color_TotalShipToQty=(getNumeric(Value_Distrubation)*getNumeric(TQty)/100);" & vbNewLine)
               Response.Write("" & strSzID2 &"[iRow].value=Math.round(Color_TotalShipToQty); " & vbNewLine)

               Response.Write(" var TSizeWiseQty=0; " & vbNewLine)
               Response.Write(" for(var ii=0;ii<document.Form1.txtShipToOrderQty"& strSzID &".length;ii++) { " & vbNewLine)
               Response.Write(" document.Form1.txtShipToOrderQty"& strSzID &"[ii].value = getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
               Response.Write(" TSizeWiseQty += getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
               Response.Write(" } " & vbNewLine)
               Response.Write("document.Form1.txtOrderQty" & strSzID &".value=Math.round(TSizeWiseQty); " & vbNewLine)
             
             Next

        
            %>
           
            }
}

//Added by Mohit on 02 Nov.2015 for Divine
function CalculateSize_PortWiseStyle(iRow,TQty)
{
    var Value_Distrubation=0, Port_TotalShipToQty=0, intDstr=0; 

            <%
            '----- Compute total Item Distribution Value -----------------------
             For intRatio = 0 To dtSetSizes.Rows.Count - 1
                strSzID=""
                If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                strSzID2= "document.Form1.txtShipToOrderQty" & strSzID & ""
                Response.Write("Value_Distrubation = getNumeric(" & strFld & ".value);" & vbNewLine)               
                Response.Write(" if (getNumeric(Value_Distrubation)==0)  { document.Form1.txtOrderQty" & strSzID &".value=0; }" & vbNewLine)
                Response.Write("intDstr=intDstr+Value_Distrubation;" & vbNewLine)
             Next
            ' ------------------------------------------------------------------

             For intRatio = 0 To dtSetSizes.Rows.Count - 1
                strSzID=""
                If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                strSzID2= "document.Form1.txtShipToOrderQty" & strSzID & ""
                Response.Write("Value_Distrubation = getNumeric(" & strFld & ".value);" & vbNewLine)               
                Response.Write(" if (getNumeric(Value_Distrubation)==0)  { document.Form1.txtOrderQty" & strSzID &".value=0; }" & vbNewLine)
                Response.Write("Port_TotalShipToQty=(getNumeric(Value_Distrubation)*getNumeric(TQty)/intDstr);" & vbNewLine)
                Response.Write("" & strSzID2 &"[iRow].value=Math.round(Port_TotalShipToQty); " & vbNewLine)
                
                Response.Write(" var TSizeWiseQty=0; " & vbNewLine)
                Response.Write(" for(var ii=0;ii<document.Form1.txtShipToOrderQty"& strSzID &".length;ii++) { " & vbNewLine)
                Response.Write(" document.Form1.txtShipToOrderQty"& strSzID &"[ii].value = getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
                Response.Write(" TSizeWiseQty += getNumeric(document.Form1.txtShipToOrderQty"& strSzID &"[ii].value);" & vbNewLine)
                Response.Write(" } " & vbNewLine)
                Response.Write("document.Form1.txtOrderQty" & strSzID &".value=Math.round(TSizeWiseQty); " & vbNewLine)             
             Next        
            %>           
}

function CalculateMultiColor(iType)
{
 var cboDistribution = document.getElementById('CboPercentForItem');
 if (cboDistribution == null ) return;
 var txtDistr=GetValueByID('txtItemPercForItem');
 if (txtDistr=='' || parseInt(txtDistr)<=0) {alert('Please Enter Item Distribution Value!!'); return;}

  CalcShipToOrderQty_ColorWiseStyle();
}
function ChangeTotalDistribution(iMulti)
{
 var Tx1=0,Tx2=0;
 var cboDistribution = document.getElementById('CboPercentForItem');
 if (cboDistribution == null ) return;
 var txtDistr=getNumeric(GetValueByID('txtItemPercForItem'));
 if (txtDistr=='' || parseInt(txtDistr)<=0) {alert('Please Enter Item Distribution Value!!'); return;}
  <%
 
   For intRatio = 0 To dtSetSizes.Rows.Count - 1
    strID_Color3=""
             If dtSetSizes.Rows.Count > 1 Then
             strID_Color3 = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
             End If
             strID_Color4 = "document.Form1.txtDistr" & strID_Color3 & ""
             Response.Write("Tx1 = getNumeric(" & strID_Color4 & ".value);" & vbNewLine)
             Response.Write("if( Tx1<txtDistr ) {"  & vbNewLine)
             Response.Write(" txtDistr=getNumeric(txtDistr)-getNumeric(Tx1); "  & vbNewLine)
             Response.Write(" } "  & vbNewLine)
             Response.Write(" else "  & vbNewLine)
             Response.Write(" { "  & vbNewLine)
             Response.Write(" if(txtDistr>0) { Tx2=txtDistr; }else{ Tx2=0; } "  & vbNewLine)
             Response.Write("" & strID_Color4 &".value=Math.round(getNumeric(Tx2)); " & vbNewLine)
             Response.Write(" } "  & vbNewLine)
    Next

  %>
  if(iMulti>0)
  {
  CalculateMultiColor(1);
  }
  else
  {
  calOrderQty();
  }
}
//Added By Deepak 27July2015---End Response.Write("alert('"& strSzID &"');") 


 //Added by Vinay Rai ====================================================
      function calOrderQty()
         {
         var jDstrValue,jOrderQty;
         var TotalPrice,TotalPurPrice;
         var intDstr=0;
          var cboDistribution = document.getElementById('CboPercentForItem');
           if (cboDistribution == null ) return;
          var cbovalue=cboDistribution.options[cboDistribution.selectedIndex].value;
          if (cbovalue=='') {alert('Please Select Item Distribution !!'); return;}
          var txtDistr=GetValueByID('txtItemPercForItem');
          if (txtDistr=='' || (cbovalue != 2 && parseInt(txtDistr)<=0)) {alert('Please Enter Item Distribution Value!!'); return;}
          var txtOrderQty=GetValueByID('txtOrderQty');
          if (txtOrderQty=='' || parseInt(txtOrderQty)<=0) {alert('Order Qty Can not less or equal to Zero !!'); return;}
          if (cbovalue==1)
            {
            
           <%
           
            For intRatio = 0 To dtSetSizes.Rows.Count - 1
            strSzID=""
            If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                StrQtyID="document.Form1.txtOrderQty" & strSzID & ""
                
                Response.Write("if(" & strFld & " != null) { " & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("jDstrValue = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("}" & vbNewLine)
                Response.Write("intDstr=intDstr+jDstrValue;" & vbNewLine)
                Response.Write(" if (intDstr>txtDistr) {alert('Total Ditribution can not be greater !!'); " & strFld & ".value=0; return;}" & vbNewLine)
                Response.Write("jOrderQty=(getNumeric(jDstrValue)*getNumeric(txtOrderQty)/getNumeric(txtDistr));" & vbNewLine)
                Response.Write("" & StrQtyID &".value=Math.round(jOrderQty); " & vbNewLine)
            Next
          
            %>
            }
         else if(cbovalue==0)
            { 
              <%
           

            For intRatio = 0 To dtSetSizes.Rows.Count - 1
            strSzID=""
            If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                StrQtyID="document.Form1.txtOrderQty" & strSzID & ""
                Response.Write("if(" & strFld & " != null) { " & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("jDstrValue = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("}" & vbNewLine)
                Response.Write("intDstr=intDstr+jDstrValue;" & vbNewLine)
                Response.Write(" if (intDstr>100) {alert('Total Ditribution can not be greater than 100% !!'); " & strFld & ".value=0; return;}" & vbNewLine)
                Response.Write("if (jDstrValue === undefined){jDstrValue=1;" & vbNewLine)
                Response.Write("" & StrQtyID &".value=Math.round(getNumeric(txtOrderQty)); }" & vbNewLine)
                Response.Write("else {jOrderQty=(getNumeric(jDstrValue)*getNumeric(txtOrderQty)/100);" & vbNewLine)
                Response.Write("" & StrQtyID &".value=Math.round(jOrderQty); }" & vbNewLine)
              
            Next
       
            %>
            }
            TotalPrice=(txtOrderQty*GetValueByID('txtPrice'));
            TotalPurPrice=(txtOrderQty*GetValueByID('txtPurPrice'));
            SetValueByID('txtAmount','',TotalPrice);
            SetValueByID('txtPurAmount','',TotalPurPrice);
         }

        function calOrderQty1()
         {
            var jDstrValue,jOrderQty, intDstr=0;          

            var txtOrderQty=GetValueByID('txtOrderQty');
            if (txtOrderQty=='' || parseInt(txtOrderQty)<=0) {alert('Order Qty Can not less or equal to Zero !!'); return;}
            
            <%
           
            For intRatio = 0 To dtSetSizes.Rows.Count - 1
            strSzID=""
            If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                StrQtyID="document.Form1.txtOrderQty" & strSzID & ""
                
                Response.Write("if(" & strFld & " != null) { " & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("jDstrValue = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("}" & vbNewLine)
                Response.Write("intDstr=intDstr+jDstrValue;" & vbNewLine)
            Next
            %>
                        
            if (intDstr < 1 ) 
            {
                //alert('Total Item Distribution value can not less or equal to Zero !!'); 
                return;
            }

            <%
           For intRatio = 0 To dtSetSizes.Rows.Count - 1
            strSzID=""
            If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                End If
                strFld = "document.Form1.txtDistr" & strSzID & ""
                StrQtyID="document.Form1.txtOrderQty" & strSzID & ""
                
                Response.Write("if(" & strFld & " != null) { " & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("jDstrValue = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("}" & vbNewLine)
                Response.Write("jOrderQty=(getNumeric(jDstrValue)*getNumeric(txtOrderQty)/intDstr);" & vbNewLine)
                Response.Write("" & StrQtyID &".value=Math.round(jOrderQty); " & vbNewLine)
            Next
            %>         

         }
  //=======================================================================


	    function CalcSizeOrderQty()
		    {
		        var jQty, jPrice, jPurPrice, jOrdQty = 0, jOrdVal = 0, jPOrdVal = 0;
               
		        <% 
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                '------Ashish Junior Not to make txtBox array if only Single size is there'
                strSzID = ""
                If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                End If
                '-----End Code-------------------------------------------------------
                ' If Trim(strSzID) <> "" Then
                strFld = "document.Form1.txtOrderQty" & strSzID & ""
                Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("jQty = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("}" & vbNewLine)

                strFld = "document.Form1.txtPrice" & strSzID & ""
                Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("if(getNumeric(" & strFld & ".value) == getNumeric(document.Form1.hdPrice.value) || getNumeric(" & strFld & ".value) <= 0)" & vbNewLine)
                Response.Write("" & strFld & ".value = document.Form1.txtPrice.value;" & vbNewLine)
                Response.Write("jPrice = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("} " & vbNewLine)

                If blnGMaxModification Then
                 Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                 Response.Write("" & strFld & ".value = document.Form1.txtPrice.value; " & vbNewLine)
                 Response.Write("} " & vbNewLine)
                End If

                If Val(strPOTypeID) = 41 or blnVendorPrice  Then
                    strFld = "document.Form1.txtPurPrice" & strSzID & ""
                    Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                    Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                    Response.Write("if(getNumeric(" & strFld & ".value) == getNumeric(document.Form1.hdPurPrice.value) || getNumeric(" & strFld & ".value) <= 0)" & vbNewLine)
                    Response.Write("" & strFld & ".value = document.Form1.txtPurPrice.value;" & vbNewLine)
                    Response.Write("jPurPrice = getNumeric(" & strFld & ".value);" & vbNewLine)
                    Response.Write("}" & vbNewLine)

                 If blnGMaxModification Then
                  Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                 Response.Write("" & strFld & ".value = document.Form1.txtPurPrice.value;" & vbNewLine)
                  Response.Write("} " & vbNewLine)
                 End If
                
                End If
                Response.Write("jOrdQty += jQty;" & vbNewLine)
                Response.Write("jOrdVal += (jQty * jPrice);" & vbNewLine)
                Response.Write("jPOrdVal += (jQty * jPurPrice);" & vbNewLine)
                ' End If
            Next
		        %>
                
                document.Form1.txtOrderQty.value = jOrdQty;
    	        document.Form1.txtOrderQtyHdr.value = jOrdQty;
    	        document.Form1.txtAmount.value = roundfloat(jOrdVal, 2);
    	        if(document.Form1.txtPurAmount != null)
    	            document.Form1.txtPurAmount.value = roundfloat(jPOrdVal, 2);
                CalcSetOrderQty();
                CalcSizeOriginalPrice();
		    }

            function CalcSizeOriginalPrice()
		    {
		        var jQty, jPrice, jOriginalPrice;
               
		        <% 
              For intSzCol = 0 To dtSetSizes.Rows.Count - 1
               
                strSzID = ""
                strFld=""
                 strFld = "document.Form1.txtOriginalPrice"
                Response.Write("if(" & strFld & " != null) {" & vbNewLine)              
                Response.Write("if(getNumeric(" & strFld & ".value) <= 0)" & vbNewLine)
                Response.Write("" & strFld & ".value = document.Form1.txtPrice.value;" & vbNewLine)               
                Response.Write("} " & vbNewLine)

                If dtSetSizes.Rows.Count > 1 Then
                    strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                End If               

                strFld = "document.Form1.txtOriginalPrice" & strSzID & ""
                Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                Response.Write("" & strFld & ".value = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("if(getNumeric(" & strFld & ".value) == getNumeric(document.Form1.hdOriginalPrice.value) || getNumeric(" & strFld & ".value) <= 0)" & vbNewLine)
                Response.Write("" & strFld & ".value = document.Form1.txtOriginalPrice.value;" & vbNewLine)
                Response.Write("jPrice = getNumeric(" & strFld & ".value);" & vbNewLine)
                Response.Write("} " & vbNewLine)              
              
            Next
		        %>               
               
		    }

	    function CalcShipToSizeOrderQty(jIdx, jSzID)
		    {
		        var i, objQty, objTQty, jOrdQty=0;
		        
		        objQty = eval('document.Form1.txtShipToOrderQty'+jSzID);
		        objTQty = eval('document.Form1.txtOrderQty'+jSzID);
		        if(objQty == null || objQty[jIdx] == null) return;
		        for(i=0;i<objQty.length;i++) {
		                objQty[i].value = getNumeric(objQty[i].value);
		                jOrdQty += getNumeric(objQty[i].value);
		            }
		        if(objTQty != null) objTQty.value = jOrdQty;
                jOrdQty = 0;
		        <%
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                    ' Ashish(IF only  single size then no need for the array)
                    if dtSetSizes.Rows.Count  > 1 then
                        strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                    end if
                        If Trim(strSzID) <> "" Then
                            strFld = "document.Form1.txtShipToOrderQty" & strSzID & ""
                            Response.Write("if(" & strFld & " != null && " & strFld & "[jIdx] != null) {" & vbNewLine)
                                Response.Write("" & strFld & "[jIdx].value = getNumeric(" & strFld & "[jIdx].value);" & vbNewLine)
                                Response.Write("jOrdQty += getNumeric(" & strFld & "[jIdx].value);" & vbNewLine)
                            Response.Write("}" & vbNewLine)
                        End If
                    Next
		        %>
                document.Form1.txtShipToOrderQty[jIdx].value = jOrdQty;
                CalcSizeOrderQty();
		    }

	    function CalcOrderQty(jIndex)
		    {
		        var jSetOrderQty=0, jItemOrderQty=0, jItemPerSet=0,jItemQCedQty=0;

		        jSetOrderQty = getNumeric(document.Form1.txtOrderQty.value);

		        if(jSetOrderQty <=0 ) 
		            {
		                document.Form1.txtOrderQty.value = 1;
                        document.Form1.txtOrderQtyHdr.value = jSetOrderQty;
		                jSetOrderQty = 1;
		            }
                document.Form1.txtOrderQtyHdr.value = jSetOrderQty;
		        
		        if(document.Form1.txtItemQty == null) return;
		        
		        if(document.Form1.txtItemQty.length == null)
		            {
		                document.Form1.txtItemQty.value = getNumeric(document.Form1.txtItemQty.value);
		                jItemPerSet = getNumeric(document.Form1.txtItemQty.value);
		                jItemQCedQty = getNumeric(document.Form1.hdItemQCQty.value);
		                jItemOrderQty = jItemPerSet * jSetOrderQty;
		               
		                if( jItemOrderQty < jItemQCedQty )
		                        {
		                            alert(jItemQCedQty + ' unit(s) has already being inspected / released\n\nCannot reduce the quantity lesser than that');
                                    document.Form1.txtItemQty.value = getNumeric(document.Form1.txtItemOrderQty.value) / jSetOrderQty;
		                        }
		                    else
		                        {
                                    document.Form1.txtItemOrderQty.value = jItemOrderQty;
                                }
		            }
		        else
		            {
		                document.Form1.txtItemQty[jIndex-1].value = getNumeric(document.Form1.txtItemQty[jIndex-1].value);
		                jItemPerSet = getNumeric(document.Form1.txtItemQty[jIndex-1].value);
		                jItemQCedQty = getNumeric(document.Form1.hdItemQCQty[jIndex-1].value);
		                jItemOrderQty = jItemPerSet * jSetOrderQty;
		               
		                if( jItemOrderQty < jItemQCedQty )
		                    {
		                        alert(jItemQCedQty + ' unit(s) has already being inspected / released\n\nCannot reduce the quantity lesser than that');
                                document.Form1.txtItemQty[jIndex-1].value = getNumeric(document.Form1.txtItemOrderQty[jIndex-1].value) / jSetOrderQty;
		                    }
		                    else
		                        {
                                    document.Form1.txtItemOrderQty[jIndex-1].value = jItemOrderQty;
                                }
		            }
		    }
    // ===========================================================================

    // ============== Logisic - CBM / Weight Functions ===========================
        function SetDimnRadio(objRd)
		    {
			    SetRadioLabel(objRd);
			    CalcItemCBM()
			    CalcInnerPackCBM();
			    CalcMasterPackCBM();
			    CalcPalletCBM();
                if(document.Form1.rdOPDimn[0].checked) { setupControlsCF(); }
                if(document.Form1.rdOPDimn[1].checked) { setupControlsCM(); }
//                if(document.Form1.rdOPDimn[2].checked) { setupControlsMM(); }
		    }
        function CalcItemCBMFromOPQty(jCalledFrom) 
            {
                if(jCalledFrom==1) OnChangeMasterPackCBM();
                if(jCalledFrom==2) document.Form1.txtOQty.value = getNumeric(document.Form1.txtOQty.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
                        Response.Write("var jCBM=0;" & vbNewLine)
                        Response.Write("if(getNumeric(document.Form1.txtOQty.value) > 0)" & vbNewLine)
                            Response.Write("jCBM = getNumeric(document.Form1.txtOCBM.value) / getNumeric(document.Form1.txtOQty.value);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>
                if(jCalledFrom==2) CalcLoadability(document.Form1.txtOQty, document.Form1.txtOPQtyContainer);
            }
       
            function OnChangeItemMargin()
            {
                var iMargin0 = 0, iMargin1 = 0, iMargin2 = 0, IDimn0 = 0, IDimn1 = 0, IDimn2 = 0;
                iMargin0 = getNumeric(GetValueByID('txtIPMargin0'));
                iMargin1 = getNumeric(GetValueByID('txtIPMargin1'));
                iMargin2 = getNumeric(GetValueByID('txtIPMargin2'));

                SetValueByID('txtIPMargin0', '', iMargin0);
                SetValueByID('txtIPMargin1', '', iMargin1);
                SetValueByID('txtIPMargin2', '', iMargin2);

                IDimn0 = getNumeric(GetValueByID('txtIDimn0'));
                IDimn1 = getNumeric(GetValueByID('txtIDimn1'));
                IDimn2 = getNumeric(GetValueByID('txtIDimn2'));

                SetValueByID('txtIPDimn0', '', iMargin0 + IDimn0);
                SetValueByID('txtIPDimn1', '', iMargin1 + IDimn1);
                SetValueByID('txtIPDimn2', '', iMargin2 + IDimn2);

                SetValueByID('txtIPMargin', '', 0 +'x'+ iMargin0 +'x'+ iMargin1 +'x'+ iMargin2);
                
                //OnChangeInnerPackCBM()
                CalcInnerPackCBM();

                OnChangeInnerPackMargin()
            }

            function OnChangeInnerPackMargin()
            {
                var iMargin0 = 0, iMargin1 = 0, iMargin2 = 0, IDimn0 = 0, IDimn1 = 0, IDimn2 = 0, iIPNo0 = 0, iIPNo1 = 0, iIPNo2 = 0;
                IDimn0 = getNumeric(GetValueByID('txtIPDimn0'));
                IDimn1 = getNumeric(GetValueByID('txtIPDimn1'));
                IDimn2 = getNumeric(GetValueByID('txtIPDimn2'));

                iMargin0 = getNumeric(GetValueByID('txtOPMargin0'));
                iMargin1 = getNumeric(GetValueByID('txtOPMargin1'));
                iMargin2 = getNumeric(GetValueByID('txtOPMargin2'));

                SetValueByID('txtOPMargin0', '', iMargin0);
                SetValueByID('txtOPMargin1', '', iMargin1);
                SetValueByID('txtOPMargin2', '', iMargin2);

                iIPNo0 = getNumeric(GetValueByID('txtIPNo0'));
                iIPNo1 = getNumeric(GetValueByID('txtIPNo1'));
                iIPNo2 = getNumeric(GetValueByID('txtIPNo2'));

                SetValueByID('txtIPNo0', '', iIPNo0);
                SetValueByID('txtIPNo1', '', iIPNo1);
                SetValueByID('txtIPNo2', '', iIPNo2);               

                SetValueByID('txtOPDimn0', '', iMargin0 + (IDimn0 * iIPNo0));
                SetValueByID('txtOPDimn1', '', iMargin1 + (IDimn1 * iIPNo1));
                SetValueByID('txtOPDimn2', '', iMargin2 + (IDimn2 * iIPNo2));

                SetValueByID('txtIPNo', '', 0 +'x'+ iIPNo0 +'x'+ iIPNo1 +'x'+ iIPNo2);
                SetValueByID('txtOPMargin', '', 0 +'x'+ iMargin0 +'x'+ iMargin1 +'x'+ iMargin2);

                //OnChangeMasterPackCBM()
                CalcMasterPackCBM()
                calculateCBM();
                CalcMasterQty();
            }

        function OnChangeMasterPackCBM()
            {
                document.Form1.txtOCBM.value = getNumeric(document.Form1.txtOCBM.value);
                if(getNumeric(document.Form1.txtOCBM.value) <= 0) CalcMasterPackCBM();
            }
        function CalcMasterPackCBM()
		    {
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null || document.Form1.txtOPDimn0 == null || document.Form1.txtOPDimn1 == null || document.Form1.txtOPDimn2 == null) return;
			    
			    document.Form1.txtOPDimn0.value = getNumeric(document.Form1.txtOPDimn0.value);
			    document.Form1.txtOPDimn1.value = getNumeric(document.Form1.txtOPDimn1.value);
			    document.Form1.txtOPDimn2.value = getNumeric(document.Form1.txtOPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtOPDimn0.value) * getNumeric(document.Form1.txtOPDimn1.value) * getNumeric(document.Form1.txtOPDimn2.value);
                if(document.Form1.rdOPDimn[0].checked) jCBM = jCBM * (2.54*2.54*2.54)
//                if(document.Form1.rdOPDimn[2].checked) jCBM = jCBM * (0.10*0.10*0.10)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtOCBM.value = roundfloat(jCBM,4);
                document.Form1.txtODescr.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : (document.Form1.rdOPDimn[1].checked) ? '1' : '2')
                    +'x'+ getNumeric(document.Form1.txtOPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
			            Response.Write("CalcItemCBMFromOPQty(0);" & vbNewLine)
                    End If
                %>
		    }
			
        function OnChangeItemCBM()
            {
                document.Form1.txtCBM.value = getNumeric(document.Form1.txtCBM.value);
                if(getNumeric(document.Form1.txtCBM.value) <= 0) 
                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
			            Response.Write("CalcItemCBMFromOPQty(0);" & vbNewLine)
                    Else
                        Response.Write("CalcItemCBM();" & vbNewLine)
                    End If
                %>
            }
        function CalcItemCBM()
		    {
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null || document.Form1.txtIDimn0 == null || document.Form1.txtIDimn1 == null || document.Form1.txtIDimn2 == null) return;
			    
			    document.Form1.txtIDimn0.value = getNumeric(document.Form1.txtIDimn0.value);
			    document.Form1.txtIDimn1.value = getNumeric(document.Form1.txtIDimn1.value);
			    document.Form1.txtIDimn2.value = getNumeric(document.Form1.txtIDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) = 0 Then
			            Response.Write("jCBM = getNumeric(document.Form1.txtIDimn0.value) * getNumeric(document.Form1.txtIDimn1.value) * getNumeric(document.Form1.txtIDimn2.value);" & vbNewLine)
                        Response.Write("if(document.Form1.rdOPDimn[0].checked) jCBM = jCBM * (2.54*2.54*2.54);" & vbNewLine)
                        'Response.Write("if(document.Form1.rdOPDimn[2].checked) jCBM = jCBM * (0.10*0.10*0.10);" & vbNewLine)
                        Response.Write("jCBM = jCBM / (100*100*100);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>


                document.Form1.txtIDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : (document.Form1.rdOPDimn[1].checked) ? '1' : '2')
                    +'x'+ getNumeric(document.Form1.txtIDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn2.value);

                <% If intPackCalculation > 0 Then %>
                    OnChangeItemMargin();
                <% End If %> 
		    }
			
        function OnChangeInnerPackCBM()
            {
                document.Form1.txtICBM.value = getNumeric(document.Form1.txtICBM.value);
                if(getNumeric(document.Form1.txtICBM.value) <= 0) CalcInnerPackCBM();
            }
        function CalcInnerPackCBM()
		    {
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null || document.Form1.txtIPDimn0 == null || document.Form1.txtIPDimn1 == null || document.Form1.txtIPDimn2 == null) return;
			    
			    document.Form1.txtIPDimn0.value = getNumeric(document.Form1.txtIPDimn0.value);
			    document.Form1.txtIPDimn1.value = getNumeric(document.Form1.txtIPDimn1.value);
			    document.Form1.txtIPDimn2.value = getNumeric(document.Form1.txtIPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtIPDimn0.value) * getNumeric(document.Form1.txtIPDimn1.value) * getNumeric(document.Form1.txtIPDimn2.value);
                if(document.Form1.rdOPDimn[0].checked) jCBM = jCBM * (2.54*2.54*2.54)
//                if(document.Form1.rdOPDimn[2].checked) jCBM = jCBM * (0.10*0.10*0.10)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtICBM.value = roundfloat(jCBM,4);
                document.Form1.txtIPDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : (document.Form1.rdOPDimn[1].checked) ? '1' : '2')
                    +'x'+ getNumeric(document.Form1.txtIPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn2.value);
		    }
			
        function OnChangePalletCBM()
            {
                document.Form1.txtPalletCBM.value = getNumeric(document.Form1.txtPalletCBM.value);
                if(getNumeric(document.Form1.txtPalletCBM.value) <= 0) CalcPalletCBM();
            }
        function CalcPalletCBM()
		    {
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null || document.Form1.txtPalletDimn0 == null || document.Form1.txtPalletDimn1 == null || document.Form1.txtPalletDimn2 == null) return;
			    
			    document.Form1.txtPalletDimn0.value = getNumeric(document.Form1.txtPalletDimn0.value);
			    document.Form1.txtPalletDimn1.value = getNumeric(document.Form1.txtPalletDimn1.value);
			    document.Form1.txtPalletDimn2.value = getNumeric(document.Form1.txtPalletDimn2.value);

			    jCBM = getNumeric(document.Form1.txtPalletDimn0.value) * getNumeric(document.Form1.txtPalletDimn1.value) * getNumeric(document.Form1.txtPalletDimn2.value);
                if(document.Form1.rdOPDimn[0].checked) jCBM = jCBM * (2.54*2.54*2.54)
//                if(document.Form1.rdOPDimn[2].checked) jCBM = jCBM * (0.10*0.10*0.10)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtPalletCBM.value = roundfloat(jCBM,4);
                document.Form1.txtPalletDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : (document.Form1.rdOPDimn[1].checked) ? '1' : '2')
                    +'x'+ getNumeric(document.Form1.txtPalletDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn2.value);
		    }
			
		    //-----------------------------------------------------------------------

        function GetCommPage(jAssoType)
    	    {
    	        var jCustID, jVendID, jDeptID, jProdID, jCommPage=0, result;
    	        <%
    	            Response.Write("jCustID = '" & dtHdr.Rows(0).Item("CustomerID") & "';" & vbNewLine)
    	            Response.Write("jVendID = '" & dtHdr.Rows(0).Item("VendorID") & "';" & vbNewLine)
    	            Response.Write("jDeptID = '" & dtHdr.Rows(0).Item("DeptID") & "';" & vbNewLine)
    	            If Trim(dtItemHdr.Rows(0).Item("ProductID")) <> "" Then
    	                Response.Write("jProdID = '" & dtItemHdr.Rows(0).Item("ProductID") & "';" & vbNewLine)
    	            ElseIf dtItemDtl.Rows.count > 0 Then
    	                Response.Write("jProdID = '" & dtItemDtl.Rows(0).Item("ProductID") & "';" & vbNewLine)
    	            End If
    	        %>
    	        
    	        if(jAssoType == '01')
    	            {
                    <% if blnCommissionSetting then %>
                        if(document.Form1.txtCommissionCustomerPage != null && !document.Form1.txtCommissionCustomerPage.readOnly){
                        <% if Trim(strpRowID) = "" Then %>
                            result = POItemEntry.GetCommissionSetting('<%=strHdrID %>', getNumeric(GetValueByID('txtOrderQty')) * getNumeric(GetValueByID('txtPrice'))).value;
                        <% Else %>
                            result = POItemEntry.GetCommissionSetting('<%=strHdrID %>', 0).value;
                        <%End If %>
                            result = result.split('|');
                            if (result.length > 2)
                            {
    	                        document.Form1.txtCommissionCustomerPage.value = result[0];
                                document.Form1.hdCboCAmtType.value = result[1];
                                document.Form1.hdCommSettingType.value = result[2];                            

                                <%if CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043") then %>
                                    SetValueByID('CboCAmtType','cboidx',result[1]);
                                <%else %>
                                    SetValueByID('CommCType','html',result[1] == '0' ? '%':'Amt');
                                <%end if %>
                            }
                        }
                    <%Else%>
                    if(document.Form1.txtCommissionCustomerPage != null && !document.Form1.txtCommissionCustomerPage.readOnly)
    	                    document.Form1.txtCommissionCustomerPage.value = POItemEntry.GetCommissionPage(jAssoType, jCustID, jDeptID, jProdID).value;
                    <%End If %>
    	            }
    	        else
    	            {
    	                if(document.Form1.txtCommissionVendorPage != null && !document.Form1.txtCommissionVendorPage.readOnly)
    	                    document.Form1.txtCommissionVendorPage.value = POItemEntry.GetCommissionPage(jAssoType, jVendID, '', jProdID).value;
    	            }
    	    }

    // ===========================================================================
    // ============ Date Functions ===============================================
        function PortofLoadingSelected()
		    {
                if(IsBlank(GetValueByID('txtPortofLoading2'))) return;
                SetValueByID('txtPortofLoading', '', GetValueByID('txtPortofLoading2'));
                SetValueByID('txtPortofLoading2', '', '');

                var s, arr;
    	        s = POItemEntry.GetPortOfLoadingValues(document.Form1.hdPortofLoadingID.value).value;
                if(s == null || IsBlank(s)) s = '0|0|';
                arr = s.split('|');
                SetValueByID('hdVesselSailOutDayOfWeek', '', ((arr.length > 0) ? getInteger(arr[0]) : 0));
                SetValueByID('txtCutOffDays', '', ((arr.length > 1) ? getInteger(arr[1]) : 0));
                SetValueByID('txtVesselSailOutDayOfWeek', '', ((arr.length > 2) ? arr[2] : ''));

                SetAttributeByID('trVesselSailOutDayOfWeek', '', 'display', (getInteger(GetValueByID('hdVesselSailOutDayOfWeek')) > 0 ? '' : 'none'));
                SetAttributeByID('trCutOffDay', '', 'display', (getInteger(GetValueByID('txtCutOffDays.value')) > 0 ? '' : 'none'));

                OnDeliveryDateChanged(true);
		    }
		    
        function PortofDischargeSelected() 
            {
                if(IsBlank(GetValueByID('txtDestination')))
                    SetValueByID('txtDestination', '', GetValueByID('txtPortofDischarge')); 
            }

        function OnDeliveryDateChanged(bForce)
    	    {
                ValidatingDateField(document.Form1.txtDelvTgtDt, 0, 'hdDelvTgtDt', 0, 0);
                <%
                    If intMode <= 0 OrElse Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then Response.Write("return;" & vbNewLine)
                %>
    	        if(IsBlank(document.Form1.txtDelvTgtDt.value)) return;
                if(!bForce && allTrim(document.Form1.txtDelvTgtDt.value) == allTrim(document.Form1.hdDelvTgtDt2.value)) return;
                document.Form1.hdDelvTgtDt2.value = document.Form1.txtDelvTgtDt.value; 

                var intDays, sDt;
                intDays = 0; sDt = document.Form1.txtDelvTgtDt.value;
     	        if(document.Form1.hdVesselSailOutDayOfWeek != null) intDays = getInteger(document.Form1.hdVesselSailOutDayOfWeek.value);
     	        if(intDays > 0) sDt = PreviousDayOfWeek(sDt, intDays, 0);

                <%If IsPaddingFromConfirmDeliveryDate Then %>
                intDays = 0; 
     	        if(document.Form1.txtPaddingDays != null) intDays = getInteger(document.Form1.txtPaddingDays.value);
   	            if(intDays > 0) sDt = jsDateAdd(sDt, 0-intDays, 0, 0); 
                <%End If %>

                document.Form1.txtConfirmDelDt.value = sDt;
                document.Form1.hdConfirmDelDt.value = document.Form1.txtConfirmDelDt.value;
   	            OnConfirmDeliveryDateChanged(bForce);

    	    }    
        function OnConfirmDeliveryDateChanged(bForce)
    	    {
    	        ValidatingDateField(document.Form1.txtConfirmDelDt, 0, 'hdConfirmDelDt', 0, 1); 

                if(!bForce && allTrim(document.Form1.txtConfirmDelDt.value) == allTrim(document.Form1.hdConfirmDelDt2.value)) return;
                document.Form1.hdConfirmDelDt2.value = document.Form1.txtConfirmDelDt.value; 

                var intDays, sDt;
                sDt = document.Form1.txtConfirmDelDt.value;
                        
                <%If Not IsPaddingFromConfirmDeliveryDate Then %>
                intDays = 0; 
     	        if(document.Form1.txtPaddingDays != null) intDays = getInteger(document.Form1.txtPaddingDays.value);
   	            if(intDays > 0) sDt = jsDateAdd(sDt, 0-intDays, 0, 0); 
                <%End If %>

     	        intDays = 0; 
     	        if(document.Form1.txtCutOffDays != null) intDays = getInteger(document.Form1.txtCutOffDays.value);
   	            if(intDays > 0) sDt = jsDateAdd(sDt, 0-intDays, 0, 0); 

                document.Form1.txtShipTargetDt.value = sDt;
                document.Form1.hdShipTargetDt.value = document.Form1.txtShipTargetDt.value;
                OnShipTargetDateChanged(bForce);

    	        if(!IsBlank(document.Form1.txtConfirmDelDt.value) && IsBlank(document.Form1.txtETD.value)) 
    	        {   
    	            document.Form1.txtETD.value = document.Form1.txtConfirmDelDt.value;
                    document.Form1.hdETD.value = document.Form1.txtETD.value;
    	        }
    	    }

        function OnShipTargetDateChanged(bForce)
    	    {
    	        ValidatingDateField(document.Form1.txtShipTargetDt, 0, 'hdShipTargetDt', 0, 0); 
    	        if(IsBlank(document.Form1.txtShipTargetDt.value)) return;
                if(!bForce && allTrim(document.Form1.txtShipTargetDt.value) == allTrim(document.Form1.hdShipTargetDt2.value)) return;
                document.Form1.hdShipTargetDt2.value = document.Form1.txtShipTargetDt.value; 

                var intDays, sDt;
     	        intDays = 0; sDt = document.Form1.txtShipTargetDt.value;
     	        if(document.Form1.txtShipTermDays != null) intDays = getInteger(document.Form1.txtShipTermDays.value);
   	            if(intDays > 0) sDt = jsDateAdd(sDt, 0-intDays, 0, 0);
                document.Form1.txtExFactoryDt.value = sDt;
                document.Form1.hdExFactoryDt.value = document.Form1.txtExFactoryDt.value;
    	    }
    // ===========================================================================

    // ========================= Save ============================================
    function SavePOItemDetails()
	    {
         
            AlertQAwork(); // Function Added By Niraj for QA alert 25-Aprl-2015 Client Source One
            
	        if(!ValidatePOItemDetails()) return false;
	        if(!SavePOItemMatrix()) return false;
	        if(!SaveShipToWiseQty()) return false;
	        if(!SaveSizeWiseQty()) return false;
            if(!jsOnSave_ProductSpecification()) return false;
            if(!Critical_Save()) return false;
            if(!CourierDateValid()) return false;
            if(!POItemDtlRatio()) return false;

	        return true;
	    }

        function POItemDtlRatio()
        {
      if (  document.getElementById('txtItemPercForItem') == null ) return true;
      if (  document.getElementById('txtQuality') == null ) return true;
            var x1 = GetValueByID('txtItemPercForItem')
            var x2 = GetValueByID('txtQuality')
            if (x1.length <= 0) 
            {
                alert('Field Cannot Be Blank');
                document.getElementById('txtItemPercForItem').focus();
                return false;
            }
            if (x2.length <= 0) 
            {
                alert('Field Cannot Be Blank');
                document.getElementById('txtQuality').focus();
                return false;
            }
            return true;
        }

        function CourierDateValid()
        {
         var T1=CompareDateTimeNew(GetValueByID('txtCSDispatchDt'),GetValueByID('txtCSReceivedDt'));
           if(getInteger(T1)<0){
            var DisDtV=  GetObjectByID('txtCSDispatchDt');DisDtV.focus();
             alert('Courier dispatch date could not greater than Received Date!');   return false;
            }
        return true;
        }

    function SaveShipToWiseQty()
	    {
		    var i, jShipToWiseQtyStr='', jFldSep='!~|';
	        // ----- Build Ship To wise Qty String --------------------------------------------------
                if(document.Form1.hdQtyShipToID == null) return true;
                if(document.Form1.hdQtyShipToID.length == null) {
					        jShipToWiseQtyStr = document.Form1.hdQtyShipToID.value 
			                    + jFldSep + document.Form1.hdQtyShipToRowID.value 
			                    + jFldSep + document.Form1.txtShipToOrderQty.value;
                        }
                    else
                        {
                            for(i=0;i<document.Form1.hdQtyShipToID.length;i++) {
							        jShipToWiseQtyStr += ((IsBlank(jShipToWiseQtyStr)) ? '' : '|~!') 
					                    + document.Form1.hdQtyShipToID[i].value 
					                    + jFldSep + document.Form1.hdQtyShipToRowID[i].value 
					                    + jFldSep + document.Form1.txtShipToOrderQty[i].value;
                                }
                        }
	        // --------------------------------------------------------------------------------------
            document.Form1.hdSaveShipToWiseQty.value = jShipToWiseQtyStr;
	        return true;
	    }
    function SaveSizeWiseQty()
	    {
		    var i, jSizeWiseQtyStr='', jShipToSizeWiseQtyStr='', jStr, jFldSep='!~|';
	        // ----- Build Size wise Qty String -----------------------------------------------------
	        <%
                For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                    strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                    strSzID2 = Iif(dtSetSizes.Rows.Count > 1, strSzID, "")

                    If Trim(strSzID) <> "" Then
	                    ' --- Size wise ------------------------------
		                Response.Write("jSizeWiseQtyStr += ((IsBlank(jSizeWiseQtyStr)) ? '' : '|~!') + '" & strSzID & "';" & vbNewLine)

		                Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                        Response.Write("if(document.Form1.txtOrderQty" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtOrderQty" & strSzID2 & ".value;" & vbNewLine)

		                Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                        Response.Write("if(document.Form1.txtPrice" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtPrice" & strSzID2 & ".value;" & vbNewLine)

		                Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                        Response.Write("if(document.Form1.txtPurPrice" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtPurPrice" & strSzID2 & ".value;" & vbNewLine)
	                    ' --------------------------------------------
                        
                            Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                            Response.Write("if(document.Form1.txtDistr" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtDistr" & strSzID2 & ".value;" & vbNewLine)
                            ' --- EAN NO --------------------
                            If intPOWithBarcode <> 0 Then

                            Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                            Response.Write("if(document.Form1.txtBarcode" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtBarcode" & strSzID2 & ".value;" & vbNewLine)



                             Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                            Response.Write("if(document.Form1.txtItemId" & strSzID2 & " != null)" & vbNewLine)
                            Response.Write("jSizeWiseQtyStr += document.Form1.txtItemId" & strSzID2 & ".value;" & vbNewLine)
                         End If
                          Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
                          Response.Write("if(document.Form1.txtOriginalPrice" & strSzID2 & " != null)" & vbNewLine)
                          Response.Write("jSizeWiseQtyStr += document.Form1.txtOriginalPrice" & strSzID2 & ".value;" & vbNewLine)
                           ' --------------------------------------------
	                    ' --- Ship to & Size wise --------------------
		                Response.Write("jStr = SaveShipToWiseSizeQty('" & strSzID & "', document.Form1.txtShipToOrderQty" & strSzID2 & ");" & vbNewLine)
		                Response.Write("if(!IsBlank(jStr)) jShipToSizeWiseQtyStr += ((IsBlank(jShipToSizeWiseQtyStr)) ? '' : '|~!') + jStr;" & vbNewLine)
	                    ' --------------------------------------------
                  
                    End If
                Next
	        %>
	        // --------------------------------------------------------------------------------------
           
            document.Form1.hdSaveSizeWiseQty.value = jSizeWiseQtyStr;
            document.Form1.hdSaveShipToSizeWiseQty.value = jShipToSizeWiseQtyStr;
	        return true;
	    }
    function SaveShipToWiseSizeQty(jSzID, objShipToSzQty)
	    {
		    var i, str='', jFldSep='!~|';
	        // ----- Build Ship To wise Qty String --------------------------------------------------
                if(document.Form1.hdQtyShipToID == null) return '';
                if(document.Form1.hdQtyShipToID.length == null) {
					        str = document.Form1.hdQtyShipToID.value 
			                    + jFldSep + jSzID 
			                    + jFldSep + document.Form1.objShipToSzQty.value;
                        }
                    else
                        {
                            for(i=0;i<document.Form1.hdQtyShipToID.length;i++) {
							        str += ((IsBlank(str)) ? '' : '|~!')
					                    + document.Form1.hdQtyShipToID[i].value 
					                    + jFldSep + jSzID
					                    + jFldSep + objShipToSzQty[i].value;
                                }
                        }
	        // --------------------------------------------------------------------------------------
	        return str;
	    }
    function SavePOItemMatrix()
	    {
        //'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
        var ColorWiseStyle=<%=Val(IIf(blnColorWiseStyle And blnMultiColor ,1,0))%>;
        

		    var i, jItemCount=0, jIdx=-1, dblQty=0, jPrice = 0, jSetValue=0, jItemDtlStr='', jFldSep='!~|', jRowKey='', jAllRowKey='';
		    if(document.Form1.hdRowIDItem == null)  {
                    alert("Please select at least one item!")
                    return false;    
		        }

	        // ----- Validate Item Details ----------------------------------------------------------
		    if(document.Form1.hdRowIDItem.length == null) {
				    if(getNumeric(document.Form1.hdIsColor.value) > 0 && IsBlank(document.Form1.hdColorID.value) && ColorWiseStyle<1) {
                            alert("Please specify Color!")
                            return false;    
				        }
				    jItemCount = 1;
				    dblQty = getNumeric(document.Form1.txtItemQty.value);
	                if(document.Form1.txtItemPrice != null)
			            jSetValue = (getNumeric(document.Form1.txtItemQty.value) * getNumeric(document.Form1.txtItemPrice.value));
			    }
		    else
			    {
				    for(i=0;i<document.Form1.hdRowIDItem.length;i++) {
						    if(getNumeric(document.Form1.txtItemQty[i].value) > 0) {
						            if(getNumeric(document.Form1.hdIsColor[i].value) > 0 && IsBlank(document.Form1.hdColorID[i].value) && ColorWiseStyle<1) {
                                            alert("Please specify Color!");
                                            document.Form1.txtItemQty[i].focus();
                                            return false;    
						                }
		                            jRowKey = document.Form1.hdSubItemCode[i].value +'~'+ document.Form1.hdColorID[i].value +'|';
		                            if(jAllRowKey.indexOf(jRowKey) >= 0)
						                {
                                            alert("The Item is duplicate!")
                                            document.Form1.txtItemQty[i].focus();
                                            return false;    
						                }
                                    jAllRowKey += jRowKey;
        						    jItemCount += 1;
        						    jIdx = i;
        						    dblQty += getNumeric(document.Form1.txtItemQty[i].value);
					                if(document.Form1.txtItemPrice != null && document.Form1.txtItemPrice[i] != null)
        						            jSetValue += roundfloat(getNumeric(document.Form1.txtItemQty[i].value) * getNumeric(document.Form1.txtItemPrice[i].value),4);
						        }
				            }
			    }
            if(dblQty == 0)	{
                    alert("Atleast One Item is Required !")
                    return false;    
                }    
	        // --------------------------------------------------------------------------------------

	        // ----- Validate Price -----------------------------------------------------------------
            if(document.Form1.txtItemPrice != null)
                {
                    if(jItemCount == 1)				                    
                        {
                            jPrice = roundfloat(getNumeric(document.Form1.txtPrice.value) / dblQty, 2);
                            if(jIdx<0) document.Form1.txtItemPrice.value = jPrice;
			                else if(document.Form1.txtItemPrice[jIdx] != null)
			                            document.Form1.txtItemPrice[jIdx].value = jPrice;					        
                        }    
                    else
                        {
	                        if(getNumeric(document.Form1.txtPrice.value) != jSetValue)
                                {
                                    if(!confirm("The rates specified for individual items does not match with the set rate!\n\nAre you sure to continue with saving?")) 
                                        return false;
                                }    
                        }
                }
	        // --------------------------------------------------------------------------------------

	        // ----- Save ---------------------------------------------------------------------------
		    if(document.Form1.hdRowIDItem.length == null)
			    {
					    jItemDtlStr = document.Form1.hdRowIDItem.value 
					    + jFldSep + document.Form1.hdSubItemCode.value 
					    + jFldSep + document.Form1.hdSubItemNo.value 
					    + jFldSep + document.Form1.txtSubItemDescr.value 
					    + jFldSep + document.Form1.txtItemQty.value 
					    + jFldSep + document.Form1.txtItemOrderQty.value 
					    + jFldSep + document.Form1.txtColorDescr.value 
					    + jFldSep + document.Form1.hdColorID.value 
					    + jFldSep + document.Form1.hdIsColor.value;					
			        jItemDtlStr += jFldSep;
			        if(document.Form1.txtItemPrice != null)
			            jItemDtlStr += document.Form1.txtItemPrice.value;					        
			    }
		    else
			    {
				    for(i=0;i<document.Form1.hdRowIDItem.length;i++)
					    {
						    jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + document.Form1.hdRowIDItem[i].value 
					            + jFldSep + document.Form1.hdSubItemCode[i].value 
					            + jFldSep + document.Form1.hdSubItemNo[i].value 
					            + jFldSep + document.Form1.txtSubItemDescr[i].value 
					            + jFldSep + document.Form1.txtItemQty[i].value 
					            + jFldSep + document.Form1.txtItemOrderQty[i].value 
					            + jFldSep + document.Form1.txtColorDescr[i].value 
					            + jFldSep + document.Form1.hdColorID[i].value
					            + jFldSep + document.Form1.hdIsColor[i].value;
					        jItemDtlStr += jFldSep;
					        if(document.Form1.txtItemPrice != null && document.Form1.txtItemPrice[i] != null)
					            jItemDtlStr += document.Form1.txtItemPrice[i].value;					        
				            }
			    }
	        // --------------------------------------------------------------------------------------

            document.Form1.hdSaveItemDtl.value = jItemDtlStr;
		    return true;
	    }	
    
    function ValidatePOItemDetails()
	    {
	        <%
	            ValidatePOItemDetails()
	        %>
	        return true;
	    }

	    function CancelPOItem()
		    {
                jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=<%=strOptionID%>&CancelID=&CancelDs=&ReturnField=hdCancelReason&PostActionButton=<%=btnCancel.ClientID%>', 'Specify Cancellation Reason...', 1, false, false, 360, 250);
                return;
//		        var jCancelReason = ''; 
//                    
//                jCancelReason = window.showModalDialog('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "&CancelID=&CancelDs="%>' ,"windFCR",'dialogWidth:30;dialogHeight:12');
//	            if(jCancelReason == null) return false;                       
//                document.Form1.hdCancelReason.value = jCancelReason;
//                return true;
		    }			

    // ===========================================================================
    
    // ========================= Open Masters / Help =============================
        function OpenColorHelp(jIndex)
		    {
			    if(document.Form1.txtColorDescr == null) return;
    			
			    var txtID='', txtText='';
			    if(document.Form1.txtColorDescr.length == null)
			            {
		                    txtText = "txtColorDescr";
		                    txtID = "hdColorID";
			            }
			        else
			            {
			                txtText = "txtColorDescr["+(jIndex-1)+"]";
			                txtID = "hdColorID["+(jIndex-1)+"]";
			            }
			    OpenHelp('252', txtText, txtID)
		    }
		    
        function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		    window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T");  //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

        function OpenCurrencyHelp()
		    {
    		    window.open("../helps/HelpForm.aspx?HelpNo=6&IdField=hdPurCurrencyID&TextField=hdPurCurrencyName&TextAlso=T");  //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

        function ShowPurCurrency()
		    {
		        var i, jCurrDs=document.Form1.hdPurCurrencyName.value;
		        if(document.all.ancPurCurrName == null) return;


		        if(document.all.ancPurCurrName.length == null)
		                {
	                        document.all.ancPurCurrName.innerHTML = jCurrDs;
		                }
		            else
		                {
		                    for(i=0;i<document.all.ancPurCurrName.length;i++)
		                        document.all.ancPurCurrName[i].innerHTML = jCurrDs;
		                }
		    }
		    
	    function openItemHelp(helpNo,txtText,txtID)
		    {
			    window.open("MadeUpHelpList.aspx?HelpNo=70&LoadAll=1&IdField="+txtID+"&TextField="+txtText+"&TextAlso=T&ItemType=0&FieldIndex=-1" + ( (helpNo<0) ? "" : "&ItemType="+helpNo) );
		    }	

        function CallForm(jGenID,jRowID, jType)
		    {
			    switch (jGenID) {
				    case 'CUS' :     // Customer
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
				    case 'VEN' :     // Vendor
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
				    case 'COENTRY' :     // Company
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
            	    case 'MR' :     // MR
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
				    case 'TEM' :     // Team
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
            	    case 'LR' :     // LR
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;		
            	    case 'ITEM' :     // Item Master NAV
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;	
            	    case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
            	    case 'SAMRE' :     // Sample Master NAV
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;		
            	    case 'SRE':
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=301006000&Mode=&pRowID="+jRowID+"&Param=");
            			    break;	           	
            	    case 'BPO':
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;	           	
            	    case 'POI':
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            			    break;	           	
            	    case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnATranx.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302016000", "301016000")%>&POItemRowID="+jRowID+"");
            			    break;
            	    case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302016000", "301016000")%>&POItemRowID="+jRowID+"");
            			    break;
            	    case 'POTnAWIZ':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POTnAWizard.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302016000", "301016000")%>&POItemDtlRowID="+jRowID+"","_blank");
            			    break;	           	
            	   case 'MRP':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/MRP/MRPTranx.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            	    case 'SPLIT':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POSplitMove.aspx?OptionID=<%=strOptionID%>&POSetRowID=<%=dtItemHdr.Rows(0).Item("pRowID")%>&TargetPOID=");
            			    break;
            	    case 'EXDLY':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemDlyExtn.aspx?OptionID=<%=strOptionID%>&POSetRowID=<%=dtItemHdr.Rows(0).Item("pRowID")%>");
            			    break;
            	    case 'MOVE':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/BuyerPOHelp.aspx?OptionID=<%=strOptionID%>&POSetRowID=<%=dtItemHdr.Rows(0).Item("pRowID")%>&CustomerID=<%=dtHdr.Rows(0).Item("CustomerID")%>&VendorID=<%=dtHdr.Rows(0).Item("VendorID")%>&POID=<%=dtHdr.Rows(0).Item("pRowID")%>");
            			    break;
            	    case 'REPORT':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx?ParamInfo="+jRowID+"&OptionID=<%=strOptionID%>&setDefValue="+jType+"|&SetText=&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
            			    break;
				    default :
                            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=400");
			            }
			    return;
    	    }

        function CallSalesOrder()
            {
                if(IsBlank(document.Form1.hdSOID.value)) return;
                if(IsBlank(document.Form1.hdSOItemHdrID.value)) 
                    CallForm('BPO',document.Form1.hdSOID.value, '301015000');
                else
                    CallForm('POI',document.Form1.hdSOID.value,document.Form1.hdSOItemHdrID.value, '301015000');
            }
        //---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
        function OpenInvoice(jPOItemHdrID)
            {
                <%
                    If Val(strPOTypeID) > 50 Then
                        Response.Write("alert('Open GRNs for PO Item Ref. '+jPOItemHdrID+'');" & vbNewLine)
                    Else
                        Response.Write("window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceNav.aspx?OptionID=301031000&param=&OpenMode=&POItemHdrID='+jPOItemHdrID+'');" & vbNewLine)
                    End If
                %>
            }
        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=52&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                var strParam = POItemEntry.GetComments().value;
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=52&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&MoreParam="+strParam+"&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=52&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=52&ContextString=<%=Trim(dtHdr.Rows(0).Item("IIPONo")) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
        //-----------------------------------------------------------------
    // ===========================================================================		
    </script>
    </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
	        <table cellpadding="0" cellspacing="0" border="0" width="100%">
               <%  FrontObject.GetPageHeader("POItemEntry", False, False, 5, 1, "&nbsp;" & strPOTypeDescr & " - Item Details&nbsp;", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")%>
                
				<tr height='26'>
				    <td align="left" colspan="3" valign="top" class="BorderLeft">&nbsp;
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
				    </td>	    
					
					<td align="right" colspan="3" class="BorderRight" nowrap>&nbsp;
						<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
						<input type="submit" name="btnHold" id="btnHold" value="Hold" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
						<%
						    If btnCancel.Visible Then
                                Response.Write("<input type='button' name='btnCancelReason' id='btnCancelReason' value='Cancel' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='CancelPOItem()' />")
						    End If
                        %>
                        <asp:HiddenField ID="hdnGmax" runat="server" />
                        <asp:HiddenField ID="hdnModification" runat="server" />
                        <asp:HiddenField ID="HdnPricechanged" runat="server" />
                        <input type='hidden' name='hdModificationDesc' id="hdModificationDesc" />
                        <input type='hidden' name='hdPriceChangeReason' id="hdPriceChangeReason" />
	                    <input type='hidden' name="hdModification" id="hdModification" />
                        <input type="submit" name="btnClose" id="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
                        <input type="submit" name="btnRemove" id="btnRemove" value="Delete" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" runat="server"/>
                        <input type="button" name="btnRework" id="btnRework" value="Rework" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" runat="server"/>
                        <input type="button" name="btnCancel" id="btnCancel" value="Cancel" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px; display:none" />
                        <input type="button" name="btnRefresh" id="btnRefresh" value="Refresh" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px; display:none" runat="server"/>
                        <%  If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "POITEMENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                            Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
				        %>
					</td>
				</tr>
	        </table>
            <%
                
                Response.Write("<table cellpadding='0' cellspacing='0' border='0' width='100%'>")
                DisplayPOHeader()
                DisplayPOItemDetail()
                
                 %>
                 <%--Item Level Added by amit on 08-Dec-2015 Start--%>
                 <%--<table cellpadding='0' cellspacing='0' border='0' width='100%'>--%>
                 <tr height="22px">
                   <%-- <td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>--%>
                   <td class=" BorderBottom BorderTop"></td>
                   <td nowrap width="1.3%" class="BorderRight BorderBottom BorderTop" valign="middle">
                        &nbsp;<a href="javascript:CallForm('592', '')" class="questext">Item Level</a>&nbsp;</td> 
					<td width="28%" colspan="<%=IIf(blnAttribute,1,8) %>" class="BorderRight BorderBottom BorderTop">
					    <asp:dropdownlist id="cboItemLevel" runat="server" Height="22" Width="99%" Font-Size="X-Small" TabIndex="27" valign="Top"></asp:dropdownlist>
				        <%
				            If Not cboItemLevel.Visible And cboItemLevel.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboItemLevel.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboItemLevel.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
                    <% 
                        If blnAttribute Then
                            Response.Write("<td class='BorderRight BorderBottom BorderTop questext2'>&nbsp;Attribute&nbsp;</td>")
                            Response.Write("<td colspan='" & 6 & "' class='BorderRight BorderBottom BorderTop'>&nbsp;")
                            Response.Write("<Input type='text' id='txtAttribute' name='txtAttribute' class='InputNoBorder questext2' maxlength='100' value='" & Trim(dtItemHdr.Rows(0).Item("Attribute")) & "'>")
                            Response.Write("</td>")
                        End If
                    %>
                </tr>
                <%--</table>--%>
                <%--Item Level Added by amit on 08-Dec-2015 End--%>
                   <%
                       
               
                DisplayPOitemNo_MaterialNo_PPk_etc()
                
                
                Response.Write("<tr><td nowrap colspan='11' valign='middle' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")

                Response.Write("<tr>")
                Response.Write("<td colspan='6' align='left' valign='top'>")
                DisplayPOItemQuantities()
                Response.Write("</td>")
                Response.Write("<td colspan='5' align='left' valign='top'>")
                DisplayPOItemDates()
                Response.Write("</td>")
                Response.Write("</tr>")
                
                If dtHdr.Rows(0).Item("pRowID") <> "" Then
                    Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='11'>")
                    Dim blnCompliant As Boolean
                    If Val(strPOTypeID) < 20 Then
                        blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                        Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questions", "ErrorMessage Bold") & "'>")
                        Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")
                        Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                    End If
			                
                    If Trim(dtItemHdr.Rows(0).Item("ItemID")) <> "" Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "REPORT" & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "117PO", "117") & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(0).Item("ItemID")) & Chr(34) & ")' class='questions'>Price Comprision</a>")
                        Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                    End If

                    Response.Write("<a href='javascript:CallMoreDetails()' class='questions'>More Details</a>")

                    Dim strCommText, strCommStyle As String
                    Dim EnclosureCount As Int16
                    strCommText = "" : strCommStyle = ""
                    EnclosureCount = 0
                    strCommText = POFxn.GetCommentText("52", strpRowID, strCommStyle, CommonFxn.User.ID, True)
                    Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")

                    ' Enclosures
                    If Not IsDBNull(dtItemHdr.Rows(0).Item("MandatoryEnclCount")) Then EnclosureCount = dtItemHdr.Rows(0).Item("MandatoryEnclCount")
                    Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallMandEnclosures()' class='questions" & IIf(EnclosureCount > 0, " Bold", "") & "'>" & Format(EnclosureCount, "0") & " Mandatory Enclosure(s)</a>")
    			                
                    Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                    EnclosureCount = 0
                    If Not IsDBNull(dtItemHdr.Rows(0).Item("EnclCount")) Then EnclosureCount = dtItemHdr.Rows(0).Item("EnclCount")
                    Response.Write("<a href='javascript:CallEnclosures()' class='questions" & IIf(EnclosureCount > 0, " Bold", "") & "'>" & Format(EnclosureCount, "0") & " Enclosure(s)</a>")
                    Response.Write("</td></tr>")
                    Response.Write("<tr><td nowrap colspan='11' valign='middle' class='FourPX'>&nbsp;</td></tr>")
                End If
                  
                       Response.Write("</table>")
                            %>
                
         


          
	        <!--======== Set Details ==================================================================================--->

             <!--===== TabList Div =====================================================================================-->
            <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                    <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                        <ul id="tabUL1">
                            <li><a id = "exHdrPOItemMatrix_a" onclick="MakeMeSelected(this.id,'exHdrPOItemMatrix')"; ><strong>Item Matrix - Set Details</strong></a></li>
                            <li><a id = "exHdrProductSpecification_a" onclick="MakeMeSelected(this.id,'exHdrProductSpecification')"; ><strong>Product Specifications</strong></a></li>
                            <li><a id = "exHdrLogisticVoyage_a" onclick="MakeMeSelected(this.id,'exHdrLogisticVoyage')"; ><strong>Logistic Details</strong></a></li>
                            <li><a id = "exHdrCriticalAnalysisAndCallOuts_a" onclick="MakeMeSelected(this.id,'exHdrCriticalAnalysisAndCallOuts')"; ><strong>Critical Analysis & Aeshtetic Call-outs</strong></a></li>
                            <li><a id = "exHdrPOItemRemarks_a" onclick="MakeMeSelected(this.id,'exHdrPOItemRemarks')"; ><strong>Remarks</strong></a></li>                   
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
	            DisplayPOItemMatrix()
	            DisplayProductSpecification()
	            DisplayPOItemLogisticDetails()
	            DisplayCriticalAnalysisAndAeshteticCallOuts()
	            DisplayCourierSection(strCourierDtl)
	            DisplayPOItemRemarks()
                %>
            <!--===== TabList Container Div Close =============================================================-->
            </div>
            <!--===============================================================================================-->
             <!--===== TabList Container  EAN  =====================================================================-->
                <%
                    If intPOWithBarcode <> 0 Then
                        Response.Write("<td colspan='5' align='left' valign='top'>")
                        DisplayPOItemWithBarcode()
                        Response.Write("</td>")
                    End If
	             %>

               <!--===== TabList Container EAN Close =============================================================-->
     <!--========Set Multiple Agent Commission With Item==================================================================================--->
           <div style="border: #e2e2e2 1px solid; padding: 10px 0;" id="SetMultipleAgentCommissionWithItem" runat="server">
             <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                   
            <div>
             <asp:Label ID="Label2" runat="server" Font-Size="12px"><b>Sale Commission Type</b></asp:Label>
            
                    <asp:DropDownList ID="cboSaleCommissionType" Style="width: 280px; height: 25px;" runat="server" Font-Size="X-Small" TabIndex="43" Enabled=false> </asp:DropDownList>
            </div>
            
            </td>
                                             
               </tr>
            </table>
            </div>
   
             <div style=" padding-top: 10px; padding-left: 8px;">
                        <asp:GridView runat="server" ID="gvDetails" AutoPostBack="true" ShowFooter="true"
                            AllowPaging="true" PageSize="10" AutoGenerateColumns="false" OnRowDataBound="OnRowDataBound"
                            ShowHeaderWhenEmpty="true"  BorderStyle="Solid" BorderColor="#e2e2e2" BorderWidth="1">
                            <HeaderStyle CssClass="headerstyle"/>
                            <Columns>
                                <asp:BoundField DataField="rowid" HeaderText="Row Id" ReadOnly="true" Visible="false" />
                                <asp:TemplateField HeaderText="Liasion Agency">
                                    <ItemTemplate>
                                        <asp:DropDownList ID="ddlAgency" Enabled="false"  Style="width: 380px; height: 25px" runat="server"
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
                                            placeholder="Commission..." Width="80px" runat="server" Style="height:20px;
                                            font-size: 10px;" class="form-control"></asp:TextBox>
                                    </ItemTemplate>
                                </asp:TemplateField>
                              
                                
                            </Columns>
                        </asp:GridView>
                    </div> 
    
         </div>
  
    <!--===============================================================================================-->

	            <%' --- Audit Details -----------------------------------------------------
	            Response.Write("<br><br><table cellpadding='0' cellspacing='0' border='0' width='100%'>")
	             
	                '            Response.Write("<tr>")
	                'Response.Write("<td colspan='4' class='BorderPageBottom silver XXSmall Italic' height='20'>" & strAuditLog & "&nbsp;</td>")
	                'Response.Write("<td colspan='2' class='BorderPageBottom silver XXSmall Italic' align='right'>")
	                '         Response.Write("All dates are in dd/MMM/yyyy Format&nbsp;</font> ")
	                'Response.Write("</td>")
	                '             Response.Write("</tr>")
                Response.Write("<tr>")
		        Response.Write("<td nowrap colspan='4' align='left' class='XXSmall' height='20'>&nbsp;</td>")
		        Response.Write("<td width='1%' id='ancRestoreFormContent' name='ancRestoreFormContent' " _
		                & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
		                & " nowrap colspan='2' align='center' class='silver GroupBorderLeft GroupBorderRight GroupBorderTop' height='20'>&nbsp;")
	            Response.Write("<a href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
	            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
	            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
	            Response.Write("&nbsp;</td>")
		        Response.Write("</tr>")
	               
	                FrontObject.GetPageFooter("POITEMENTRY", False, False, 4, 2, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")
	            Response.Write("</table>")
	            ' --- End - Audit Details -----------------------------------------------
	            
	            Response.Write("<input type='hidden' name='hdItemHeaderRowID' id='hdItemHeaderRowID' value='" & strpRowID & "'/>")
	            Response.Write("<input type='hidden' name='hdRefresh' id='hdRefresh' />")
	                Response.Write("<input type='hidden' id='hdCBM20' name='hdCBM20' value='" & dtCmb20.Rows(0).Item("CBM20") & "' />")
	                Response.Write("<input type='hidden' id='hdCBM40' name='hdCBM40' value='" & dtCmb40.Rows(0).Item("CBM40") & "' />")
	                Response.Write("<input type='hidden' id='hdCBM40HQ' name='hdCBM40HQ' value='" & dtCmb40HQ.Rows(0).Item("CBM40HQ") & "' />")
	            Response.Write("<input type='hidden' name='hdSaveItemDtl' id='hdSaveItemDtl' />")
	            Response.Write("<input type='hidden' name='hdSaveShipToWiseQty' id='hdSaveShipToWiseQty' />")
	            Response.Write("<input type='hidden' name='hdSaveSizeWiseQty' id='hdSaveSizeWiseQty' />")
	            Response.Write("<input type='hidden' name='hdSaveShipToSizeWiseQty' id='hdSaveShipToSizeWiseQty' />")
	            Response.Write("<input type='hidden' id='hdCancelReason' name='hdCancelReason' value='' />")
	            Response.Write("<input type='hidden' id='hdPOOrderType' name='hdPOOrderType' value='' />")
			%>
            <!--=======================================================================================================--->

          <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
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
        
        <cw1:C1Window ID="c1WinControl2" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
            <div style='padding:6px 4px 6px 4px; border:1px solid #ccc; font-size:11px; font-weight:bold; background-color:#efefef; color:#555'>Please Enter Reason for Change:</div>
            <div style='padding:0px 2px 0px 2px; border:1px solid #ccc; border-top:none;' ><textarea style='width:99%; outline:none; resize:none; border:none;' rows='5' id='txtChangeReason' name='txtChangeReason'></textarea></div>
            <div style='padding:6px; text-align:center;background-color:#efefef; '><input type='button' onclick='OnReasonAccept()' value='Ok' /></div>
            </ContentTemplate>
        </cw1:C1Window>
        <!-- -------------------------------------------------------------------------- -->
      </form>
</body>
</html>
