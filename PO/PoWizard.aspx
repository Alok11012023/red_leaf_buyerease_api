<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POWizard" CodeFile="POWizard.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html> 
	<head runat = "server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <div runat = "server">
        <script type="text/javascript" language="javascript">

	//===================Check Actual ALL========================//
 	   function OnChkDatesAll(jType)
		    {
                objCheck = ((jType < 7) ? GetValueObj("chkDate") : GetValueObj("chkExtension"));
                objCheckHdr = ((jType < 7) ? GetValueObj("chkAllDates") : GetValueObj("chkAllExtension"));
                if(objCheck == null) return;
                
                if(objCheck.length == null)
                        {
                            if(!objCheck.disabled)
                                {
                                    objCheck.checked = objCheckHdr.checked;
                                    OnChkDates(0, jType);
                                }
                        }
                    else
                        {
	                        for(i=0;i < objCheck.length;i++)
	                            {
                                    if(!objCheck[i].disabled)
                                        {
                                            objCheck[i].checked = objCheckHdr.checked;
	                                        OnChkDates(i, jType);
	                                    }
	                            }
                        }
		    }
	//===========================================================//

	//==== Set Date on Hdr Date Change ===========================//
	    function SetHdrDate(sDtHdr, sDtRow, jType)
	        {    
                var dtHdr, hdHdr2, hdDtRow, i;

                dtHdr = GetValueObj("txt"+sDtHdr);
                hdHdr2 = GetValueObj("hd"+sDtHdr+"2");
                hdDtRow = GetValueObj("hd"+sDtRow);
                if(dtHdr == null || hdDtRow == null) return;

                ValidatingDateField(dtHdr, 0, "hd"+sDtHdr, 0, 0);
                if(IsBlank(dtHdr.value)) return;
                if(hdHdr2 != null && allTrim(dtHdr.value) == allTrim(hdHdr2.value)) return;
                if(hdHdr2 != null) hdHdr2.value = dtHdr.value;

	            if(hdDtRow.length == null) 
                        SetRowDate(0, sDtRow, sDtHdr, jType);
	                else 
	                    {
	                        for(i=0;i<hdDtRow.length;i++)
                                SetRowDate(i, sDtRow, sDtHdr, jType);
	                    }
	        }
	//===========================================================//
		
	//==== Set Date on Row Checkbox ==============================//
	    function OnChkDates(jIdx, jType)
	        {
	            if(jType < 7)
	            {
                    SetRowDate(jIdx, 'DeliveryDt', 'HDeliveryDt', 0);
                    SetRowDate(jIdx, 'ConfirmDelDt', 'HConfirmDelDt', 1);
                    SetRowDate(jIdx, 'ShipTargetDt', 'HShipTargetDt', 6);
                    SetRowDate(jIdx, 'ExFactory', 'HExFactory', 2);
                    SetRowDate(jIdx, 'ETDDate', 'HETDDate', 3);
                    SetRowDate(jIdx, 'InDCDate', 'HInDCDate', 4);
                    SetRowDate(jIdx, 'InStoreDate', 'HInStoreDate', 5);
	            }
	        else
	            {
                    SetRowDate(jIdx, 'ExtendedDt', 'HExtendedDt', 8);
                    SetRowDate(jIdx, 'ExExFactoryDt', 'HExExFactoryDt', 9);
	            }
            }

	    function SetRowDate(jIdx, sDtRow, sDtHdr, jType)
	        {   
                var sCheck, hdDtRow, dtHdr, dtRow, imgRow, IsChecked;
	            sCheck = ((jType < 7) ? "chkDate" : "chkExtension");
                IsChecked = GetValueCheckbox(sCheck,jIdx);

                hdDtRow = GetValueObj("hd"+sDtRow);
                dtHdr = GetValueObj("txt"+sDtHdr);
                if(hdDtRow == null || dtHdr == null) return;

                if(hdDtRow.length == null) jIdx = 0;
                if(hdDtRow[jIdx] != null) hdDtRow = hdDtRow[jIdx];

                dtRow = GetValueObj("txt"+sDtRow+"_" + jIdx);
                imgRow = GetValueObj("img_txt"+sDtRow+"_" + jIdx);
                if(dtRow == null) return;
                
                if(IsChecked && !dtRow.readOnly && !IsBlank(dtHdr.value))
	            {
	                dtRow.value = dtHdr.value; hdDtRow.value = dtHdr.value;

                    if(jType == 0) checkDeliveryDt(jIdx);
                    else if(jType == 1) checkConfirmDelDt(jIdx);
                    else if(jType == 3) checkPOETDDate(jIdx);
                    else if(jType == 6) checkShipTargetDt(jIdx);
                    else if(jType == 8) checkExtendedDt(jIdx);
                    else if(jType == 9) checkExExFactory(jIdx);
	            }
                dtRow.disabled = !IsChecked || dtRow.readOnly;
                if(imgRow != null) 
                { imgRow.disabled = dtRow.disabled; imgRow.src = jRootPath + (dtRow.disabled ? '/sysImages/blank.gif' : '/images/CalendarIcon.gif'); }
	        }

    	function checkDeliveryDt(jIdx)
    	    {
                var hdDelDt, objDelDt, hdDelDt2, objConDelDt;

                hdDelDt = GetValueObj("hdDeliveryDt");
                hdDelDt2 = GetValueObj("hdDeliveryDt2");
                if(hdDelDt == null) return;
                
                if(hdDelDt.length == null) jIdx = 0;
                if(hdDelDt[jIdx] != null) hdDelDt = hdDelDt[jIdx]; 
                if(hdDelDt2 != null && hdDelDt2[jIdx] != null) hdDelDt2 = hdDelDt2[jIdx]; 
                  
                objDelDt = GetValueObj("txtDeliveryDt_"+jIdx);
                if(objDelDt == null || objDelDt.readOnly) return;
                ValidatingDateField(objDelDt, 0, "hdDeliveryDt", jIdx, 1);  // checkDate(document.Form1.txtDeliveryDt, <intDtFormat%>, 1);
                // if(IsBlank(hdDelDt.value)) return;
                if(hdDelDt2 != null && allTrim(hdDelDt.value) == allTrim(hdDelDt2.value)) return;
                if(hdDelDt2 != null) hdDelDt2.value = hdDelDt.value;

                objConDelDt = GetValueObj("txtConfirmDelDt_"+jIdx);           
    	        if(!IsBlank(objDelDt.value) && objConDelDt != null && IsBlank(objConDelDt.value) && !objConDelDt.readOnly) 
    	            {
    	                objConDelDt.value = objDelDt.value;
                        SetValueIndex("hdConfirmDelDt", jIdx, objConDelDt.value);
    	                checkConfirmDelDt(jIdx);
    	            }
    	    }

        function checkConfirmDelDt(jIdx)
    	    {
                var intdays=0, objConDelDt, hdConDelDt, hdConDelDt2, objShipDt, objCompareWith;
                hdConDelDt = GetValueObj("hdConfirmDelDt");
                hdConDelDt2 = GetValueObj("hdConfirmDelDt2");

                if(hdConDelDt == null) return;
                if(hdConDelDt.length == null) jIdx = 0; 
                if(hdConDelDt[jIdx] != null) hdConDelDt = hdConDelDt[jIdx]; 
                if(hdConDelDt2 != null && hdConDelDt2[jIdx] != null) hdConDelDt2 = hdConDelDt2[jIdx]; 

                objConDelDt = GetValueObj("txtConfirmDelDt_"+jIdx);
                if(objConDelDt==null || objConDelDt.readOnly) return;
                ValidatingDateField(objConDelDt, 0, "hdConfirmDelDt", jIdx , 1); // checkDate(document.Form1.txtConfirmDelDt[jIdx], <=intDtFormat%>, 1);   
                 // if(IsBlank(hdConDelDt.value)) return;
                if(hdConDelDt2 != null && allTrim(hdConDelDt.value) == allTrim(hdConDelDt2.value)) return;
                if(hdConDelDt2 != null) hdConDelDt2.value = hdConDelDt.value;

                // ------ Compare With TnA End Date ------------------------------------------
                <%If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) < 2 Then %>
                    objCompareWith = GetValueObj("txtMaxTnAEndDt_"+jIdx);
                    if(objCompareWith != null && !IsBlank(objCompareWith.value)) {
                        jType = compareDateV5(objConDelDt.value, objCompareWith.value, 0);
                        if(jType < 0)
                        { objConDelDt.value = objCompareWith.value; hdConDelDt.value = objConDelDt.value; }
                        objConDelDt.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
                    }
                <%End If %>
                // ---------------------------------------------------------------------------

                // ------ Compare With PO Receipt Date ---------------------------------------
                objCompareWith = GetValueIndexObj("hdPOReceiptDt",jIdx);
                if(objCompareWith != null && !IsBlank(objCompareWith.value)) {
                    jType = compareDateV5(objConDelDt.value, objCompareWith.value, 0);
                    if(jType < 0)
                    { objConDelDt.value = objCompareWith.value; hdConDelDt.value = objConDelDt.value; }
                    objConDelDt.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
                }
                // ---------------------------------------------------------------------------

                // ------ Set Ship Target Date -----------------------------------------------
                objShipDt = GetValueObj("txtShipTargetDt_"+jIdx);
    	        if(!IsBlank(objConDelDt.value) && objShipDt!=null && !objShipDt.readOnly) 
    	        {
     	                intdays = getInteger(GetValue("hdPaddingDays"+jIdx));
    	                objShipDt.value = jsDateAdd(objConDelDt.value, 0-intdays, 0, 0);
                        SetValueIndex("hdShipTargetDt", jIdx, objShipDt.value);
    	                checkShipTargetDt(jIdx);
    	        }
                // ---------------------------------------------------------------------------
    	   }

    	function checkPOETDDate(jIdx)
    	    {
                var intdays=0, objETDDate, hdETDDate, hdETDDate2, objCompareWith ;
                hdETDDate = GetValueObj("hdETDDate");
                hdETDDate2 = GetValueObj("hdETDDate2");

                if(hdETDDate == null) return;
                if(hdETDDate.length == null) jIdx = 0; 
                if(hdETDDate[jIdx] != null) hdETDDate = hdETDDate[jIdx]; 
                if(hdETDDate2 != null && hdETDDate2[jIdx] != null) hdETDDate2 = hdETDDate2[jIdx];

                objETDDate = GetValueObj("txtETDDate_"+jIdx);
                if(objETDDate == null || objETDDate.readOnly) return;
                ValidatingDateField(objETDDate, 0, "hdETDDate", jIdx , 1);
                    // if(IsBlank(hdETDDate.value)) return;
                if(hdETDDate2 != null && allTrim(hdETDDate.value) == allTrim(hdETDDate2.value)) return;
                if(hdETDDate2 != null) hdETDDate2.value = hdETDDate.value;

                // ------ Compare With TnA End Date ------------------------------------------
                <%If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) = 2 Then %>
                    objCompareWith = GetValueObj("txtMaxTnAEndDt_"+jIdx);
                    if(objCompareWith != null && !IsBlank(objCompareWith.value)) {
                        jType = compareDateV5(objETDDate.value, objCompareWith.value, 0);
                        if(jType < 0)
                        { objETDDate.value = objCompareWith.value; hdETDDate.value = objETDDate.value; }
                        objETDDate.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
                    }
                <%End If %>
                // ---------------------------------------------------------------------------

    	    }

        function checkShipTargetDt(jIdx)
    	    {
                var intdays=0, objShipDate, hdShipDate, hdShipDate2, objExFactory ;
                hdShipDate = GetValueObj("hdShipTargetDt");
                hdShipDate2 = GetValueObj("hdShipTargetDt2");

                if(hdShipDate == null) return;
                if(hdShipDate.length == null) jIdx = 0; 
                if(hdShipDate[jIdx] != null) hdShipDate = hdShipDate[jIdx]; 
                if(hdShipDate2 != null && hdShipDate2[jIdx] != null) hdShipDate2 = hdShipDate2[jIdx]; 

                objShipDate = GetValueObj("txtShipTargetDt_"+jIdx);
                if(objShipDate == null || objShipDate.readOnly) return;
                ValidatingDateField(objShipDate, 0, "hdShipTargetDt", jIdx , 1); 
                 // if(IsBlank(hdShipTargetDt.value)) return;
                if(hdShipDate2 != null && allTrim(hdShipDate.value) == allTrim(hdShipDate2.value)) return;
                if(hdShipDate2 != null) hdShipDate2.value = hdShipDate.value;

                // ------ Set Ex Factory Date ------------------------------------------------
                objExFactory = GetValueObj("txtExFactory_"+jIdx);
    	        if(!IsBlank(objShipDate.value) && objExFactory != null && !objExFactory.readOnly) 
    	        {
     	                intdays = getInteger(GetValue("hdShipTermDays"+jIdx));
    	                objExFactory.value = jsDateAdd(objShipDate.value, 0-intdays, 0, 0);
                        SetValueIndex("hdExFactory", jIdx, objExFactory.value);
    	        }
                // ---------------------------------------------------------------------------
    	   }

    	function checkExtendedDt(jIdx)
    	    {   
                var intdays=0, objExtendedDt, hdExtendedDt ;
                hdExtendedDt = GetValueObj("hdExtendedDt");

                if(hdExtendedDt == null) return;
                if(hdExtendedDt.length == null)jIdx = 0; 
                if(hdExtendedDt[jIdx] != null) hdExtendedDt = hdExtendedDt[jIdx]; 

                objExtendedDt = GetValueObj("txtExtendedDt_"+jIdx);
                if(objExtendedDt == null || objExtendedDt.readOnly) return;

                ValidatingDateField(objExtendedDt, 0, "hdExtendedDt", jIdx , 0);  //checkDate(document.Form1.txtExtendedDt[jIdx], <=intDtFormat%>, 0);

                // ------ Compare With Latest Delivery Date ----------------------------------
                jType = compareDateV5(objExtendedDt.value, GetValue("hdLatestDelDt",jIdx), 0);
                if(jType < 0) 
                { objExtendedDt.value = GetValue("hdLatestDelDt",jIdx); hdExtendedDt.value = objExtendedDt.value; }
                objExtendedDt.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
                // ---------------------------------------------------------------------------

                // ------ Compare With Extended Limit ----------------------------------------
                if(jType >= 0)
                {
                    jType = compareDateV5(GetValue("hdMaxExtendedDt",jIdx), objExtendedDt.value, 0);
                    if(jType < 0)
                    { objExtendedDt.value = GetValue("hdMaxExtendedDt",jIdx); hdExtendedDt.value = objExtendedDt.value; }
                    objExtendedDt.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
                }
                // ---------------------------------------------------------------------------
    	    }


        function checkExExFactory(jIdx)
    	    {
                var intdays=0, objExExFactoryDt, hdExExFactoryDt, objExFactoryDt;
                hdExExFactoryDt = GetValueObj("hdExExFactoryDt");

                if(hdExExFactoryDt == null) return;
                if(hdExExFactoryDt.length == null) jIdx = 0; 
                if(hdExExFactoryDt[jIdx]!=null) hdExExFactoryDt = hdExExFactoryDt[jIdx]; 

                objExExFactoryDt = GetValueObj("txtExExFactoryDt_"+jIdx);
                if(objExExFactoryDt == null || objExExFactoryDt.readOnly) return;
                ValidatingDateField(objExExFactoryDt, 0, "hdExExFactoryDt", jIdx , 1);
                
                objExFactoryDt = GetValueObj("txtExFactory_"+jIdx);
                if(objExFactoryDt == null) return;
                jType = compareDateV5(objExExFactoryDt.value, objExFactoryDt.value,0);
                if(jType < 0)
                { objExExFactoryDt.value = objExFactoryDt.value; hdExExFactoryDt.value = objExExFactoryDt.value; }
                objExExFactoryDt.style.fontWeight = ( (jType < 0) ? 'Bold' : '');
    	    }
	//===========================================================//
		
	//===================Check Percentage ALL ===================//
 	   function OnChkPercentageAll(jType)
		    {
                if(document.Form1.chkCommission == null) return;
                
                if(document.Form1.chkCommission.length == null)
                        {
                            if(!document.Form1.chkCommission.disabled)
                                {
                                    document.Form1.chkCommission.checked = document.Form1.chkAllCommission.checked;
                                    OnChkPercentage(0, jType);
                                }
                        }
                    else
                        {
	                        for(i=0;i<document.Form1.chkCommission.length;i++)
	                            {
                                    if(!document.Form1.chkCommission[i].disabled)
                                        {
                                            document.Form1.chkCommission[i].checked = document.Form1.chkAllCommission.checked;
	                                        OnChkPercentage(i, jType);
	                                    }
	                            }
                        }
		    }
	//===========================================================//

	//==== Set Percentage on Hdr Percentage Change ==============//
	    function SetHdrPercentage(dtHdr, dtRow, jType, cbo)
	        {
                if(!IsBlank(dtHdr.value) && (cbo == undefined || GetObjectByID(cbo) == null || GetValueByID(cbo,'vcbo') =='0'))
	                checkPercentage(dtHdr);
	            if(dtRow == null || getNumeric(dtHdr.value) <= 0) return;
	            
	            var i;
	            if(dtRow.length == null) 
                        SetRowPercentage(0, dtRow, dtHdr, jType);
	                else 
	                    {
	                        for(i=0;i<dtRow.length;i++)
	                            SetRowPercentage(i, dtRow, dtHdr, jType);
	                    }
	        }
	//===========================================================//
		
	//==== Get Percentage From Customer & Vendor Master =========//
	    function GetCommissionPercentage()
	        {
	            if(document.Form1.chkCommission == null) return;
	            
	            var i;
	            if(document.Form1.chkCommission.length == null) 
	                    {
                            if(document.Form1.chkCommission.checked && !document.Form1.chkCommission.disabled)
                                {
                                    if(document.Form1.txtCommissionCustomerPage != null && !document.Form1.txtCommissionCustomerPage.readOnly)
                                        document.Form1.txtCommissionCustomerPage.value = POWizard.GetCommissionPage('01', document.Form1.hdCommCustomerID.value, document.Form1.hdCommDeptID.value, document.Form1.hdCommProductID.value).value;
                                    if(document.Form1.txtCommissionVendorPage != null && !document.Form1.txtCommissionVendorPage.readOnly)
                                        document.Form1.txtCommissionVendorPage.value = POWizard.GetCommissionPage('02', document.Form1.hdCommVendorID.value, '', document.Form1.hdCommProductID.value).value;
                                }
	                    }
	                else 
	                    {
	                        for(i=0;i<document.Form1.chkCommission.length;i++)
	                            {
	                                if(document.Form1.chkCommission[i].checked && !document.Form1.chkCommission[i].disabled)
	                                    {
    	                                    if(document.Form1.txtCommissionCustomerPage[i] != null && !document.Form1.txtCommissionCustomerPage[i].readOnly)
    	                                        document.Form1.txtCommissionCustomerPage[i].value = POWizard.GetCommissionPage('01', document.Form1.hdCommCustomerID[i].value, document.Form1.hdCommDeptID[i].value, document.Form1.hdCommProductID[i].value).value;
    	                                    if(document.Form1.txtCommissionVendorPage[i] != null && !document.Form1.txtCommissionVendorPage[i].readOnly)
    	                                        document.Form1.txtCommissionVendorPage[i].value = POWizard.GetCommissionPage('02', document.Form1.hdCommVendorID[i].value, '', document.Form1.hdCommProductID[i].value).value;
    	                                }
	                            }
	                    }
	        }
	//===========================================================//
		
	//==== Set Percentage on Row Checkbox =======================//
	    function OnChkPercentage(jIdx, jType)
	        {
                SetRowPercentage(jIdx, document.Form1.txtCommissionCustomerPage, document.Form1.txtHCommissionCustomerPage, 0);
                SetRowPercentage(jIdx, document.Form1.txtCommissionVendorPage, document.Form1.txtHCommissionVendorPage, 1);
            }
	    function SetRowPercentage(jIdx, dtRow, dtHdr, jType)
	        {
	            if(dtRow == null) return;
	            if(dtRow.length == null) 
	                    {
	                        if(document.Form1.chkCommission.checked && !dtRow.readOnly && !IsBlank(dtHdr.value))
	                            {
	                                dtRow.value = dtHdr.value;
                                     if(document.Form1.hdCboCAmtType == undefined || document.Form1.hdCboCAmtType.value == '0')
                                        checkPercentage(dtRow);
                                    if(document.Form1.hdCboVAmtType == undefined || document.Form1.hdCboVAmtType.value == '0')
                                        checkPercentage(dtRow);
	                            }
                            dtRow.disabled = !document.Form1.chkCommission.checked;
	                    }
	                else 
	                    {
	                        if(document.Form1.chkCommission[jIdx].checked && !dtRow[jIdx].readOnly && !IsBlank(dtHdr.value))
	                            {
	                                dtRow[jIdx].value = dtHdr.value;

                                    if(dtRow[jIdx].id == 'txtCommissionCustomerPage' && (document.Form1.hdCboCAmtType[jIdx] == undefined || document.Form1.hdCboCAmtType[jIdx].value == '0'))
                                        checkPercentage(dtRow[jIdx]);
                                    if(dtRow[jIdx].id == 'txtCommissionVendorPage' && (document.Form1.hdCboVAmtType[jIdx] == undefined || document.Form1.hdCboVAmtType[jIdx].value == '0'))
                                        checkPercentage(dtRow[jIdx]);
	                            }
                            dtRow[jIdx].disabled = !document.Form1.chkCommission[jIdx].checked || dtRow[jIdx].readOnly;
	                    }
	        }

	function SaveCommission()
		{
		    var i, jItemDtlStr='', jFldSep='|' ;
		    if(document.Form1.chkCommission == null) return;
            if(!CheckIfSelected(document.Form1.chkCommission, 'Commission %age')) return;
			
			if(document.Form1.chkCommission.length == null)
				{
					jItemDtlStr = document.Form1.chkCommission.value
			            + jFldSep + ((document.Form1.chkCommission.checked) ? 1 : 0)
			            + jFldSep + document.Form1.txtCommissionCustomerPage.value 
			            + jFldSep + document.Form1.txtCommissionVendorPage.value
                        + jFldSep + document.Form1.hdCboCAmtType.value
                        + jFldSep + document.Form1.hdCboVAmtType.value;
				}
			else
				{
					for(i=0;i<document.Form1.hdDeliveryDt.length;i++)
						{
							jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + document.Form1.chkCommission[i].value
					            + jFldSep + ((document.Form1.chkCommission[i].checked) ? 1 : 0)
					            + jFldSep + document.Form1.txtCommissionCustomerPage[i].value 
					            + jFldSep + document.Form1.txtCommissionVendorPage[i].value
                                + jFldSep + document.Form1.hdCboCAmtType[i].value
                                + jFldSep + document.Form1.hdCboVAmtType[i].value;
					    }
				}
            document.Form1.hdSave.value = jItemDtlStr;
            document.Form1.btnUpCommission.click();
            return;
		}
        
        function ResetCommissionType(checkHeader)
		{
		    var i;
            if(checkHeader == undefined)
                checkHeader = false;
		    if(document.Form1.chkCommission == null) return;
            //if(!CheckIfSelected(document.Form1.chkCommission, 'Commission %age')) return;
			
            if(checkHeader)
            {
                if(document.Form1.CboHCAmtType.options[document.Form1.CboHCAmtType.selectedIndex].value == '0' && !IsBlank(document.Form1.txtHCommissionCustomerPage.value))
                    checkPercentage(document.Form1.txtHCommissionCustomerPage);
                if(document.Form1.CboHVAmtType.options[document.Form1.CboHVAmtType.selectedIndex].value == '0' && !IsBlank(document.Form1.txtHCommissionVendorPage.value))
                    checkPercentage(document.Form1.txtHCommissionVendorPage);
            }

			if(document.Form1.chkCommission.length == null)
			{
                if(document.Form1.chkCommission.checked && checkHeader)
                {
                    if(GetValueByID('CboHCAmtType','vcbo') != '')
                        document.Form1.CboCAmtType.selectedIndex = getNumeric(GetValueByID('CboHCAmtType','cboidx')) - 1;

                    if(GetValueByID('CboHVAmtType','vcbo') != '')
                        document.Form1.CboVAmtType.selectedIndex = getNumeric(GetValueByID('CboHVAmtType','cboidx')) - 1;
                }

                document.Form1.hdCboCAmtType.value = document.Form1.CboCAmtType.options[document.Form1.CboCAmtType.selectedIndex].value;
                document.Form1.hdCboVAmtType.value = document.Form1.CboVAmtType.options[document.Form1.CboVAmtType.selectedIndex].value;

                if(document.Form1.hdCboCAmtType == undefined || document.Form1.hdCboCAmtType.value == '0')
                    checkPercentage(document.Form1.txtCommissionCustomerPage);
                if(document.Form1.hdCboVAmtType == undefined || document.Form1.hdCboVAmtType.value == '0')
                    checkPercentage(document.Form1.txtCommissionVendorPage);
			}
			else
			{
				for(i=0;i<document.Form1.hdDeliveryDt.length;i++)
				{
                    if(document.Form1.chkCommission[i].checked && checkHeader)
                    {
                        if(GetValueByID('CboHCAmtType','vcbo') != '')
                         document.Form1.CboCAmtType[i].selectedIndex = getNumeric(GetValueByID('CboHCAmtType','cboidx')) - 1;

                        if(GetValueByID('CboHVAmtType','vcbo') != '')
                         document.Form1.CboVAmtType[i].selectedIndex = getNumeric(GetValueByID('CboHVAmtType','cboidx')) - 1;
                    }
			    	document.Form1.hdCboCAmtType[i].value = document.Form1.CboCAmtType[i].options[document.Form1.CboCAmtType[i].selectedIndex].value;
                    document.Form1.hdCboVAmtType[i].value = document.Form1.CboVAmtType[i].options[document.Form1.CboVAmtType[i].selectedIndex].value;
                    
                    if(document.Form1.hdCboCAmtType[i] == undefined || document.Form1.hdCboCAmtType[i].value == '0')
                        checkPercentage(document.Form1.txtCommissionCustomerPage[i]);
                    if(document.Form1.hdCboVAmtType[i] == undefined || document.Form1.hdCboVAmtType[i].value == '0')
                        checkPercentage(document.Form1.txtCommissionVendorPage[i]);
			    }
			}
		}
        
        function validateCommission(iIdx, cbo, txt) {
            if(cbo =='C')
                if(document.Form1.hdCboCAmtType[iIdx-1].value == '0' || document.Form1.hdCboCAmtType[iIdx-1].value == '')
                    checkPercentage(txt);
            if(cbo =='V')
                if(document.Form1.hdCboVAmtType[iIdx-1].value == '0' || document.Form1.hdCboVAmtType[iIdx-1].value == '')
                    checkPercentage(txt);
        }
	//===========================================================//
		
	//===================Saving=================================//
	function SaveVoyage()
	    {
            if(!CheckIfSelected(document.Form1.chkVoyage, 'Voyage')) return;
            jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=71&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+GetValueByID('hdVoyageDetails')+'&ReturnField=hdVoyageDetails&PostActionButton=<%=btnUpVoyage.ClientID%>', 'Voyage Details', 1, false, false, 380, 200);

//            // ----- Get Voyage Details --------------------------
//            jVoyageDetails = window.showModalDialog('POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=71&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+document.Form1.hdVoyageDetails.value+'',"windFCR",'dialogWidth:30;dialogHeight:12;scroll:no; resizable:no;edge:sunken;status:no;');
//	        if(jVoyageDetails == null) return;
//            document.Form1.hdVoyageDetails.value= unescape(jVoyageDetails);
//            // ---------------------------------------------------
//                
//            document.Form1.btnUpVoyage.click();
//	        return;
	    }
	//===========================================================//
		
	//===================Revise TnA ============================//

    function SaveReviseTnA()
	{
		if (document.Form1.chkReviseTnA == null) return;

        // ----- Get Extn Remarks ----------------------------
        if(document.Form1.hdRevisedTnAEndDt == null) return;
        var jRevisedTnAEndDt = GetValueByID('hdRevisedTnAEndDt');
        jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=52&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+jRevisedTnAEndDt+'&ReturnField=hdRevisedTnAEndDt&PostActionButton=btnSaveRevisedTnA_OnSelected', 'Revise TnA', 1, false, false, 300, 200);
//        jRevisedTnAEndDt = window.showModalDialog('POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=52&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+document.Form1.hdRevisedTnAEndDt.value+'',"windFCR",'dialogWidth:20;dialogHeight:6;scroll:no; resizable:no;edge:sunken;status:no;');
//	    if(jRevisedTnAEndDt == null) return;
//        document.Form1.hdRevisedTnAEndDt.value= unescape(jRevisedTnAEndDt);
//        // ---------------------------------------------------
    }
    function SaveRevisedTnA_OnSelected() {
		var i, chkCount=0;
	    if (document.Form1.chkReviseTnA.length == null)
	    {
            document.Form1.chkReviseTnA.style.backgroundColor = '';
            if (!document.Form1.chkReviseTnA.disabled && document.Form1.chkReviseTnA.checked) 
            {
                if(compareDateV5(document.Form1.hdRevisedTnAEndDt.value, document.Form1.txtCurrentEndDt.value, 0) <= 0) 
                {
                    document.Form1.chkReviseTnA.style.backgroundColor = 'red';
                    alert('Revised TnA should be later than the earlier TnA End Date, which is ' + document.Form1.txtCurrentEndDt.value);
                    return;
                }
                <%
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) < 2 Then 
                        Response.Write("if(compareDateV5(GetValue('hdTnALatestDelDt'), GetValue('hdRevisedTnAEndDt'), 0) < 0) { " & vbNewLine)
                            Response.Write("document.Form1.chkReviseTnA.style.backgroundColor = 'red';" & vbNewLine)
                            Response.Write("alert('TnA cannot be revised beyond the latest Delivery date, which is ' + document.Form1.hdTnALatestDelDt.value);" & vbNewLine)
                            Response.Write("return;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                    ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) = 2 Then 
                        Response.Write("if(compareDateV5(GetValue('txtETDDate_0'), GetValue('hdRevisedTnAEndDt'), 0) < 0) { " & vbNewLine)
                            Response.Write("document.Form1.chkReviseTnA.style.backgroundColor = 'red';" & vbNewLine)
                            Response.Write("alert('TnA cannot be revised beyond the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) _
                                & " date, which is ' + GetValue('txtETDDate_0'));" & vbNewLine)
                            Response.Write("return;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                    End If
                %>
                chkCount += 1;
            }
		}
		else
		{
	        for (i=0;i<document.Form1.chkReviseTnA.length;i++)
	        {
                document.Form1.chkReviseTnA[i].style.backgroundColor = '';
		        if (!document.Form1.chkReviseTnA[i].disabled && document.Form1.chkReviseTnA[i].checked) 
		        {
                    if(compareDateV5(document.Form1.hdRevisedTnAEndDt.value, document.Form1.txtCurrentEndDt[i].value, 0) <= 0) 
                    {
                        document.Form1.chkReviseTnA[i].style.backgroundColor = 'red';
                        alert('Revised TnA should be later than the earlier TnA End Date, which is ' + document.Form1.txtCurrentEndDt[i].value);
                        return;
                    }

                    <%
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) < 2 Then 
                            Response.Write("if(compareDateV5(GetValue('hdTnALatestDelDt', i), GetValue('hdRevisedTnAEndDt', i), 0) < 0) { " & vbNewLine)
                                Response.Write("document.Form1.chkReviseTnA[i].style.backgroundColor = 'red';" & vbNewLine)
                                Response.Write("alert('TnA cannot be revised beyond the latest Delivery date, which is ' + document.Form1.hdTnALatestDelDt[i].value);" & vbNewLine)
                                Response.Write("return;" & vbNewLine)
                            Response.Write("}" & vbNewLine)
                        ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) = 2 Then 
                            Response.Write("if(compareDateV5(GetValue('txtETDDate_'+i), GetValue('hdRevisedTnAEndDt',i), 0) < 0) { " & vbNewLine)
                                Response.Write("document.Form1.chkReviseTnA[i].style.backgroundColor = 'red';" & vbNewLine)
                                Response.Write("alert('TnA cannot be revised beyond the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) _
                                    & " date, which is ' + GetValue('txtETDDate_'+i));" & vbNewLine)
                                Response.Write("return;" & vbNewLine)
                            Response.Write("}" & vbNewLine)
                        End If
                    %>

		            chkCount += 1;
		        }
		    }
		}
		            
		if(chkCount < 1)
		{
            alert('Select Item first for which the TnA is to be revised');
            return;
        }
               
        document.Form1.btnUpReviseTnA.click();
	    return;
	}
//===========================================================//
		
	//===================Save TnA ==========================//
     function SaveTnA()  {
                // ----- Get TnA Start & End Date --------------------
                if(document.Form1.hdTnAStartDt == null || document.Form1.hdTnAEndDt == null) return;
                var jTnADetails = document.Form1.hdTnAStartDt.value +'!~|'+ document.Form1.hdTnAEndDt.value
                jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=51&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+jTnADetails+'&ReturnField=hdSaveTnA&PostActionButton=btnSaveTnA_OnSelected', 'Generate TnA', 1, false, false, 500, 300); 
//                jTnADetails = window.showModalDialog('POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=51&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+jTnADetails+'',"windFCR",'dialogWidth:36;dialogHeight:18;scroll:yes;resizable:yes;edge:sunken;status:no;');
//                if(jTnADetails == null) return;
//                // ---------------------------------------------------
    }
    function SaveTnA_OnSelected()  {
                var jTnADetails = '', jDateArr;

		        var i, chkCount=0;
                jDateArr = GetValueByID('hdSaveTnA').split('!~|');
                document.Form1.hdTnAStartDt.value= jDateArr[0];
                document.Form1.hdTnAEndDt.value= jDateArr[1];

		        if (document.Form1.chkTnA != null)
		            {
			            if (document.Form1.chkTnA.length == null)
			                    {
                                            document.Form1.chkTnA.style.backgroundColor = 'red';
				                            if (!document.Form1.chkTnA.disabled && document.Form1.chkTnA.checked) 
				                                {
                                                   if(compareDateV5(document.Form1.hdTnALatestDelDt.value, document.Form1.hdTnAEndDt.value,0) < 0) 
                                                        {
                                                            document.Form1.chkTnA.style.backgroundColor = 'red';
                                                            alert('TnA cannot be generated beyond the latest Delivery date, which is ' + document.Form1.hdTnALatestDelDt.value);
                                                            return;
                                                        }
				                                   chkCount += 1;
				                                }
				                }
				            else
				                {
			                        for (i=0;i<document.Form1.chkTnA.length;i++)
			                            {
                                            document.Form1.chkTnA[i].style.backgroundColor = '';
				                            if (!document.Form1.chkTnA[i].disabled && document.Form1.chkTnA[i].checked) 
				                                {
                                                   if(compareDateV5(document.Form1.hdTnALatestDelDt[i].value, document.Form1.hdTnAEndDt.value,0) < 0) 
                                                        {
                                                            document.Form1.chkTnA[i].style.backgroundColor = 'red';
                                                            alert('TnA cannot be generated beyond the latest Delivery date, which is ' + document.Form1.hdTnALatestDelDt[i].value);
                                                            return;
                                                        }
				                                   chkCount += 1;
				                                }
				                        }
				                 }
		            }
		            
		        if(chkCount < 1)
		            {
                        alert('Select Item first for which the TnA is to be generated');
                        return;
                    }

                document.Form1.btnUpTnA.click();
	            return;
	        }
//===========================================================//
		
	//===================Add Activity ==========================//
   function SaveAddActivity()
        {
            if(!CheckIfSelected(document.Form1.chkAddActivity, 'New Activity')) return;

            // ----- Get New Activity Details --------------------
            if(document.Form1.hdActivityDetails == null) return;
            jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=50&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+GetValueByID('hdActivityDetails')+'&ReturnField=hdActivityDetails&PostActionButton=btnAddActivity_OnSelected', 'Add Activity...', 1, false, false, 380, 200);     
            //jActivityDetails = window.showModalDialog('POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=50&POItemHdrRowID=<%=strPOItemHdrRowID%>&ParamInfo='+document.Form1.hdActivityDetails.value+'',"windFCR",'dialogWidth:34;dialogHeight:12;scroll:no; resizable:no;edge:sunken;status:no;');
//            if(jActivityDetails == '') return;
//            document.Form1.hdActivityDetails.value= unescape(jActivityDetails);
            // ---------------------------------------------------
        }
        function AddActivity_OnSelected() {
            var sCompareWith = '', sCompareWithCaption = '', jActivityDetails = '';
		    var i, chkCount=0, arr;
		    arr = document.Form1.hdActivityDetails.value.split('!~|');

            <%
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) < 2 Then 
                    strJSValue = "hdTnALatestDelDt" : Response.Write("sCompareWithCaption = 'Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~22")) & "';" & vbNewLine)
                ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) = 2 Then 
                    strJSValue = "hdTnAPOETDDt" : Response.Write("sCompareWithCaption = '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) & "';" & vbNewLine)
                Else : strJSValue = ""
                End If
            %>

		    if (document.Form1.chkAddActivity.length == null)
	                {
                        document.Form1.chkAddActivity.style.backgroundColor = '';
                        if (!document.Form1.chkAddActivity.disabled && document.Form1.chkAddActivity.checked) 
                        {
                            <%
                                If Trim(strJSValue) <> "" Then Response.Write("sCompareWith = GetValue('" & strJSValue & "');" & vbNewLine)
                                Response.Write("if(!IsBlank(sCompareWith) && compareDateV5(sCompareWith, arr[3], 0) < 0) { " & vbNewLine)
                                Response.Write("    document.Form1.chkAddActivity.style.backgroundColor = 'red';" & vbNewLine)
                                Response.Write("    alert('New Activity Cannot be added beyond the ' + sCompareWithCaption + ', which is ' + sCompareWith);" & vbNewLine)
                                Response.Write("    return;" & vbNewLine)
                                Response.Write("}" & vbNewLine)
                            %>
                            chkCount += 1;
                        }
		            }
		        else
		            {
	                    for (i=0;i<document.Form1.chkAddActivity.length;i++)
	                        {
                                document.Form1.chkAddActivity[i].style.backgroundColor = '';
		                        if (!document.Form1.chkAddActivity[i].disabled && document.Form1.chkAddActivity[i].checked) 
		                        {
                                    <%
                                        If Trim(strJSValue) <> "" Then Response.Write("sCompareWith = GetValue('" & strJSValue & "',i);" & vbNewLine)
                                        Response.Write("if(!IsBlank(sCompareWith) && compareDateV5(sCompareWith, arr[3], 0) < 0) { " & vbNewLine)
                                        Response.Write("    document.Form1.chkAddActivity[i].style.backgroundColor = 'red';" & vbNewLine)
                                        Response.Write("    alert('New Activity Cannot be added beyond the ' + sCompareWithCaption + ', which is ' + sCompareWith);" & vbNewLine)
                                        Response.Write("    return;" & vbNewLine)
                                        Response.Write("}" & vbNewLine)
                                    %>
		                            chkCount += 1;
		                        }
		                    }
		                }

		        if(chkCount < 1)
		        {
                    alert('Select Item first for which the activity is to be added revised');
                    return;
                }
               

            document.Form1.btnUpAddActivity.click();
            return;
        }
        //===========================================================//
		
	//===================Saving=================================//
	function SaveDeliveryDates()
		{
		  var i, jItemDtlStr='', jFldSep='|' ;
          if(!CheckIfSelected(document.Form1.chkDate, 'Delivery Dates')) return;

          var hdDelDt = GetValueObj("hdDeliveryDt");
		  if(hdDelDt == null) return;
			
		  if(hdDelDt.length == null)
				{
					jItemDtlStr = GetValue("chkDate")
			            + jFldSep + ((GetValueCheckbox("chkDate")) ? 1 : 0)
			            + jFldSep + GetValue("hdDeliveryDt")
			            + jFldSep + GetValue("hdConfirmDelDt")
			            + jFldSep + GetValue("hdExFactory")
			            + jFldSep + GetValue("hdETDDate")
			            + jFldSep + GetValue("hdInDCDate")
			            + jFldSep + GetValue("hdInStoreDate")
			            + jFldSep + GetValue("hdShipTargetDt");
				}
			else
				{
					for(i=0;i<hdDelDt.length;i++)
						{
							jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + GetValue("chkDate",i)
					            + jFldSep + ((GetValueCheckbox("chkDate",i)) ? 1 : 0)
                                + jFldSep + GetValue("hdDeliveryDt",i)
			                    + jFldSep + GetValue("hdConfirmDelDt",i)
			                    + jFldSep + GetValue("hdExFactory",i)
			                    + jFldSep + GetValue("hdETDDate",i)
			                    + jFldSep + GetValue("hdInDCDate",i)
			                    + jFldSep + GetValue("hdInStoreDate",i)
			                    + jFldSep + GetValue("hdShipTargetDt",i);
					    }
				}
                SetValue("hdSave",jItemDtlStr);
                ClickServerSideButton("btnUpDeliveryDates");
                return;
		}
	//===========================================================//
	//=================== Extend=================================//
	function SaveExtention()
	        {
		        var i, jItemDtlStr='', jFldSep='|', hdExtendedDt, objExtendedDt, objExExFacDt;
                if(!CheckIfSelected(GetValueObj("chkExtension"), 'Delivery Extensions')) return;
		        
                hdExtendedDt = GetValueObj("hdExtendedDt");
		        if(hdExtendedDt == null) return;
    			
			    if(hdExtendedDt.length == null)
				    {
                        objExtendedDt = GetValueObj("txtExtendedDt_0");
                        objExExFacDt = GetValueObj("txtExExFactoryDt_0");
                        if(objExtendedDt== null || objExExFacDt == null) return;

				        if(document.Form1.chkExtension.checked)
				            {
				                if(IsBlank(objExtendedDt.value))
                                {
				                    objExtendedDt.value = GetValue("hdLatestDelDt");
                                    hdExtendedDt.value = objExtendedDt.value;
                                }

                                if(IsBlank(objExExFacDt.value))
                                {
				                    objExExFacDt.value = objExtendedDt.value;
                                    SetValue("hdExExFactoryDt",objExExFacDt.value);
                                }
                                jType1 = compareDateV5(objExtendedDt.value, GetValue("hdLatestDelDt"), 0);
                                jType2 = compareDateV5(objExExFacDt.value, GetValue("txtExFactory_0"), 0);
                                if(jType1 <= 0 && jType2 <= 0)
                                    {
                                        alert('Please extend atleast one of the dates, either delivery date or ex-factory date.');
                                        objExtendedDt.focus();
                                        return;
                                    }
				            }
					    jItemDtlStr = GetValue("chkExtension")
			                + jFldSep + ((GetValueCheckbox("chkExtension")) ? 1 : 0)
			                + jFldSep + hdExtendedDt.value 
			                + jFldSep + GetValue("hdLatestDelDt") 
			                + jFldSep + GetValue("hdExExFactoryDt")
			                + jFldSep + GetValue("hdExFactory");
				    }
			    else
				    {
					    for(i=0;i<document.Form1.hdExtendedDt.length;i++)
						    {
                                objExtendedDt = GetValueObj("txtExtendedDt_" + i);
                                objExExFacDt = GetValueObj("txtExExFactoryDt_"+i);
                                if(objExtendedDt== null || objExExFacDt == null) continue;
						        if(document.Form1.chkExtension[i].checked)
						            {
						                if(IsBlank(objExtendedDt.value))
                                        {
						                    objExtendedDt.value = GetValue("hdLatestDelDt",i);
                                            objExtendedDt.value = hdExtendedDt[i].value;
                                        }

						                if(IsBlank(objExExFacDt.value))
                                        {
						                    objExExFacDt.value = objExtendedDt.value;
                                            SetValueIndex("hdExExFactoryDt", i, objExExFacDt.value);
                                        }
                                        
                                        jType1 = compareDateV5(objExtendedDt.value, GetValue("hdLatestDelDt", i), 0);
                                        jType2 = compareDateV5(objExExFacDt.value, GetValue("txtExFactory_"+ i ), 0);
                                        
                                        if(jType1 <= 0 && jType2 <= 0)
                                            {
                                                alert('Please extend atleast one of the dates, either delivery date or ex-factory date.');
                                                objExtendedDt.focus();
                                                return;
                                            }
						            }
            
							    jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					                + GetValue("chkExtension", i)
					                + jFldSep + ((GetValueCheckbox("chkExtension",i)) ? 1 : 0)
                                    + jFldSep + hdExtendedDt[i].value 
			                        + jFldSep + GetValue("hdLatestDelDt", i) 
			                        + jFldSep + GetValue("hdExExFactoryDt", i)
			                        + jFldSep + GetValue("hdExFactory", i);
					        }
				    }
                    SetValue("hdSave",jItemDtlStr);

                // ----- Get Extn Remarks ----------------------------
                jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=92&POItemHdrRowID=<%=strPOItemHdrRowID%>&ReturnField=hdExtnRemarks&PostActionButton=<%=btnUpExtend.ClientID%>', 'Revise TnA', 1, false, false, 300, 220);
//                var jExtnRemarks = '';
//                jExtnRemarks = window.showModalDialog('POWizardPrompt.aspx?OptionID=<%=strOptionID%>&EntryMode=92&POItemHdrRowID=<%=strPOItemHdrRowID%>',"windFCR",'dialogWidth:30;dialogHeight:16;scroll:no; resizable:no;edge:sunken;status:no;');
//	            if(jExtnRemarks == null) return;
//                document.Form1.hdExtnRemarks.value= unescape(jExtnRemarks);
//                // ---------------------------------------------------
//                document.Form1.btnUpExtend.click();
//	            return;
	        }	//===========================================================//
	//===================Delete=================================//
 	   function OnChkAll(chkHdr, objChk)
		    {
                if(objChk == null) return;
                
                if(objChk.length == null)
                        {
                            if(!objChk.disabled) objChk.checked = chkHdr;
                        }
                    else
                        {
	                        for(i=0;i<objChk.length;i++)
	                            {
                                    if(!objChk[i].disabled) objChk[i].checked = chkHdr;
	                            }
                        }
		    }
    function CheckIfSelected(objChk, jOptName)
		{
		    var i, chkCount=0;
		    if (objChk == null) return false;
			if (objChk.length == null)
			        {
				        if (!objChk.disabled && objChk.checked) return true;
				    }
				else
				    {
			            for (i=0;i<objChk.length;i++)
				            if (!objChk[i].disabled && objChk[i].checked) return true;
				     }
            alert('Select Item first from where the '+ jOptName + ' needs to be updated');
            return false;
		    }
	//===========================================================//
	
	//================Call Form=================================//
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
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302016000", "301016000")%>&POItemRowID="+jRowID+"");
            				break;
            		case 'EXDLY':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemDlyExtn.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&POSetRowID="+jRowID+"");
            				break;
				    default :
                            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }	
        function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T");  //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
    
    //==========================================================//
	//===================Others=================================//
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                <tr class='GroupHead' height='20'>
                    <td colspan='5'>&nbsp;<%=IIf(blnAcrossPOForSKU, "Item", strPOTypeDescr) %> Wizard</td>
                    <td align='right'>
                        <input id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose' />&nbsp;
                    </td>
                </tr>
                <%
                    DisplayContextHeader()
                %>
	        </table> 
            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                <%
                    DisplayDetails()
                
                Response.Write("<tr>")
                    Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
                    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                           & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                           & " href='javascript:RestoreFormContent()' class='questext'>Restore Hidden Components</a>")
                    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                    Response.Write("</td>")
                    Response.Write("<td name ='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                        & " style='display: " & IIf(intExShowDeliveryDates = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='" & IIf(Not blnShowCommercialInfo,5,9) &"' align='right' class='BorderRightSilver'>&nbsp;")
                        If btnUpDeliveryDates.Visible Then Response.Write("<input type='button' name='btnUpDeliveryDatesJS' id='btnUpDeliveryDatesJS' value='Update' class='InputButtonBorder XXSmall' onclick='javascript:SaveDeliveryDates()' />&nbsp;")
                    Response.Write("</td>")
                    
                    Response.Write("<td name='exHdrExtensions' id='exHdrExtensions' " _
                        & " style='display: " & IIf(intExShowExtensions = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='4' align='right' class='BorderRightSilver'>&nbsp;")
                        If btnUpExtend.Visible Then Response.Write("<input type='button' name='btnUpExtendJS' id='btnUpExtendJS' value='Extend Now...' class='InputButtonBorder XXSmall' onclick='javascript:SaveExtention()' />&nbsp;")
                    Response.Write("</td>")
                    
                    If blnCommission Then 
                        Response.Write("<td name='exHdrCommission' id='exHdrCommission' " _
                            & " style='display: " & IIf(intExShowCommission = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " colspan='3' align='right' class='BorderRightSilver'>&nbsp;")
                        If btnUpCommission.Visible Then Response.Write("<input type='button' name='btnUpCommissionJS' id='btnUpCommissionJS' value='Update' class='InputButtonBorder XXSmall' onclick='javascript:SaveCommission()' />&nbsp;")
                        Response.Write("</td>")
                    End If 
                    
                    Response.Write("<td name='exHdrVoyage' id='exHdrVoyage' " _
                         & " style='display: " & IIf(intExShowVoyage = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                         & " colspan='5' align='right' class='BorderRightSilver'>&nbsp;")
                        If btnUpVoyage.Visible Then Response.Write("<input type='button' name='btnUpVoyageJS' id='btnUpVoyageJS' value='Update...' class='InputButtonBorder XXSmall' onclick='javascript:SaveVoyage()' />&nbsp;")
                    Response.Write("</td>")
                    
                    Response.Write("<td colspan='1' align='left' class='BorderRightSilver'>&nbsp;</td>")
                    Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                        & " style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='3' align='right' class='BorderRight'>&nbsp;")
                        If btnUpTnA.Visible Then Response.Write("<input type='button' name='btnUpTnAJS' id='btnUpTnAJS' value='Generate...' class='InputButtonBorder XXSmall' onclick='javascript:SaveTnA()' />&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                        & " style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='1' align='left' class='BorderRight'>&nbsp;")
                        If btnUpAddActivity.Visible Then Response.Write("<input type='button' name='btnUpAddActivityJS' id='btnUpAddActivityJS' value='Add...' class='InputButtonBorder XXSmall' onclick='javascript:SaveAddActivity()' />&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                        & " style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='2' align='left' class='BorderRightSilver'>&nbsp;")
                        If btnUpReviseTnA.Visible Then Response.Write("<input type='button' name='btnUpReviseTnAJS' id='btnUpReviseTnAJS' value='Revise...' class='InputButtonBorder XXSmall' onclick='javascript:SaveReviseTnA()' />&nbsp;")
                    Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                    Response.Write("<td colspan='5' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    Response.Write("<td name ='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                        & " style='display: " & IIf(intExShowDeliveryDates = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='9' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    Response.Write("<td name='exHdrExtensions' id='exHdrExtensions' " _
                        & " style='display: " & IIf(intExShowExtensions = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='4' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    If blnCommission Then
                        Response.Write("<td name='exHdrCommission' id='exHdrCommission' " _
                            & " style='display: " & IIf(intExShowCommission = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " colspan='3' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    End If
                    Response.Write("<td name='exHdrVoyage' id='exHdrVoyage' " _
                        & " style='display: " & IIf(intExShowVoyage = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='5' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    Response.Write("<td colspan='1' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                        & " style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " colspan='7' class='BorderTopSilver FourPX'>&nbsp;</td>")
                    Response.Write("<tr>")
            %>	        
            </table> 
            <asp:label id='lblErrorMsg' Runat='server' Font-Bold='False' Font-Size='X-Small' ForeColor='Red'></asp:label>
            <div style="display: none">
                <input id="btnUpDeliveryDates" name="btnUpDeliveryDates" type="button" value="Update" runat="server" />
                <input id="btnUpExtend" name="btnUpExtend" type="button" value="Extend Now" runat="server" />
                <input id="btnUpCommission" name="btnUpCommission" type="button" value="Update" runat="server" />
                <input id="btnUpVoyage" name="btnUpVoyage" type="button" value="Voyage" runat="server" />

                <input id="btnUpTnA" name="btnUpTnA" type="button" value="Generate TnA..." runat="server" />
                <input id="btnUpAddActivity" name="btnUpAddActivity" type="submit" value="Add..." runat="server" />
	            <input id="btnUpReviseTnA" name="btnUpReviseTnA" type="button" value="Revise TnA..." runat="server" />
	        </div>
            <%
                Dim strValue As String
                Response.Write("<input type='hidden' name='hdSave' id='hdSave' />")
                Response.Write("<input type='hidden' name='hdExtnRemarks' id='hdExtnRemarks' />")
                
                If dtPODtl.Rows.Count > 0 Then
                    strValue = dtPODtl.Rows(0).Item("ShipModeID") _
                        & "!~|" & dtPODtl.Rows(0).Item("PortofLoading") _
                        & "!~|" & dtPODtl.Rows(0).Item("PortofLoadingID") _
                        & "!~|" & dtPODtl.Rows(0).Item("PortofDischarge") _
                        & "!~|" & dtPODtl.Rows(0).Item("PortofDischargeID") _
                        & "!~|" & dtPODtl.Rows(0).Item("Destination")
                    Response.Write("<input type='hidden' id='hdVoyageDetails' name='hdVoyageDetails' value='" & Replace(strValue, "'", "&#39;") & "' />")
                End If

                strValue = strNewActivityDs & "!~|" & strNewActivityID & "!~|" & "" & "!~|" & strReviseTnAEndDate & "!~|" & strStartDate & "!~|" & intNewActivityType
                Response.Write("<input type='hidden' id='hdActivityDetails' name='hdActivityDetails' value='" & Replace(strValue, "'", "&#39;") & "' />")

                Response.Write("<input type='hidden' id='hdTnAStartDt' name='hdTnAStartDt' value='" & strStartDate & "' />")
                Response.Write("<input type='hidden' id='hdTnAEndDt' name='hdTnAEndDt' value='" & strEndDate & "' />")
                Response.Write("<input type='hidden' id='hdSaveTnA' name='hdSaveTnA' value='' />")

                Response.Write("<input type='hidden' id='hdRevisedTnAEndDt' name='hdRevisedTnAEndDt' value='" & strReviseTnAEndDate & "' />")
                
                Response.Write("<input type='button' id='btnAddActivity_OnSelected' name='btnAddActivity_OnSelected' onclick='AddActivity_OnSelected()' style='display:none'  />")
                Response.Write("<input type='button' id='btnSaveTnA_OnSelected' name='btnSaveTnA_OnSelected' onclick='SaveTnA_OnSelected()' style='display:none'  />")
                Response.Write("<input type='button' id='btnSaveRevisedTnA_OnSelected' name='btnSaveRevisedTnA_OnSelected' onclick='SaveRevisedTnA_OnSelected()' style='display:none'  />")

                %>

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
            <!-- -------------------------------------------------------------------------- -->
        </form>
	</body>
</html>
