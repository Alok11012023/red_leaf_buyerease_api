<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionEntry" CodeFile="InspectionEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat ="server">
    <script type="text/javascript" language="javascript">

    // ========= Size Break-up =================================================================================
    function ShowShipToSizeBreakup(jPOItemDtlID, jAct)
        {
            var objTRSzRow, objTDSzHd, objSzAvailQty;
            objTRSzRow = eval('document.all.trSzRow'+jPOItemDtlID);
            objTDSzHd = eval('document.all.tdSzHd'+jPOItemDtlID);
            objSzAvailQty = eval('document.Form1.txtSzAvailableQty'+jPOItemDtlID);

            if(objTRSzRow== null) return;
            if(jAct < 0) jAct = objTRSzRow.style.display == 'none' ? 1 : 0;
            objTRSzRow.style.display = jAct > 0 ? '' : 'none';
            if(objTDSzHd != null)
                    objTDSzHd.style.backgroundColor = jAct > 0 ? 'silver' : 'transparent';

            if(objSzAvailQty != null && jAct > 0) {
                    if(objSzAvailQty.length == null) objSzAvailQty.focus();
                        else objSzAvailQty[0].focus();
                }
        }

function CheckSizeQty(jPOItemDtlID, jSzIdx, jPOIdx, jType)
	    {
	        var jAutoFillAcceptedQty = 0, jTSzAvailQty=0, jTSzAcceptQty=0;
            if(document.Form1.chkAutoFillAcceptedQty != null && document.Form1.chkAutoFillAcceptedQty.checked)
                jAutoFillAcceptedQty = 1;
	        
            var objSzAvailQty, objSzAcceptQty, objSzOrderQty, objSzInspTDQty;
            objSzAvailQty = eval('document.Form1.txtSzAvailableQty'+jPOItemDtlID);
            objSzAcceptQty = eval('document.Form1.txtSzAcceptedQty'+jPOItemDtlID);
            objSzOrderQty = eval('document.Form1.txtSzOrderQty'+jPOItemDtlID);
            objSzInspTDQty = eval('document.Form1.txtSzInspEarlier'+jPOItemDtlID);

	        if(objSzAvailQty == null) return;

	        if(objSzAvailQty.length == null)
	            {
                    objSzAvailQty.value = getNumeric(objSzAvailQty.value);
	                if(jAutoFillAcceptedQty==1)
	                    objSzAcceptQty.value = getNumeric(objSzAvailQty.value);
	                else objSzAcceptQty.value = getNumeric(objSzAcceptQty.value);

                    jTSzAvailQty += getNumeric(objSzAvailQty.value);
                    jTSzAcceptQty += getNumeric(objSzAcceptQty.value);

                    objSzAvailQty.style.color = (getNumeric(objSzAvailQty.value) > getNumeric(objSzOrderQty.value) - getNumeric(objSzInspTDQty.value)) ? 'red' : '';
                    objSzAcceptQty.style.color= (getNumeric(objSzAcceptQty.value) > getNumeric(objSzAvailQty.value)) ? 'red' : '';
                }
            else
                {   
                    objSzAvailQty[jSzIdx].value = getNumeric(objSzAvailQty[jSzIdx].value);
	                if(jAutoFillAcceptedQty==1)
	                    objSzAcceptQty[jSzIdx].value = getNumeric(objSzAvailQty[jSzIdx].value);
	                else objSzAcceptQty[jSzIdx].value = getNumeric(objSzAcceptQty[jSzIdx].value);

                    objSzAvailQty[jSzIdx].style.color = (getNumeric(objSzAvailQty[jSzIdx].value) > getNumeric(objSzOrderQty[jSzIdx].value) - getNumeric(objSzInspTDQty[jSzIdx].value)) ? 'red' : '';
                    objSzAcceptQty[jSzIdx].style.color= (getNumeric(objSzAcceptQty[jSzIdx].value) > getNumeric(objSzAvailQty[jSzIdx].value)) ? 'red' : '';

                    for(i=0;i<objSzAvailQty.length;i++) {
                        jTSzAvailQty += getNumeric(objSzAvailQty[i].value);
                        jTSzAcceptQty += getNumeric(objSzAcceptQty[i].value);
                    }
                }

           if(document.Form1.txtAvailableQty != null) {
               if(document.Form1.txtAvailableQty.length == null) {
                        document.Form1.txtAvailableQty.value = jTSzAvailQty;
                        document.Form1.txtAcceptedQty.value = jTSzAcceptQty;
                        CalcBalToInspectQty(0);
                        if(jType==0) CalculateTotalAvailableQty(document.Form1.txtAvailableQty);
                            else CalculateTotalAcceptedQty(document.Form1.txtAcceptedQty);
                    }     
                else {
                        document.Form1.txtAvailableQty[jPOIdx].value = jTSzAvailQty;
                        document.Form1.txtAcceptedQty[jPOIdx].value = jTSzAcceptQty;
                        CalcBalToInspectQty(jPOIdx);
                        if(jType==0) CalculateTotalAvailableQty(document.Form1.txtAvailableQty[jPOIdx]);
                            else CalculateTotalAcceptedQty(document.Form1.txtAcceptedQty[jPOIdx]);
                     }
            }
	    }

	function CalcBalToInspectQty(jIdx)
		{
		    var jBalToInspec=0;
		    if(document.Form1.txtBalToInspectQty == null) return;
               if(document.Form1.txtBalToInspectQty.length == null) {
                        jBalToInspec = document.Form1.hdOrderQty.value - document.Form1.hdEarlierInspected.value - document.Form1.txtAcceptedQty.value;
                        document.Form1.txtBalToInspectQty.value = (jBalToInspec>0 ? jBalToInspec : '');
                        document.Form1.txtBalToInspectQty.style.color = (getNumeric(document.Form1.txtBalToInspectQty.value) > 0 && !document.Form1.chkFurtherInspectionReqd.checked) ? 'red' : '';
                    }
                else {
                        jBalToInspec = document.Form1.hdOrderQty[jIdx].value - document.Form1.hdEarlierInspected[jIdx].value - document.Form1.txtAcceptedQty[jIdx].value;
                        document.Form1.txtBalToInspectQty[jIdx].value = (jBalToInspec>0 ? jBalToInspec : '');
                        document.Form1.txtBalToInspectQty[jIdx].style.color = (getNumeric(document.Form1.txtBalToInspectQty[jIdx].value) > 0 && !document.Form1.chkFurtherInspectionReqd[jIdx].checked) ? 'red' : '';
                     }
	    }

	function OpenSizeBreakup(jActivityID, jPOItemHdrID, jPOItemDtlID, QRItemDtlID, jIdx)
		    {
		        if(document.Form1.hdSizeWiseQty == null) return;
		        var jSizeWiseBreakup = '', jAutoFillAcceptedQty = 0;
		        if(document.Form1.hdSizeWiseQty.length == null)
		                {
		                    jSizeWiseBreakup = document.Form1.hdSizeWiseQty.value;
		                    jIdx = -1;
		                }
		            else
		                {
		                    jSizeWiseBreakup = document.Form1.hdSizeWiseQty[jIdx].value;
		                }
                if(document.Form1.chkAutoFillAcceptedQty != null && document.Form1.chkAutoFillAcceptedQty.checked)
                    jAutoFillAcceptedQty = 1;

	            //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/QRPOItemSizeEntry.aspx?OptionID=<%=strOptionID%>&POItemHdrRowID="+jPOItemHdrID+"&POItemDtlRowID="+jPOItemDtlID+"&QRPODtlRowID="+QRItemDtlID+"&ActivityID="+jActivityID+"&AutoFillAcceptedQty="+jAutoFillAcceptedQty+"&Index="+jIdx+"&SizeWiseBreakup="+jSizeWiseBreakup+"&OpenMode=0&Mode=<%=intMode%>","_blank","toolbar=no, status=yes, scrollbars");
	        }          
    function AutoFillField(chkVal, objFillFld, objFillFrom, execFx)
	        {
	            if (objFillFld == null || objFillFrom == null) return;

	            if (objFillFld.length == null)
	                    {
                            if(chkVal) objFillFld.value = objFillFrom.value;
                            if(execFx == 2 && (document.Form1.hdSizeBreakUP.value == 1 || document.Form1.hdShipToBreakUP.value == 1)) {
	                                            objFillFld.readOnly = true;
	                                            SetSzAcceptedQtyField(chkVal, document.Form1.hdPOItemDtlRowID.value);
	                                        }
	                                    else objFillFld.readOnly = chkVal;
	                        if(execFx == 2) CalcBalToInspectQty(0);
	                    }
	                else
	                    {
	                        for(i=0;i<objFillFld.length;i++)
	                            {
	                                // document.Form1.hdSizeBreakUP[i].value
	                                if(chkVal) objFillFld[i].value = objFillFrom[i].value;
	                                if(execFx == 2 && (document.Form1.hdSizeBreakUP[i].value == 1 || document.Form1.hdShipToBreakUP[i].value == 1)) {
	                                            objFillFld[i].readOnly = true;
	                                            SetSzAcceptedQtyField(chkVal, document.Form1.hdPOItemDtlRowID[i].value);
	                                        }
	                                    else objFillFld[i].readOnly = chkVal;
	                                if(execFx == 2) CalcBalToInspectQty(i);
	                            }
	                    }
                switch (execFx) {
                        case 0: 
                                if(document.Form1.txtInspectedQty != null)
                                    CalculateTotalInspectedQty(document.Form1.txtInspectedQty);
                                break;
                        case 1: 
                                if(document.Form1.txtCartonsInspected != null)
                                    CalculateTotalCartonsInspected(document.Form1.txtCartonsInspected);
                                break;
                        default:
                                CalculateTotalAcceptedQty(document.Form1.txtAcceptedQty);
                                break;
                    }
	        }
	function SetSzAcceptedQtyField(chkVal, jPOItemDtlID)
	    {
            var objFillFrom, objFillFld;
            objFillFrom = eval('document.Form1.txtSzAvailableQty'+jPOItemDtlID);
            objFillFld = eval('document.Form1.txtSzAcceptedQty'+jPOItemDtlID);

            if (objFillFld == null || objFillFrom == null) return;

            if (objFillFld.length == null)
                    {
                        if(chkVal) objFillFld.value = objFillFrom.value;
                        objFillFld.readOnly = chkVal;
                    }
                else
                    {
                        for(ijk=0;ijk<objFillFld.length;ijk++)
                            {
                                if(chkVal) objFillFld[ijk].value = objFillFrom[ijk].value;
                                objFillFld[ijk].readOnly = chkVal;
                            }
                    }
	    }

    function ShowQty()
	        {
	           if (document.Form1.txtAvailableQty == null || IsBlank(document.Form1.txtParam.value)) return;

	           var arr = document.Form1.txtParam.value.split("|");
	           var jIdx = getNumeric(arr[2]);
	           var objSetFocus, objAvailableQty;
	           document.Form1.txtParam.value = '';

	           if (document.Form1.txtAvailableQty.length == null) 
	                {
	                    document.Form1.txtAvailableQty.value = getNumeric(arr[0]);
	                    document.Form1.txtAcceptedQty.value = getNumeric(arr[1]);
	                    objAvailableQty = document.Form1.txtAvailableQty;
	                    objSetFocus = document.Form1.txtInspectedQty;
	                    CalcBalToInspectQty(0);
	                }
	           else
	                {
	                    document.Form1.txtAvailableQty[jIdx].value = getNumeric(arr[0]);
	                    document.Form1.txtAcceptedQty[jIdx].value = getNumeric(arr[1]);
	                    objAvailableQty = document.Form1.txtAvailableQty[jIdx];
	                    objSetFocus = document.Form1.txtInspectedQty[jIdx];
	                    CalcBalToInspectQty(jIdx);
	                }
	           CalculateTotalAvailableQty(objAvailableQty);
	           objSetFocus.focus();
	        }
    // ========= End - Size Break-up ===========================================================================

    // ========= Get Sample Size Descr, Qty, and Major & Minor Defects Allowed =================================
        function ChangeAQLFormula(jValue)
            {
                if (document.Form1.rdAQLFormula != null) { document.Form1.rdAQLFormula[jValue].checked  = true; }
                document.Form1.hdAQLFormula.value = jValue; 

                // Show Sample Size Code at the desired level
                if (document.Form1.txtItemSampleSizeCodeDescr == null) return;

                document.Form1.txtSampleSizeCodeDescr.style.visibility = ( (jValue == 1) ? 'hidden' : '' );

                if(document.Form1.txtCriticalDefectsAllowed != null) document.Form1.txtCriticalDefectsAllowed.style.visibility = ( (jValue == 1) ? 'hidden' : '' );
                if(document.Form1.txtMajorDefectsAllowed != null) document.Form1.txtMajorDefectsAllowed.style.visibility = ( (jValue == 1) ? 'hidden' : '' );
                if(document.Form1.txtMinorDefectsAllowed != null) document.Form1.txtMinorDefectsAllowed.style.visibility = ( (jValue == 1) ? 'hidden' : '' );

                if(document.Form1.txtTotalCritical != null) document.Form1.txtTotalCritical.style.visibility = ( (jValue == 1) ? 'hidden' : '' );
                if(document.Form1.txtTotalMajor != null) document.Form1.txtTotalMajor.style.visibility = ( (jValue == 1) ? 'hidden' : '' );
                if(document.Form1.txtTotalMinor != null) document.Form1.txtTotalMinor.style.visibility = ( (jValue == 1) ? 'hidden' : '' );

                if (document.Form1.txtItemSampleSizeCodeDescr.length == null)
    				    {
                            document.Form1.txtItemSampleSizeCodeDescr.style.visibility = ( (jValue == 1) ? '' : 'hidden' );
				        }
				    else
				        {	
				            for (I=0; I < document.Form1.txtToInspectQty.length; I++)
					            {	
                                    document.Form1.txtItemSampleSizeCodeDescr[I].style.visibility = ( (jValue == 1) ? '' : 'hidden' );
        					    }
		    		    }
		        GetSampleSizeQty();
            }
    // ========= Called on Available Qty Change Or OnChange of IL, QL (Major) & QL (Minor) =====================
		function GetSampleSizeQty()
			{
			    if(document.Form1.cboInspectionLvl == null || document.Form1.txtTotalAvailableQty == null || document.Form1.cboQLMajor == null || document.Form1.cboQLMinor == null) return;

			    if(document.Form1.hdAQLFormula.value < 1) 
			            GetSampleSizeQty0();
			        else if(document.Form1.hdAQLFormula.value < 2) GetSampleSizeQty1();
            }

		function GetSampleSizeQty0()
			{

                var jReturnValue = InspectionEntry.GetQRSampleSizeAndDefects(document.Form1.cboInspectionLvl.value, getNumeric(document.Form1.txtTotalAvailableQty.value), document.Form1.cboQLMajor.value, document.Form1.cboQLMinor.value);
                if(jReturnValue == null || jReturnValue.value == null) return;

				arr = jReturnValue.value.split('|');
				document.Form1.txtSampleSizeCodeDescr.value = arr[0];
				if(arr.length>1) document.Form1.hdSampleCodeID.value = arr[1];
				if(arr.length>2) document.Form1.txtSampleSizeCodeQty.value = arr[2];
				if(arr.length>3 && document.Form1.txtMajorDefectsAllowed != null) document.Form1.txtMajorDefectsAllowed.value = arr[3];
				if(arr.length>4 && document.Form1.txtMinorDefectsAllowed != null) document.Form1.txtMinorDefectsAllowed.value = arr[4];
				if(arr.length>5 && document.Form1.txtCriticalDefectsAllowed != null) document.Form1.txtCriticalDefectsAllowed.value = arr[5];

				CalculateToInspectQty();
				CalculateToInspectCartons();
                CalculateTotalDefects();
			}
		function GetSampleSizeQty1()
			{
			    var jReturnValue, jTotalToInspectQty = 0, jTotalToInspectCartons = 0, jToInspectCartons = 0;
			    var objInspectedQty, objCartonsInspected = null; 

                if (document.Form1.txtItemSampleSizeCodeDescr.length == null)
    				    {
	                        objInspectedQty = document.Form1.txtInspectedQty;
                            objCartonsInspected = document.Form1.txtCartonsInspected;

			                // Calculate Qty To Inspect
                            jReturnValue = InspectionEntry.GetQRSampleSizeAndDefects(document.Form1.cboInspectionLvl.value, getNumeric(document.Form1.txtAvailableQty.value), document.Form1.cboQLMajor.value, document.Form1.cboQLMinor.value);
            				arr = jReturnValue.value.split('|');
		                    document.Form1.txtItemSampleSizeCodeDescr.value = arr[0];
		                    if(arr.length>1) document.Form1.hdItemSampleCodeID.value = arr[1];
		                    if(arr.length>2) document.Form1.txtToInspectQty.value = arr[2];
		                    if(arr.length>3 && document.Form1.hdItemMajorDefectsAllowed != null) document.Form1.hdItemMajorDefectsAllowed.value = arr[3];
		                    if(arr.length>4 && document.Form1.hdItemMinorDefectsAllowed != null) document.Form1.hdItemMinorDefectsAllowed.value = arr[4];
				            if(arr.length>5 && document.Form1.hdItemCriticalDefectsAllowed != null) document.Form1.hdItemCriticalDefectsAllowed.value = arr[5];

                            jTotalToInspectQty = eval(document.Form1.txtToInspectQty.value) ;
			                if(document.Form1.chkAutoFillQty.checked)
			                    document.Form1.txtInspectedQty.value = document.Form1.txtToInspectQty.value;

			                // Calculate Cartons To Inspect
			                    if(document.Form1.txtToInspectCartons != null) {
                                    jToInspectCartons = 0;
                                    switch (<%=int2InspectCartons %>)
                                    {
                                        case 0:         // Square root of To-Inspect-Qty
                                            jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtToInspectQty.value));
                                            break;
                                        case 1:         // Square Root of Available-Cartons
                                            jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtCartonsPacked.value));
                                            break;
                                        case 3:         // Double of Square Root of Available-Cartons
                                            jToInspectCartons = 2 * Math.sqrt(getNumeric(document.Form1.txtCartonsPacked.value));
                                            break;
                                        case 2:         // (To-Inspect Qty) * (Cartons Packed) / (Available QTY)
                                            if(getNumeric(document.Form1.txtTotalAvailableQty.value) > 0)
                                                jToInspectCartons = getNumeric(document.Form1.txtToInspectQty.value) * getNumeric(document.Form1.txtCartonsPacked.value) / getNumeric(document.Form1.txtAvailableQty.value);
                                            break;
                                    }
                                    document.Form1.txtToInspectCartons.value = Math.round(jToInspectCartons);

                                    jTotalToInspectCartons = eval(document.Form1.txtToInspectCartons.value) ;
    			                    if(document.Form1.chkAutoFillCarton.checked && document.Form1.txtToInspectCartons != null && document.Form1.txtCartonsInspected != null)
	                                    document.Form1.txtCartonsInspected.value = document.Form1.txtToInspectCartons.value;
                                }

			                // Show Defects Allowed
			                if(document.Form1.txtAncMajorDefect != null && document.Form1.hdItemMajorDefect != null && document.Form1.hdItemMajorDefectsAllowed != null) {
		                            document.Form1.txtAncMajorDefect.value = getInteger(document.Form1.hdItemMajorDefect.value) +'/'+ getInteger(document.Form1.hdItemMajorDefectsAllowed.value);
		                            document.Form1.txtAncMajorDefect.style.color = (getInteger(document.Form1.hdItemMajorDefect.value) > getInteger(document.Form1.hdItemMajorDefectsAllowed.value) ? '#ef5518' : '');
		                        }
		                    if(document.Form1.txtAncMinorDefect != null && document.Form1.hdItemMinorDefect != null && document.Form1.hdItemMinorDefectsAllowed != null) {
		                            document.Form1.txtAncMinorDefect.value = getInteger(document.Form1.hdItemMinorDefect.value) +'/'+ getInteger(document.Form1.hdItemMinorDefectsAllowed.value);
		                            document.Form1.txtAncMinorDefect.style.color = (getInteger(document.Form1.hdItemMinorDefect.value) > getInteger(document.Form1.hdItemMinorDefectsAllowed.value) ? '#ef5518' : '');
		                        }
				        }
				    else
				        {	
	                        objInspectedQty = document.Form1.txtInspectedQty[0];
                            if(document.Form1.txtCartonsInspected != null) objCartonsInspected = document.Form1.txtCartonsInspected[0];
				            for (I=0; I < document.Form1.txtToInspectQty.length; I++)
					            {	
			                        // Calculate Qty To Inspect
                                    jReturnValue = InspectionEntry.GetQRSampleSizeAndDefects(document.Form1.cboInspectionLvl.value, getNumeric(document.Form1.txtAvailableQty[I].value), document.Form1.cboQLMajor.value, document.Form1.cboQLMinor.value);
                    				arr = jReturnValue.value.split('|');
				                    document.Form1.txtItemSampleSizeCodeDescr[I].value = arr[0];
				                    if(arr.length>1) document.Form1.hdItemSampleCodeID[I].value = arr[1];
				                    if(arr.length>2) document.Form1.txtToInspectQty[I].value = arr[2];
				                    if(arr.length>3 && document.Form1.hdItemMajorDefectsAllowed != null && document.Form1.hdItemMajorDefectsAllowed[I] != null) document.Form1.hdItemMajorDefectsAllowed[I].value = arr[3];
				                    if(arr.length>4 && document.Form1.hdItemMinorDefectsAllowed != null && document.Form1.hdItemMinorDefectsAllowed[I] != null) document.Form1.hdItemMinorDefectsAllowed[I].value = arr[4];
				                    if(arr.length>5 && document.Form1.hdItemCriticalDefectsAllowed != null && document.Form1.hdItemCriticalDefectsAllowed[I] != null) document.Form1.hdItemCriticalDefectsAllowed[I].value = arr[5];

	                                jTotalToInspectQty += eval(document.Form1.txtToInspectQty[I].value) ;
			                        if(document.Form1.chkAutoFillQty.checked)
			                            document.Form1.txtInspectedQty[I].value = document.Form1.txtToInspectQty[I].value;

			                        // Calculate Cartons To Inspect
		                            if(document.Form1.txtToInspectCartons != null && document.Form1.txtToInspectCartons[I] != null) {

                                            jToInspectCartons = 0;
                                            switch (<%=int2InspectCartons %>)
                                            {
                                                case 0:         // Square root of To-Inspect-Qty
                                                    jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtToInspectQty[I].value));
                                                    break;
                                                case 1:         // Square Root of Available-Cartons
                                                    jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtCartonsPacked[I].value));
                                                    break;
                                                case 3:         // Double of Square Root of Available-Cartons
                                                    jToInspectCartons = 2 * Math.sqrt(getNumeric(document.Form1.txtCartonsPacked[I].value));
                                                    break;
                                                case 2:         // (To-Inspect Qty) * (Cartons Packed) / (Available QTY)
                                                    if(getNumeric(document.Form1.txtTotalAvailableQty.value) > 0)
                                                        jToInspectCartons = getNumeric(document.Form1.txtToInspectQty[I].value) * getNumeric(document.Form1.txtCartonsPacked[I].value) / getNumeric(document.Form1.txtAvailableQty[I].value);
                                                    break;
                                            }
                                            document.Form1.txtToInspectCartons[I].value = Math.round(jToInspectCartons);

                                            jTotalToInspectCartons += eval(document.Form1.txtToInspectCartons[I].value) ;

            			                    if(document.Form1.chkAutoFillCarton.checked && document.Form1.txtToInspectCartons != null && document.Form1.txtToInspectCartons[I] != null && document.Form1.txtCartonsInspected != null && document.Form1.txtCartonsInspected[I] != null)
			                                    document.Form1.txtCartonsInspected[I].value = document.Form1.txtToInspectCartons[I].value;
                                        }

        			                // Show Defects Allowed
        			                if(document.Form1.txtAncMajorDefect != null && document.Form1.txtAncMajorDefect[I] != null && document.Form1.hdItemMajorDefect != null && document.Form1.hdItemMajorDefect[I] != null && document.Form1.hdItemMajorDefectsAllowed != null && document.Form1.hdItemMajorDefectsAllowed[I] != null) {
				                            document.Form1.txtAncMajorDefect[I].value = getInteger(document.Form1.hdItemMajorDefect[I].value) +'/'+ getInteger(document.Form1.hdItemMajorDefectsAllowed[I].value);
		                                    document.Form1.txtAncMajorDefect[I].style.color = (getInteger(document.Form1.hdItemMajorDefect[I].value) > getInteger(document.Form1.hdItemMajorDefectsAllowed[I].value) ? '#ef5518' : '');
		                                }
		                            if(document.Form1.txtAncMinorDefect != null && document.Form1.txtAncMinorDefect[I] != null && document.Form1.hdItemMinorDefect!= null && document.Form1.hdItemMinorDefect[I] != null && document.Form1.hdItemMinorDefectsAllowed != null && document.Form1.hdItemMinorDefectsAllowed[I] != null) {
				                            document.Form1.txtAncMinorDefect[I].value = getInteger(document.Form1.hdItemMinorDefect[I].value) +'/'+ getInteger(document.Form1.hdItemMinorDefectsAllowed[I].value);
				                            document.Form1.txtAncMinorDefect[I].style.color = (getInteger(document.Form1.hdItemMinorDefect[I].value) > getInteger(document.Form1.hdItemMinorDefectsAllowed[I].value) ? '#ef5518' : '');
				                        }

        					    }
		    		    }

    		    document.Form1.txtSampleSizeCodeQty.value = jTotalToInspectQty;
	            CalculateTotalInspectedQty(objInspectedQty);

                if(document.Form1.txtTotalToInspectCartons != null)
    		        document.Form1.txtTotalToInspectCartons.value = jTotalToInspectCartons;

                if(objCartonsInspected != null) CalculateTotalCartonsInspected(objCartonsInspected);

			}
    // ========= End - Sample Size Help ========================================================================

  	function checkAllFurtherInspectionReqd(Value2Set)
		{
            if(document.Form1.chkFurtherInspectionReqd == null || document.Form1.hdFurtherInspectionReqd == null) return;

			var I ;		
			if (document.Form1.hdFurtherInspectionReqd.length == undefined)
			    {
				    document.Form1.chkFurtherInspectionReqd.checked = Value2Set;
			        document.Form1.hdFurtherInspectionReqd.value = ( (Value2Set) ? 1 : 0);
				}
			else					
				for (I=0; I < document.Form1.hdFurtherInspectionReqd.length; I++)
				    {
					    document.Form1.chkFurtherInspectionReqd[I].checked = Value2Set;
    			        document.Form1.hdFurtherInspectionReqd[I].value = ( (Value2Set) ? 1 : 0);
					}
		}

    function SetFurtherInspectionReqd(jIdx)
        {
            if(document.Form1.chkFurtherInspectionReqd == null || document.Form1.hdFurtherInspectionReqd == null) return;
             if (document.Form1.chkFurtherInspectionReqd.length == null)
    			    document.Form1.hdFurtherInspectionReqd.value = ( (document.Form1.chkFurtherInspectionReqd.checked) ? 1 : 0);
				else
    			    document.Form1.hdFurtherInspectionReqd[jIdx].value = ( (document.Form1.chkFurtherInspectionReqd[jIdx].checked) ? 1 : 0);
        }
    //========================End=========================================
    // ========= Calculations for PO Item Details ==============================================================
    function CalculateToInspectQty()
        {
            var jToInspectQty = 0, jTotalToInspectQty = 0;
            if(document.Form1.txtSampleSizeCodeDescr == null || document.Form1.txtSampleSizeCodeQty == null || document.Form1.txtToInspectQty == null || document.Form1.txtTotalAvailableQty == null || document.Form1.txtAvailableQty == null || document.Form1.txtInspectedQty == null) return;
          
             if (document.Form1.txtToInspectQty.length == null)
    				{
	    			    document.Form1.txtToInspectQty.value = getNumeric(document.Form1.txtSampleSizeCodeQty.value);
			            if(document.Form1.chkAutoFillQty.checked)
			                document.Form1.txtInspectedQty.value = document.Form1.txtToInspectQty.value;
			            CalculateTotalInspectedQty(document.Form1.txtInspectedQty);
				    }
				else
				    {	
				        for (I=0; I < document.Form1.txtToInspectQty.length; I++)
					        {	if(I < document.Form1.txtToInspectQty.length-1) {
					                    if(getNumeric(document.Form1.txtTotalAvailableQty.value) > 0)
					                            jToInspectQty = ( getNumeric(document.Form1.txtSampleSizeCodeQty.value) * getNumeric(document.Form1.txtAvailableQty[I].value) ) / getNumeric(document.Form1.txtTotalAvailableQty.value);
					                        else jToInspectQty = 0
					                    jToInspectQty = Math.round(jToInspectQty);
					                }
					                else {
					                        jToInspectQty = getNumeric(document.Form1.txtSampleSizeCodeQty.value) - jTotalToInspectQty;
					                    }
					            jTotalToInspectQty += jToInspectQty
			                    document.Form1.txtToInspectQty[I].value = jToInspectQty;
					            if(document.Form1.chkAutoFillQty.checked)
					                document.Form1.txtInspectedQty[I].value = document.Form1.txtToInspectQty[I].value;
        					}
			            CalculateTotalInspectedQty(document.Form1.txtInspectedQty[0]);
		    		}
				
        }

    function CalculateToInspectCartons()
        {
            var jToInspectCartons = 0;
            if(document.Form1.txtToInspectCartons == null || document.Form1.txtCartonsPacked == null || document.Form1.txtTotalCartonsPacked == null || document.Form1.txtTotalToInspectCartons == null) return;

            switch (<%=int2InspectCartons %>)
            {
                case 0:         // Square root of To-Inspect-Qty
                    jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtSampleSizeCodeQty.value));
                    break;
                case 1:         // Square Root of Available-Cartons
                    jToInspectCartons = Math.sqrt(getNumeric(document.Form1.txtTotalCartonsPacked.value));
                    break;
                case 3:         // Double of Square Root of Available-Cartons
                    jToInspectCartons = 2 * Math.sqrt(getNumeric(document.Form1.txtTotalCartonsPacked.value));
                    break;
                case 2:         // (To-Inspect Qty) * (Cartons Packed) / (Available QTY)
                    if(getNumeric(document.Form1.txtTotalAvailableQty.value) > 0)
                        jToInspectCartons = getNumeric(document.Form1.txtSampleSizeCodeQty.value) * getNumeric(document.Form1.txtTotalCartonsPacked.value) / getNumeric(document.Form1.txtTotalAvailableQty.value);
                    break;
            }
            document.Form1.txtTotalToInspectCartons.value = Math.round(jToInspectCartons);

			jToInspectCartons = 0;
             if (document.Form1.txtToInspectCartons.length == null)
				    {
				        document.Form1.txtToInspectCartons.value = getInteger(document.Form1.txtTotalToInspectCartons.value);
			            if(document.Form1.chkAutoFillCarton.checked)
			                document.Form1.txtCartonsInspected.value = document.Form1.txtToInspectCartons.value;
			            if(document.Form1.txtCartonsInspected != null)
			                CalculateTotalCartonsInspected(document.Form1.txtCartonsInspected);
				    }
			    else
			        {	
				        for (I=0; I < document.Form1.txtToInspectCartons.length; I++)
					        {	
					            if(getInteger(document.Form1.txtTotalCartonsPacked.value) > 0)
					                    jToInspectCartons = ( getInteger(document.Form1.txtTotalToInspectCartons.value) * getInteger(document.Form1.txtCartonsPacked[I].value) ) / getInteger(document.Form1.txtTotalCartonsPacked.value);
					                else jToInspectCartons = 0;
					            document.Form1.txtToInspectCartons[I].value = Math.round(jToInspectCartons);
    			                if(document.Form1.chkAutoFillCarton.checked)
	    		                    document.Form1.txtCartonsInspected[I].value = document.Form1.txtToInspectCartons[I].value;
					        }
			            if(document.Form1.txtCartonsInspected != null && document.Form1.txtCartonsInspected[0] != null)
			                CalculateTotalCartonsInspected(document.Form1.txtCartonsInspected[0]);
				    }				
        }

      function CalculateTotalAvailableQty(obj)
        {
            checkMoney(obj,0);
            var jTotalAvailableQty = 0;//CalcArrayTotal(document.Form1.txtAvailableQty);
            if(document.Form1.txtAcceptedQty.length == null) 
                 {
	                    document.Form1.txtAvailableQty.style.color = ( (eval(document.Form1.txtAvailableQty.value) > (eval(document.Form1.hdOrderQty.value)-eval(document.Form1.hdEarlierInspected.value))) ? '#ef5518' : '#000000');
			            jTotalAvailableQty = document.Form1.txtAvailableQty.value
	                    if(document.Form1.chkAutoFillAcceptedQty.checked) {
	                            document.Form1.txtAcceptedQty.value = document.Form1.txtAvailableQty.value;
	                            CalcBalToInspectQty(0);
	                        }
                   }
             else
            {
	                for(i=0;i<document.Form1.txtAvailableQty.length;i++)
		                {
                           document.Form1.txtAvailableQty[i].style.color = ( (eval(document.Form1.txtAvailableQty[i].value) > (eval(document.Form1.hdOrderQty[i].value)-eval(document.Form1.hdEarlierInspected[i].value))) ? "#ef5518" : '#000000');
	                        jTotalAvailableQty += eval(document.Form1.txtAvailableQty[i].value) ;
	                        if(document.Form1.chkAutoFillAcceptedQty.checked) {
	                                document.Form1.txtAcceptedQty[i].value = document.Form1.txtAvailableQty[i].value;
	                                CalcBalToInspectQty(i);
	                            }
		                }
			  }
            document.Form1.txtTotalAvailableQty.value = getNumeric(jTotalAvailableQty);
			GetSampleSizeQty();
			CalculateTotalAcceptedQty(document.Form1.txtAcceptedQty)
        }

      function CalculateTotalInspectedQty(obj)
        {
            checkMoney(obj,0);
        //    var jTotalInspectedQty = CalcArrayTotal(document.Form1.txtInspectedQty);
             var jTotalInspectedQty=0
                     
                 if(document.Form1.txtInspectedQty.length == null) 
                        {
                            document.Form1.txtInspectedQty.style.color = ( (eval(document.Form1.txtInspectedQty.value) < eval(document.Form1.txtToInspectQty.value)) ? '#ef5518' : '#000000' );
			                jTotalInspectedQty = document.Form1.txtInspectedQty.value
                        }
                  else
                       {
			                for(i=0;i<document.Form1.txtInspectedQty.length;i++)
				                {
				                    document.Form1.txtInspectedQty[i].style.color = ( (eval(document.Form1.txtInspectedQty[i].value) < eval(document.Form1.txtToInspectQty[i].value)) ? '#ef5518' : '#000000' );
			                        jTotalInspectedQty += eval(document.Form1.txtInspectedQty[i].value) ;
				                }
				         }
				         
		        document.Form1.txtTotalInspectedQty.value = getNumeric(jTotalInspectedQty);                  
        }

      function CalculateTotalCartonsPacked(obj)
        {
            checkInteger(obj,0);
            var jTotalCartonsPacked = CalcArrayTotal(document.Form1.txtCartonsPacked);
            document.Form1.txtTotalCartonsPacked.value = getInteger(jTotalCartonsPacked);
            if (document.Form1.txtTotalCartonsPacked.value == getInteger(document.Form1.txtTotalCartonsPacked.value))
                {
                    obj.style.color='#000000';
                }
            CalculateToInspectCartons();
        }

      function CalculateTotalCartonsInspected(obj)
        {
            if(obj == null || document.Form1.txtCartonsInspected == null) return;
            checkInteger(obj,0);
         //   var jTotalCartonsInspected = CalcArrayTotal(document.Form1.txtCartonsInspected);
          var jTotalCartonsInspected =0
             if(document.Form1.txtCartonsInspected.length == null) 
                        {
                            if(document.Form1.txtToInspectCartons != null) 
                                document.Form1.txtCartonsInspected.style.color = ( (eval(document.Form1.txtCartonsInspected.value) < eval(document.Form1.txtToInspectCartons.value)) ? '#ef5518' : '#000000' );
			                jTotalCartonsInspected = document.Form1.txtCartonsInspected.value
                        }
                 else
                       {
			                for(i=0;i<document.Form1.txtCartonsInspected.length;i++)
				                {
				                    if(document.Form1.txtToInspectCartons != null && document.Form1.txtToInspectCartons[i] != null) 
				                        document.Form1.txtCartonsInspected[i].style.color = ( (eval(document.Form1.txtCartonsInspected[i].value) < eval(document.Form1.txtToInspectCartons[i].value)) ? '#ef5518' : '#000000' );
			                        jTotalCartonsInspected += eval(document.Form1.txtCartonsInspected[i].value) ;
				                }
				         }
                    document.Form1.txtTotalInspectedCartons.value = getInteger(jTotalCartonsInspected);
        }

      function CalculateTotalAcceptedQty(obj)
        {   
            checkMoney(obj,0);
            var jTotalAcceptedQty =0 // CalcArrayTotal(document.Form1.txtAcceptedQty);
                 if(document.Form1.txtAcceptedQty.length == null) 
                        {
                            document.Form1.txtAcceptedQty.style.color = ( (eval(document.Form1.txtAcceptedQty.value) > eval(document.Form1.txtAvailableQty.value)) ? '#ef5518' : '#000000' );
			                jTotalAcceptedQty = document.Form1.txtAcceptedQty.value
                        }
                  else
                       {
			                for(i=0;i<document.Form1.txtAcceptedQty.length;i++)
				                {
				                    document.Form1.txtAcceptedQty[i].style.color = ( (eval(document.Form1.txtAcceptedQty[i].value) > eval(document.Form1.txtAvailableQty[i].value)) ? '#ef5518' : '#000000' );
			                        jTotalAcceptedQty += eval(document.Form1.txtAcceptedQty[i].value) ;
				                }
				         }
            document.Form1.txtTotalAcceptedQty.value = getNumeric(jTotalAcceptedQty);
        }

      function CalculateTotalDefects()
        {
             var jTotalCritical=0, jTotalMajor=0, jTotalMinor=0;
             if(document.Form1.hdItemCriticalDefect == null) return;
                 if(document.Form1.hdItemCriticalDefect.length == null) 
                        {
	                         document.Form1.txtAncCriticalDefect.value = document.Form1.hdItemCriticalDefect.value
	                         document.Form1.txtAncCriticalDefect.style.color = '#000000';
	                         jTotalCritical += eval(document.Form1.hdItemCriticalDefect.value);

	                         document.Form1.txtAncMajorDefect.value = document.Form1.hdItemMajorDefect.value
	                         document.Form1.txtAncMajorDefect.style.color = '#000000';
	                         jTotalMajor += eval(document.Form1.hdItemMajorDefect.value);

	                         document.Form1.txtAncMinorDefect.value = document.Form1.hdItemMinorDefect.value
	                         document.Form1.txtAncMinorDefect.style.color = '#000000';
	                         jTotalMinor += eval(document.Form1.hdItemMinorDefect.value);
                        }
                  else
                       {
			                for(i=0;i<document.Form1.hdItemCriticalDefect.length;i++)
				                {
			                         document.Form1.txtAncCriticalDefect[i].value = document.Form1.hdItemCriticalDefect[i].value;
			                         document.Form1.txtAncCriticalDefect[i].style.color = '#000000';
			                         jTotalCritical += eval(document.Form1.hdItemCriticalDefect[i].value);

			                         document.Form1.txtAncMajorDefect[i].value = document.Form1.hdItemMajorDefect[i].value;
			                         document.Form1.txtAncMajorDefect[i].style.color = '#000000';
			                         jTotalMajor += eval(document.Form1.hdItemMajorDefect[i].value);

			                         document.Form1.txtAncMinorDefect[i].value = document.Form1.hdItemMinorDefect[i].value;
			                         document.Form1.txtAncMinorDefect[i].style.color = '#000000';
			                         jTotalMinor += eval(document.Form1.hdItemMinorDefect[i].value);
				                }
				         }

		        document.Form1.txtTotalCritical.value = getInteger(jTotalCritical);                  
		        document.Form1.txtTotalCritical.style.color = (getInteger(jTotalCritical) > getInteger(document.Form1.txtCriticalDefectsAllowed.value) ? '#ef5518' : '');
		        document.Form1.txtTotalMajor.value = getInteger(jTotalMajor);                  
		        document.Form1.txtTotalMajor.style.color = (getInteger(jTotalMajor) > getInteger(document.Form1.txtMajorDefectsAllowed.value) ? '#ef5518' : '');
		        document.Form1.txtTotalMinor.value = getInteger(jTotalMinor);                  
		        document.Form1.txtTotalMinor.style.color = (getInteger(jTotalMinor) > getInteger(document.Form1.txtMinorDefectsAllowed.value) ? '#ef5518' : '');
        }

    // ========= End - Calculations for PO Item Details ========================================================

    // ========= Save Funcitons ================================================================================
//		function CallSubmitButton() { callSubmit(); }	    
		function callSubmit() {
            var oTxt;

            oTxt = GetObjectByID('hdCustomerID');    
            if(oTxt != null && IsBlank(oTxt.value)) 
            { alert('Please specify Customer!'); return; }

            oTxt = GetObjectByID('hdVendorID');    
            if(oTxt != null && IsBlank(oTxt.value)) 
            { alert('Please specify Vendor!'); return; }

		        //Checking for any deviation from the prescribed value
		          if(document.Form1.cboStatus != null) 
			        {
			            var strPlanStatus='00', AlertReqdForStatus = '--40--45--50--', TnAEndDateForStatus = '--10--30--';			            
		                strPlanStatus = document.Form1.cboStatus.value;
                        // --- If Accepted, check deviation ---------------------------------------------------
		                if(document.Form1.hdRefresh.value != '1' && AlertReqdForStatus.indexOf(strPlanStatus) >= 0 )
		                 {
			                if(!CheckDeviation()) return;
    		             }
                        // --- If Making a Plan, ask and change to Plan Ready ---------------------------------
		                if(document.Form1.hdRefresh.value != '1' && strPlanStatus == '00')
		                 {
			                if(confirm("Do you want to make the status as 'PLAN READY'") )
                                {
			                    document.Form1.cboStatus.value = '10';
                                strPlanStatus = '10';
                                }
    		             }
                        // --- If Plan Ready / Feed, check TnA Dates ------------------------------------------
		                if(document.Form1.hdRefresh.value != '1' && TnAEndDateForStatus.indexOf(strPlanStatus) >= 0 )
		                 {
			                if(!CheckPOTnAEndDate()) return;
    		             }
    		        }

			    // -- Check if Accepted Qty is ZERO ------------------
			    var ZeroAcceptedQty = false;
			    if(document.Form1.txtAcceptedQty != null)
			        {
                        if(document.Form1.txtAcceptedQty.length == null)
                                {
                                    if(getNumeric(document.Form1.txtAcceptedQty.value) <= 0) ZeroAcceptedQty = true;
                                }
                            else
                                {
			                        for(i=0;i<document.Form1.txtAcceptedQty.length && !ZeroAcceptedQty;i++)
                                        if(getNumeric(document.Form1.txtAcceptedQty[i].value) <= 0) ZeroAcceptedQty = true;
                                }
			        }

			    // -- Check if Any comments --------------------------
			    var AcceptedStatus = '--40--45--50--'; CommentsReqdForStatus = '', strStatus='00';
                CommentsReqdForStatus = '--20--45--50--60--62--65--' + ( ZeroAcceptedQty ? '40--' : '');
                var hasComment = QRInspectionComments_HasComments();

			     if(document.Form1.cboStatus != null) 
			        {
			            strStatus = document.Form1.cboStatus.value;
                        if(AcceptedStatus.indexOf(strStatus) >= 0 && ZeroAcceptedQty) 
                            {
                                if( !confirm('SKUs are being accepted with ZERO Qty\n\nPlease confirm?') ) return;
                            }

			             if( CommentsReqdForStatus.indexOf(strStatus) >= 0 && !hasComment)
			                {
		                        alert("Please specify the reason Why is Inspection " + document.Form1.cboStatus[document.Form1.cboStatus.selectedIndex].text + ( ZeroAcceptedQty ? ' with ZERO as Accepted Qty' : '') + "?");
		                        if(document.Form1.txtDescr == null) QRInspectionComments_AddComments(2);
		                            else if(document.Form1.txtDescr.length == null)  document.Form1.txtDescr.focus();
		                                    else document.Form1.txtDescr[0].focus();
		                       return;
			                }
			        }
              
            if(!QRInspectionComments_SaveComments()) return;

            if(!ChangePOQAStatus()) return;
		    // ---------------------------------------------------

            SetAttributeByID('<%=btnSubmit.ClientID%>','','click','');
		}
        
        //--------For Opening POQAStatus Change Dialog Box-------------------------------------
		function ChangePOQAStatus() {
            var oNew, sOld, arr;
            oNew = GetObjectByID('<%=cboPOQAStatus.ClientID %>');
            sOld = GetValueByID('hdPOQAStatusID');
            if(oNew == null) return true;
            if (allTrim(oNew.value) == allTrim(sOld)) return true;

            arr = GetValueByID('hdChangeReason').split('|');
            jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=365&OptionID=<%=strOptionID%>&CancelID='+arr[0]+'&CancelDs='+(arr.length > 1 ? arr[1] : 0)+'&ReturnField=hdChangeReason&PostActionButton=<%=btnSubmit.ClientID %>', 'Specify Reason...', 1, false, false, 400, 300);
            return false;
        } 
		//--------------------------------------------------------------------------------------

        //-- Checking for any deviation -------------------------------------------
        function CheckDeviation()
            {
                var f = document.Form1
                var strDeviationString="",strDeviationString2="",strDeviationString3="",strDeviationString4="";
                var strDeviationString5="",strDeviationString6="",strDeviationString7="", strDeviationString8="", strDeviationString9="";
                var intPOStatus=0;

                if(f.txtAvailableQty !=null && f.txtInspectedQty != null && f.hdOrderQty !=null && f.hdEarlierInspected != null && f.txtToInspectQty!=null && f.txtAcceptedQty != null && f.hdTarget != null)
                    {
                         if(f.txtAcceptedQty.length == null) 
                                {
			                        if(eval(f.txtAvailableQty.value) > (eval(f.hdOrderQty.value)-eval(f.hdEarlierInspected.value)))
			                           strDeviationString = 'Available quantity is more than PO Quantity.\n';

                                    if(eval(f.txtInspectedQty.value) < eval(f.txtToInspectQty.value))
                                        strDeviationString2 = 'Quantity inspected is less than the quantity that was required to be Inspected.\n';

                                    if(f.txtCartonsInspected != null && f.txtToInspectCartons != null && eval(f.txtCartonsInspected.value) < eval(f.txtToInspectCartons.value))
                                        strDeviationString3 = 'Cartons inspected are less than cartons that were required to be Inspected.\n';

			                        if(eval(f.txtAcceptedQty.value) > eval(f.txtAvailableQty.value))
				                        strDeviationString4 = 'Accepted quantity is more than Available quantity.\n';

	                                if(eval(f.txtBalToInspectQty.value) > 0 && !f.chkFurtherInspectionReqd.checked)
		                                strDeviationString9 = 'The item has balance to Inspect, though Further Inspection Required is not checked.\n';

                                    if(eval(f.hdTarget.value)==1)
			                            strDeviationString8 = 'There are activities planned earlier than <%=dtHdr.Rows(0).Item("Activity")%> Inspection, which are yet not completed.\n'
                                            + 'Please note the target dates in respective PO marked in red.\n' ;

	                                if(eval(f.hdPOStatus.value)>0) intPOStatus = eval(f.hdPOStatus.value);
                                }
                            else
                                {
    	                            for(i=0;i<f.txtAvailableQty.length;i++)
	    	                            {
		                                    if(eval(f.txtAvailableQty[i].value) > (eval(f.hdOrderQty[i].value)-eval(f.hdEarlierInspected[i].value)))
			                                   strDeviationString = 'Available quantity is more than PO Quantity.\n';

	                                        if(eval(f.txtInspectedQty[i].value) < eval(f.txtToInspectQty[i].value))
                                                strDeviationString2 = 'Quantity inspected is less than the quantity that was required to be Inspected.\n';

                                            if(f.txtCartonsInspected != null && f.txtCartonsInspected[i] != null && f.txtToInspectCartons != null && f.txtToInspectCartons[i] != null && eval(f.txtCartonsInspected[i].value) < eval(f.txtToInspectCartons[i].value))
                                                strDeviationString3 = 'Cartons inspected are less than cartons that were required to be Inspected.\n';

			                                if(eval(f.txtAcceptedQty[i].value) > eval(f.txtAvailableQty[i].value))
				                                strDeviationString4 = 'Accepted quantity is more than Available quantity.\n';

			                                if(eval(f.txtBalToInspectQty[i].value) > 0 && !f.chkFurtherInspectionReqd[i].checked)
				                                strDeviationString9 = 'The item has balance to Inspect, though Further Inspection Required is not checked.\n';

			                                if(eval(f.hdTarget[i].value)==1)
			                                    strDeviationString8 = 'There are activities planned earlier than <%=dtHdr.Rows(0).Item("Activity")%> Inspection, which are yet not completed.\n'
                                                    + 'Please note the target dates in respective PO marked in red.\n' ;

			                                if(eval(f.hdPOStatus[i].value)>0) intPOStatus = eval(f.hdPOStatus[i].value);
			                            }
	                            }
			          }
        		strDeviationString5 = CheckDeviationInDeviation();
                //                if(f.txtTotalMinor != null && f.txtTotalMajor != null && f.txtTotalCritical != null && f.txtCriticalDefectsAllowed != null && f.txtMajorDefectsAllowed != null && f.txtMinorDefectsAllowed != null)
                //		              {
                //                        if(eval(f.txtTotalCritical.value) > eval(f.txtCriticalDefectsAllowed.value))
                //                            strDeviationString5 = 'Pieces having Critical Defects are more than Allowed Pieces.\n';

                //                        if(eval(f.txtTotalMajor.value) > eval(f.txtMajorDefectsAllowed.value))
                //                            strDeviationString6 = 'Pieces having Major Defects are more than Allowed Pieces.\n';
                //        			    
                //                        if(eval(f.txtTotalMinor.value) > eval(f.txtMinorDefectsAllowed.value))
                //                            strDeviationString7 = 'Pieces having Minor Defects are more than Allowed Pieces.\n';
                //		              }
                    
                if( !IsBlank(strDeviationString8) )
		              {
		                  strDeviationString8 +='\nYou are requested to either revise these activities or update the respective Status(es).';
		                  alert(strDeviationString8);
		                  return false;
		              }

                if( intPOStatus > 0 )
		              {
		                  strDeviationString = 'The inspection report has item(s) marked in red, which are are '
		                    + ( (intPOStatus==65) ? 'Closed' : ( (intPOStatus==50) ? 'Cancelled' : 'On Hold' ) )
		                    + '\n\nYou are requested to contact the respective merchandiser(s) before accepting the report.';
		                  alert(strDeviationString);
		                  return false;
		              }

                strDeviationString = strDeviationString + strDeviationString2 + strDeviationString3 
		            + strDeviationString4 + strDeviationString5 + strDeviationString6 + strDeviationString7 + strDeviationString9;

                if( !IsBlank(strDeviationString) )
                    {
                        strDeviationString +='\nDo you still want to continue?';
                        return confirm(strDeviationString);
                    }
                return true;
            }

        function CheckDeviationInDeviation()
              {
                var f = document.Form1, strDeviationStr='';
                var jCritical=false, jMajor=false, jMinor=false;
                if(f.txtTotalMinor == null || f.txtTotalMajor == null || f.txtTotalCritical == null || f.txtCriticalDefectsAllowed == null || f.txtMajorDefectsAllowed == null || f.txtMinorDefectsAllowed == null)
                    return strDeviationStr;

                if(f.hdAQLFormula == null || f.hdAQLFormula.value == 0)
                        {
                            if(getInteger(f.txtTotalCritical.value) > getInteger(f.txtCriticalDefectsAllowed.value)) jCritical = true;
                            if(getInteger(f.txtTotalMajor.value) > getInteger(f.txtMajorDefectsAllowed.value)) jMajor = true;
                            if(getInteger(f.txtTotalMinor.value) > getInteger(f.txtMinorDefectsAllowed.value)) jMinor = true;
                        }
                    else if (f.hdAQLFormula.value == 1)
                        {
			                if(document.Form1.txtAcceptedQty != null)
			                    {
                                    if(document.Form1.txtAcceptedQty.length == null)
                                            {
                                                        if(getInteger(f.hdItemCriticalDefect.value) > getInteger(f.hdItemCriticalDefectsAllowed.value)) jCritical = true;
                                                        if(getInteger(f.hdItemMajorDefect.value) > getInteger(f.hdItemMajorDefectsAllowed.value)) jMajor = true;
                                                        if(getInteger(f.hdItemMinorDefect.value) > getInteger(f.hdItemMinorDefectsAllowed.value)) jMinor = true;
                                            }
                                        else
                                            {
			                                    for(i=0;i<document.Form1.txtAcceptedQty.length;i++)
			                                        {
                                                        if(getInteger(f.hdItemCriticalDefect[i].value) > getInteger(f.hdItemCriticalDefectsAllowed[i].value)) jCritical = true;
                                                        if(getInteger(f.hdItemMajorDefect[i].value) > getInteger(f.hdItemMajorDefectsAllowed[i].value)) jMajor = true;
                                                        if(getInteger(f.hdItemMinorDefect[i].value) > getInteger(f.hdItemMinorDefectsAllowed[i].value)) jMinor = true;
                                                    }
                                            }
			                    }
                        }

                    if(jCritical) strDeviationStr += 'Pieces having Critical Defects are more than Allowed Pieces.\n';
                    if(jMajor) strDeviationStr += 'Pieces having Major Defects are more than Allowed Pieces.\n';
    			    if(jMinor) strDeviationStr += 'Pieces having Minor Defects are more than Allowed Pieces.\n';
                    return strDeviationStr;
            }

        function CheckPOTnAEndDate()
              {
                var f = document.Form1;
                var strRow="", strDeviationString="";

                <%
                    Dim strDateCaption as String
                    If iRule_POTnATargetDate < 1 Then
                        strDateCaption = "TnA End"
                    ElseIf iRule_POTnATargetDate < 2 Then
                        strDateCaption = "Latest Delivery"
                    ElseIf iRule_POTnATargetDate < 3 Then
                        strDateCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) 
                    Else : Response.Write("return true;" & vbNewLine)
                    End If
                %>

                if(f.hdTnAEndDt == null) return true;
                
                if(f.hdTnAEndDt.length == null) 
                    {
                        if(!IsBlank(f.hdTnAEndDt.value))
                        {
                            if(compareDateV5(f.txtInspectionDate.value, f.hdTnAEndDt.value, 0) > 0)
                                strDeviationString += ( IsBlank(strDeviationString) ? '' : '\n' )
                                    + '\tItem: '+ allTrim(f.hdItemRefNo.value) +', '
                                    + ' PO: '+ allTrim(f.hdItemPONo.value) + ', '
                                    + ' M R: '+ allTrim(f.hdMRName.value) + ', '
                                    + ' <%=strDateCaption%> Date: '+ allTrim(f.hdTnAEndDt.value) + '\t'
                        }
                    }
                else
                    {
                        for(i=0;i<f.hdTnAEndDt.length;i++)
                            {
                                if(!IsBlank(f.hdTnAEndDt[i].value))
                                {
                                    if(compareDateV5(f.txtInspectionDate.value, f.hdTnAEndDt[i].value, 0) > 0)
                                        strDeviationString += ( IsBlank(strDeviationString) ? '' : '\n' )
                                            + '\tItem: '+ allTrim(f.hdItemRefNo[i].value) +', '
                                            + ' PO: '+ allTrim(f.hdItemPONo[i].value) + ', '
                                            + ' M R: '+ allTrim(f.hdMRName[i].value) + ', '
                                            + ' <%=strDateCaption%> Date: '+ allTrim(f.hdTnAEndDt[i].value) + '\t'
                                }
                            }
                    }


                if( !IsBlank(strDeviationString) )
                    {
                        strDeviationString = 'The inspections of the following items are beyond their respective <%=strDateCaption%> Dates\n' 
                            + strDeviationString + '\n\nCannot save.';
                        alert(strDeviationString);
                        f.txtInspectionDate.focus();
                        return false;
                    }
                return true;
            }
    // ========= End - Save Funcitons ==========================================================================

    //========================= Open Inspection Printing Help===================================================
    function OpenInspectionreport(jModule,jRptType,jRowID)
    {
        if(jModule == 'Inspection') {
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module=INSP&rptType="+jRptType+"");
        }
        else if(jModule == 'Excel') {
        }
        return;
    }
    function PrintDOC(jDocID, jMode, jModule)
	{ 
        switch (jMode)
        {
            case 1:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module="+jModule+"&rptType="+jDocID+"");
                break;
            case 2:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ExcelReport.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&module="+jModule+"&rptType="+jDocID+"");
                break;
            default:        // case 0:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&module="+jModule+"&rptType="+jDocID+"");
                break;
        }
	}
    //==========================================================================================================
	//========================= Open Masters / Help ============================================================
    	function CallForm(jGenID,jRowID, jType, jType2)
			{
				switch (jGenID) {
				    case 'ASS' :     // Associate Nav
        		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				    break;
				    case 'CUS' :     // Customer
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				    break;
				    case 'VEN' :     // Vendor
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				    break;
				    case 'COENTRY' :     // Company
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
         		
            		case 'TEAM' :     // Team Nav
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=" + jRowID + "&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	
            		case 'QR' :     // QR
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType=03&pRowID=" + jRowID + "&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	

            	    case 'ILN' : //Inspection Level
            	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QRInspection/InspectionLevelNav.aspx?OptionID=301066000&intmode=2","_blank","toolbar=no, scrollbars=yes, status");
            	                break;
            	    case 'QLN' :  //Quality Level
            	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QRInspection/QualityLevelNav.aspx?OptionID=301065000&intmode=2","_blank","toolbar=no, scrollbars=yes, status");
                                break;
                                
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            		case 'HIS':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/FeedbackList.aspx?OptionID=<%=strOptionID%>&POItemDtlRowID="+jRowID+"&ActivityID="+jType+"");
            				break;
            		default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }
    	//---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
      function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=71&ContextString=Inspection No. <%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=71&ContextString=Inspection No. <%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=71&ContextString=Inspection No. <%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=71&ContextString=Inspection No. <%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
        function CallHistory()
		    { 
		    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=21&Type=ST","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
		    }
       function CallQRItemDetails(jQRPOItemDtlID,jItemID,jColorID) {
             window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/QRPOItemDtlEntry.aspx?OptionID=<%=strOptionID%>&QRHdrID="+document.Form1.hdRowID.value+"&QRPOItemDtlID="+jQRPOItemDtlID+"&ItemId="+jItemID+"&ColorID="+jColorID+"");
            } 
        //-----------------------------------------------------------------              

		function EditItemDtls(jItemRowID)
		    {
                window.open("POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=<%=intmode%>&POID=<%=strpRowID%>&DtlID="+jItemRowID+"&ItemID=");
		    }    

        function OpenCustomerHelp(HelpNo, TxtText,txtID)
		    {
			        window.open("../helps/HelpForm.aspx?HelpNo="+HelpNo+"&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

		function OpenPOItemHelp()
		    {
			    window.open("QRPOItemListHelp.aspx?OptionID=<%=strOptionID%>&QRHdrID="+document.Form1.hdRowID.value+"" );
		    }
		function openSkuDefects(jItemRowID,jProwId,jIdx)
		    {
		        var jAvailableQty = 0;
		        if(document.Form1.txtAvailableQty != null)
		            {
        		        if(document.Form1.txtAvailableQty.length != null) 
        		            {
        		                jAvailableQty = getNumeric(document.Form1.txtAvailableQty[jIdx].value)
        		                if(jAvailableQty <= 0) document.Form1.txtAvailableQty[jIdx].focus();
        		            }
        		            else 
        		            {
        		                jAvailableQty = getNumeric(document.Form1.txtAvailableQty.value);
        		                if(jAvailableQty <= 0) document.Form1.txtAvailableQty.focus();
        		            }
		            }
	            if(jAvailableQty <= 0) 
		            {
		                alert("Please specify the available quantity!");
		                return false;  
		             }

                // if(<%=Val(dtHdr.Rows(0).Item("DefectListType"))%> > 0)
                    window.open("InspectionEntryDefectPoints.aspx?OptionID=<%=strOptionID%>&pRowID="+jProwId+"&POItemID="+jItemRowID+"&AvailableQty="+jAvailableQty+"&DefectivePieceNo=-1&DefectiveSrNo=-1&DefectListType=<%=Val(dtHdr.Rows(0).Item("DefectListType"))%>");
                // else
                //    window.open("QRSKUDefectPoints.aspx?OptionID=<%=strOptionID%>&pRowID="+jProwId+"&POItemID="+jItemRowID+"&AvailableQty="+jAvailableQty+"&DefectivePieceNo=-1&DefectiveSrNo=-1");
		    }
		function openSkuList(PoItemId)
		    {
		        var val1 = document.Form1.pRowId.value
		        window.open("QRSKUHelp.aspx?idVal="+val1+"" );
		    }	
        function OpenIntimationDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/QRInspectionIntimation.aspx?OptionID=<%=strOptionID%>&QRHdrID=<%=strpRowID%>&Mode=1","_blank","toolbar=no, status=yes, scrollbars, width=400, height=450");
            }
	//========================= End - Masters / Help ===========================================================
	//========================= Copying PO Qty to Available Qty =============================
    function CopyPOQty() {
        var sShipToList;
        sShipToList = GetValueByID('hdShipToList');

        if (IsBlank(sShipToList)) {
            CopyPOQtyNow();
            return;
        }

        var sUrl = jRootPath +'/QR/InspectionEntryPortSelect.aspx?ShipToList='+ sShipToList +'&hdSaveField=hdShipToList&btnPostBack=btnSaveShipToList';
        jsC1Window_Show(sUrl, 'Select Port', 1, false, true, 600, 400);
    }
function CopyPOQtyNow() {
    var i, jTotalAvailableQty;

	if (document.Form1.txtAvailableQty.length == null) {
	        if (document.Form1.hdSizeBreakUP.value == 1 || document.Form1.hdShipToBreakUP.value == 1)
	            jTotalAvailableQty = CopyPOSizeQty(document.Form1.hdPOItemDtlRowID.value);
	        else
	            jTotalAvailableQty = getNumeric(getNumeric(document.Form1.hdOrderQty.value) - getNumeric(document.Form1.hdEarlierInspected.value));
	        document.Form1.txtAvailableQty.value = jTotalAvailableQty;
            document.Form1.txtAvailableQty.style.color = '#000000';
	        CalculateTotalAvailableQty(document.Form1.txtAvailableQty);
	    }
	else {
	        for (J=0;J<document.Form1.txtAvailableQty.length;J++)
	            {
	                if (document.Form1.hdSizeBreakUP[J].value == 1 || document.Form1.hdShipToBreakUP[J].value == 1) 
	                    jTotalAvailableQty = CopyPOSizeQty(document.Form1.hdPOItemDtlRowID[J].value);
	                else 
	                    jTotalAvailableQty = getNumeric(getNumeric(document.Form1.hdOrderQty[J].value) - getNumeric(document.Form1.hdEarlierInspected[J].value));
	                document.Form1.txtAvailableQty[J].value = jTotalAvailableQty;
	                document.Form1.txtAvailableQty[J].style.color = '#000000';
	            }
            CalculateTotalAvailableQty(document.Form1.txtAvailableQty[0]);
	    }
}

//	    function CopyPOQtyV1()
//	        {
//	            var jRtnVal='', jTotalAvailableQty;
//	            if (document.Form1.txtAvailableQty == null) return;
//                
//                // alert(document.Form1.hdShipToList.value);
//	            if (document.Form1.hdShipToList != null && !IsBlank(document.Form1.hdShipToList.value)) {
//                        	                    jRtnVal = document.Form1.hdShipToList.value;
//                                                jRtnVal = window.showModalDialog('InspectionEntryPortSelect.aspx?ShipToList='+jRtnVal+'','windSelectPort','dialogWidth:20;dialogHeight:16; edge: Sunken; center: Yes; resizable: Yes; status: Yes;');
//                                                // alert(jRtnVal);
//                                                if(jRtnVal == null || IsBlank(jRtnVal)) return;
//                                                document.Form1.hdShipToList.value = jRtnVal;
//	                }

//	            if (document.Form1.txtAvailableQty.length == null)
//	                {
//	                    if (document.Form1.hdSizeBreakUP.value == 1 || document.Form1.hdShipToBreakUP.value == 1)
//	                        jTotalAvailableQty = CopyPOSizeQty(document.Form1.hdPOItemDtlRowID.value);
//	                    else
//	                        jTotalAvailableQty = getNumeric(getNumeric(document.Form1.hdOrderQty.value) - getNumeric(document.Form1.hdEarlierInspected.value));
//	                    document.Form1.txtAvailableQty.value = jTotalAvailableQty;
//                        document.Form1.txtAvailableQty.style.color = '#000000';
//	                    CalculateTotalAvailableQty(document.Form1.txtAvailableQty);
//	                }
//	            else    
//	                {
//	                    for (J=0;J<document.Form1.txtAvailableQty.length;J++)
//	                        {
//	                            if (document.Form1.hdSizeBreakUP[J].value == 1 || document.Form1.hdShipToBreakUP[J].value == 1) 
//	                                jTotalAvailableQty = CopyPOSizeQty(document.Form1.hdPOItemDtlRowID[J].value);
//	                            else 
//	                                jTotalAvailableQty = getNumeric(getNumeric(document.Form1.hdOrderQty[J].value) - getNumeric(document.Form1.hdEarlierInspected[J].value));
//	                            document.Form1.txtAvailableQty[J].value = jTotalAvailableQty;
//	                            document.Form1.txtAvailableQty[J].style.color = '#000000';
//	                        }
//                        CalculateTotalAvailableQty(document.Form1.txtAvailableQty[0]);
//	                }
//	        }

        function CopyPOSizeQty(jPOItemDtlID)
	            {
                    var sSet, sShipToList='', objSzAvailQty, objSzAcceptQty, objSzOrderQty, objSzInspTDQty, objSzShipToID;
                    objSzAvailQty = eval('document.Form1.txtSzAvailableQty'+jPOItemDtlID);
                    objSzAcceptQty = eval('document.Form1.txtSzAcceptedQty'+jPOItemDtlID);
                    objSzOrderQty = eval('document.Form1.txtSzOrderQty'+jPOItemDtlID);
                    objSzInspTDQty = eval('document.Form1.txtSzInspEarlier'+jPOItemDtlID);
                    objSzShipToID = eval('document.Form1.hdSzShipToID'+jPOItemDtlID);

                    if (objSzAvailQty == null) return 0;

                    var jAutoFillAcceptedQty = 0, jItemAvailableQty = 0;
                    if(document.Form1.chkAutoFillAcceptedQty != null && document.Form1.chkAutoFillAcceptedQty.checked)
                        jAutoFillAcceptedQty = 1;
	                if (document.Form1.hdShipToList != null) sShipToList = document.Form1.hdShipToList.value;

                    if (objSzAvailQty.length == null){
                                sSet = true;
                                if(objSzShipToID != null && sShipToList.indexOf(objSzShipToID.value+'~0') > 0) sSet = false;
                                if(!sSet) objSzAvailQty.value = 0;
                                    else objSzAvailQty.value = getNumeric(getNumeric(objSzOrderQty.value) - getNumeric(objSzInspTDQty.value));
                                objSzAvailQty.style.color = '#000000';
                                jItemAvailableQty += getNumeric(objSzAvailQty.value);
                                if(jAutoFillAcceptedQty > 0) objSzAcceptQty.value = objSzAvailQty.value;
                            }
                        else
                            {
                                for(ijk=0;ijk<objSzAvailQty.length;ijk++)
                                    {
                                        sSet = true;
                                        if(objSzShipToID != null && objSzShipToID[ijk] != null && sShipToList.indexOf(objSzShipToID[ijk].value+'~0') > 0) sSet = false;
                                        if(!sSet) objSzAvailQty[ijk].value = 0;
                                            else objSzAvailQty[ijk].value = getNumeric(getNumeric(objSzOrderQty[ijk].value) - getNumeric(objSzInspTDQty[ijk].value));
                                        objSzAvailQty[ijk].style.color = '#000000';
                                        jItemAvailableQty += getNumeric(objSzAvailQty[ijk].value);
	                                    if(jAutoFillAcceptedQty > 0) objSzAcceptQty[ijk].value = objSzAvailQty[ijk].value;
                                    }
                            }
	                return jItemAvailableQty;
	            }
	//=======================================================================================
		function Close()
			{
				window.close();
			}
		function pLoad()
			{
			    if (document.Form1.txtCartonsPacked != null)
			        {
			            if(document.Form1.txtCartonsPacked.length == null)
			                {
			                    if (document.Form1.txtCartonsPacked.value != getInteger(document.Form1.txtCartonsPacked.value))
			                        {
			                            document.Form1.txtCartonsPacked.style.color='#ef5518';
			                        }
			                    else
			                        {
			                            document.Form1.txtCartonsPacked.style.color='#000000';
			                            CalculateTotalCartonsPacked(document.Form1.txtCartonsPacked)
			                        }
			                }
			            else
			                {
			                    for(m=0;m<document.Form1.txtCartonsPacked.length;m++)
			                        {
			                            if (document.Form1.txtCartonsPacked[m].value != getInteger(document.Form1.txtCartonsPacked[m].value))
			                                {
			                                    document.Form1.txtCartonsPacked[m].style.color='#ef5518';
			                                }
			                            else
			                                {
			                                    document.Form1.txtCartonsPacked[m].style.color='#000000';
			                                    CalculateTotalCartonsPacked(document.Form1.txtCartonsPacked[m])
			                                }
			                        }
			                }
			        }

                 if(<%=IIf(blnSendEmail, 1, 0)%> ==1) 
                    {
                        var sRtnVal = window.showModalDialog("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/QRInspectionIntimation.aspx?OptionID=<%=strOptionID%>&QRHdrID=<%=strpRowID%>&Mode=1","windInspIntimation","dialogWidth:20;dialogHeight:30");
                        //if(sRtnVal == null || IsBlank(sRtnVal))  return false;
                    }

				if(<%=Iif(blnRefresh,1,0)%>==1)
                     SetParentAttributeByID('btnRefreshFromChild','','click','');

				if(<%=intCloseMe%>==1)	window.close();

                 <%if intOpenWindow=1 Then Response.Write("OpenPOItemHelp();" & vbNewLine)  %>

                 <%If dtHdr.Rows(0).Item("AQLFormula") < 1 Then%>
                      ChangeAQLFormula(0);
            	<%Else if dtHdr.Rows(0).Item("AQLFormula") < 2 %>
            	      ChangeAQLFormula(1);
                <%End if%>

               
                <%
	                If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
             <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;Inspection Report (No. <%=Iif(Trim(strpRowID)="","NEW",FrontObject.removeZeros(strpRowID, 3))%>)</a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
				<tr height='26'>
					<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
					<td align="right" colspan="4" class="BorderRight BorderBottom" nowrap>
					        <table cellpadding="0" cellspacing="0" width="100%" border="0">
                                <tr>
					                <td nowrap align="right" style="width:30%">&nbsp;
                                        <input type="button" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name="btnRework" id="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name='btnQAApproval' id='btnQAApproval' value='' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px;visibility:hidden;' />
                                        <input type="submit" name='btnRefresh' id='btnRefresh' value='' class='InputNoBorder' style='WIDTH: 0px; HEIGHT: 0px;visibility:hidden;' />
                                     </td>	
			                        <%If mnuDocPrint.DisplayVisible Then%>
					                    <td style="WIDTH: 70%; HEIGHT: 20px; text-align: right;">
                                        <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" Height ="100%"  />
                                        </td>	
			                        <% End If %>
                                </tr>
					        </table>
					 </td>			
				</tr>

    			<!--========== QR Inspection Header ==========================================================================-->
				<!-----Customer, Inspection date , & inspection level-------------------------->
				<tr>
				    <td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & Iif(Val(dtHdr.Rows(0).Item("POType")) > 50, "91","01") & Chr(34) & ")' class='AncHomePage'>" & Iif(Val(dtHdr.Rows(0).Item("POType")) > 50 , "Company","Customer") & "</a>&nbsp;")
				        %>
				    </td>
					<td  width="28%"class="BorderRight BorderBottom">
                         <% 
                             Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
    					    If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then
    					        If Val(dtHdr.Rows(0).Item("POType")) > 50
	    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.rows(0).Item("CompanyName") & "</a>")
    					        Else
	    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.rows(0).Item("Customer") & "</a>")
    					        End If
					        Else
					            Response.Write("<input id='hdCustomer' name='hdCustomer' type='text' value='' readonly class='inputNoBorder questext2' style='width:86%;'>")
				                If intMode > 0 Then
                                     Response.Write("<IMG style='CURSOR: pointer' onclick='OpenCustomerHelp(" & Chr(34) & "208" & Chr(34) & ", " & Chr(34) & "hdCustomer" & Chr(34) & ", " & Chr(34) & "hdCustomerID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp1'>")
				                End If
				            end if
					    %>
					</td>
					<td nowrap width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Date&nbsp;</td> 
					<td width="38%" class="BorderRight BorderBottom">
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtInspectionDate", "hdInspectionDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")), , intMode > 0 And blnModifyInspectionDt, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
						%>
					</td>	
					<td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "ILN" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Inspection Level</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom" >
				        <asp:DropDownList id="cboInspectionLvl" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>
				
                <!-----Vendor , Vendor Address, & Quality Defect(Minor) ----------------------->
				<tr>
    				<td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & Iif(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30,"91","02") & Chr(34) & ")' class='AncHomePage'>" & Iif(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30,"Company", "Vendor") & "</a>&nbsp;")
				        %>
				    </td>
					<td  width="28%"class="BorderRight BorderBottom">
                        <%
						    Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtHdr.rows(0).Item("VendorID") & "' />")
    					    If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then
	    				        If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30
	    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.rows(0).Item("CompanyName") & "</a>")
    					        Else
	    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.rows(0).Item("Vendor") & "</a>&nbsp;")
    					        End If
					        Else
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' readonly class='inputNoBorder questext2' style='width:86%;'>")
				                If intMode <> 0 Then
                                    Response.Write("<IMG style='CURSOR: pointer' onclick='OpenCustomerHelp(" & Chr(34) & "209" & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'>")
				                End If
				            end if
					    %>
					</td>
					<td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle" nowrap>&nbsp;<%=Iif(Trim(dtHdr.Rows(0).Item("pRowID")) <> "","Location","")%>&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom">
					    <%  If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then%>
                            <asp:DropDownList id="cboVendorAddress" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
                        <%Else%>
                               &nbsp;
	                    <%End If%>
					</td>
                    <td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Quality Level</a>&nbsp;<sup>Major</sup>&nbsp;")
				        %>
					</td>
					<td  width="28%"class="BorderRight BorderBottom">
						<asp:DropDownList id="cboQLMajor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>				
				
                <!-----QR, Vendor Rep, &  Quality Level (Minor) ------------------------------->
				<tr>
					<td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "03" & Chr(34) & ")' class='AncHomePage'>Q R</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom" >
					    <%  If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then%>
					        <asp:DropDownList id="cboQRID" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
                       <%else %>
					       <a href="javascript:CallForm('QR', '<%=dtHdr.Rows(0).Item("QRID") %>')" class="AncHomePage"><%=dtHdr.Rows(0).Item("QR")%>&nbsp;</a>
                       <%End If %>
            		</td>
            		<td nowrap width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<%=Iif(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 20,"Factory Rep","Vendor Rep")%>&nbsp;</td> 
					<td width="38%" class="BorderRight BorderBottom">
                	    <%Response.Write("<input id='txtVenContact' name='txtVenContact' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "&#39;") & "' " & IIf(intMode > 0, " ", " readOnly ") & " maxlength='100' class='InputNoBorder' style='width:100%' >")%>
					</td>
            		
					<td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Quality Level</a>&nbsp;<sup>Minor</sup>&nbsp;")
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboQLMinor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

				<!----- Inspector, Activity, & Type Of Inspection ----------------------------->
            <%  If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then%>			
				<tr>
			        <td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;Inspector&nbsp;</td>
					<td width="28%" class="BorderRight BorderBottom" >					
                	<asp:DropDownList id="cboInspectorId" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
            		</td>
					<td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;Activity&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom" >
					     <%  If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then%>
				            <asp:DropDownList id="cboActivity" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%else %>
				            <%=dtHdr.Rows(0).Item("Activity")%>
				        <%end if %>
					</td>
					
					<td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "505" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Type of <br />&nbsp;Inspection</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom">
                        <asp:DropDownList id="cboTypeInspection" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>                        			  
					</td>
				</tr>
				
				<!----- PO QA Status, Reason, Inspection Plan --------------------------------->
        		<tr>
			        <td width="2%" class="BorderLeft BorderRight BorderBottom"  nowrap valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "360" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>PO QA Status</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderBottom" >					
                	    <asp:DropDownList id="cboPOQAStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
            		</td>
					<td nowrap width="2%" class="BorderBottom">&nbsp;
            	    <%
            	        If dtHdr.Rows(0).Item("Count") <> 0 Then
            	            Response.Write("<img style='CURSOR: pointer' alt='Color History' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif" & "' onclick='CallHistory()' />")
            	        End If
            	    %>	
					</td>
					<td class="BorderLeft BorderRight BorderBottom questext2">&nbsp;
					<%
					    Response.Write(Trim(dtHdr.Rows(0).Item("POQAStatusReason")))
					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "510" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Inspection Plan</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboInspectionPlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

                <!----- Status, PO NO., Sample Plan ------------------------------------------->
                <tr>
                    <td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;Status&nbsp;</td> 
					<td width="28%" class="BorderBottom">
						<asp:DropDownList id="cboStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
                    <td nowrap width="2%" class="BorderBottom">&nbsp;
                    <%
                        If blnUserSelection Then
                            Response.Write("PO NO.")
                        End If
					%>
                    &nbsp;</td>
					<td class="BorderLeft BorderRight BorderBottom questext2">&nbsp;
					<%
					    If blnUserSelection Then
					        
					        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
					        Response.Write(IIf(Trim(dtHdr.Rows(0).Item("BuyerPONo")) = "", Trim(dtHdr.Rows(0).Item("PONo")), Trim(dtHdr.Rows(0).Item("BuyerPONo"))))
					        Response.Write("</a>")
					        strQry = IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 65, "Closed", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 50, "Cancel", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 70, "Approved", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending to Approve", "")))))
					        If Trim(strQry) <> "" Then
					            Response.Write("&nbsp;<sup>" & strQry & "</sup>&nbsp;")
					        End If
					    End If
					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "505" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Sample Plan</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboSamplePlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

                <!----- Vendor Acceptance ----------------------------------------------------->
                <tr>
					<td width="70%" colspan = '4' class="BorderLeft BorderRight BorderBottom">
                        <% 
                            DisplayVendorAcceptance()
                        %>                        
                   </td> 
                   <td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">
                     <%
                       If Val(dtHdr.Rows(0).Item("AQLFormula")) < 2 Then Response.Write("&nbsp;Calculations")
                     %>&nbsp; </td> 
				    <td width="28%" class="BorderRight BorderBottom">&nbsp;
					    <%
					        If Val(dtHdr.Rows(0).Item("AQLFormula")) < 2 Then
					            Response.Write("&nbsp;<input type=radio name='rdAQLFormula' id='rdAQLFormula' value='0' " & IIf(dtHdr.Rows(0).Item("AQLFormula") < 1, " checked ", "") & " onclick='javascript:ChangeAQLFormula(0)' " & IIf(intMode > 0, "", " disabled ") & " />")
					            Response.Write("<a class='questext Italic' " & IIf(intMode > 0, "href='javascript:ChangeAQLFormula(0)'", "") & " />Report Level</a>&nbsp;&nbsp;&nbsp;")
					            Response.Write("&nbsp;<input type=radio name='rdAQLFormula' id='rdAQLFormula' value='1' " & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, " checked ", "") & " onclick='javascript:ChangeAQLFormula(1)' " & IIf(intMode > 0, "", " disabled ") & " />")
					            Response.Write("<a class='questext Italic' " & IIf(intMode > 0, "href='javascript:ChangeAQLFormula(1)'", "") & "  />Row Level</a>&nbsp;")
					        End If
					    %>
					</td>               
				</tr>
				<tr><td colspan='6' class="FourPX">&nbsp;</td></tr>	
				 
				<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='6'>
                    <%
                        Dim blnCompliant as Boolean
                        blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"),dtHdr.Rows(0).Item("VendorID"))
                        Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questext", "ErrorMessage Bold") & "'>")
			            Response.Write("Compliance: <span class='SmallCaps'>" & Iif(blnCompliant,"Pass","Fail") & "</span></a>")

			            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:CallMoreDetails()' class='questext'>Observations</a>")

			            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
			            Dim strCommText, strCommStyle as String
                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText("71", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, False)
		                Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")

		                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:CallEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                        Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"),"0") & " Enclosure(s)</a>")
		            %>
                </td></tr>
            <%End If%>		
			<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
					
	</table>
	<!--===============================================================================================-->
	
	<%  
	    DisplayPOItemDetails()
	    DisplayInspectionReportComments()
    %>
	
   	        <table cellpadding="0" cellspacing="0" width="100%" border="0">
		        <tr><td colspan='3' class='NinePx'>&nbsp;</td></tr>
		        <tr>
			        <td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
			        <td class="BorderPageBottom silver XXSmall Italic" align=right>
				        <%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
			        </td>
                    <td class="BorderPageBottom silver XXSmall Italic" align="right">&nbsp;
                          <%
                              Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                              & " style='visibility: " & IIf(intVendorAcceptance > 0 AndAlso dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                              & " href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a>")
                              Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                              Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")

                    %>
                    </td>
		        </tr>
	        </table>	

            <input type='hidden' name='hdRowID' id='hdRowID' value='<%=Trim(strpRowID)%>' />
             <%
                 Response.Write("<input type='button' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' onclick=SetAttributeByID('" & btnSubmit.ClientID & "','','click','') />")
             %>

            <input type="hidden" name="hdAddPOItemID" id="hdAddPOItemID"/> 
            <input name="hdRefresh" id="hdRefresh" type="hidden" />
            <input type="hidden" name="hdOpenWindow" id="hdOpenWindow" value='2' />
            <input type="text"  id='txtParam' name='txtParam' onfocus='javascript:ShowQty()' style="height:0px; width:0px" />
            <input type="hidden" name="hdPOQAStatusID" id="hdPOQAStatusID" value="<%=dtHdr.Rows(0).Item("POQAStatusID") %>" />
            <input type="hidden" id="hdChangeReason" name="hdChangeReason" value="<%=dtHdr.Rows(0).Item("POQAStatusChangeID") & "|" & FrontObject.FixURL(dtHdr.Rows(0).Item("POQAStatusChangeDescr"), false) %>" />
            <input type='hidden' name='hdAQLFormula' id='hdAQLFormula' value="<%=dtHdr.Rows(0).Item("AQLFormula")%>" />
           <!-- <input type="hidden" name="hdGetValues" id="hdGetValues" /-->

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
