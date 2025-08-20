<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SmplEntry" CodeFile="SmplEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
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
 <link href="../Scripts/jquery-ui.css" rel="stylesheet" type="text/css" /> <%--Css For Auto Complete Added By Niraj 13 Mar 2015--%>
    <div runat="server">
        <script type="text/javascript" language="javascript">
        
        function autocalculation20Ft40FT40HQ()
        {
      var MasterPackCBM,MasterPackQty ,get20FTfrommaster,get40FTfrommaster,get40HQfrommaster,calcFor20FT,calcFor40FT,calcFor40HQ;
      
      calcFor20FT=GetValueByID('hidden20FT') / GetValueByID('txtOCBM') * GetValueByID('txtOQty');
      calcFor40FT=(GetValueByID('hidden40FT') / GetValueByID('txtOCBM')) * GetValueByID('txtOQty');
      calcFor40HQ=(GetValueByID('hidden40HQ')/GetValueByID('txtOCBM')) * GetValueByID('txtOQty');

      SetValueByID('txtItQtyContainer1', '', calcFor20FT);
      SetValueByID('txtItQtyContainer2', '', calcFor40FT);
      SetValueByID('txtItQtyContainer3', '', calcFor40HQ);
        }
    var windHelp = null;
    //======== Loadability ======================================================    
    function CallSampleDtlForm()
	{
        if (AjaxObj == null) return;
        if(IsBlank(GetValueByID('hdSetSampleIDs'))) return;

        var strSampleID, arrIDs, strMsg, i, aRows;
        
        strSampleID = GetValueByID('hdSetSampleIDs');
        SetValueByID('hdSetSampleIDs', '', '');

		arrIDs = strSampleID.split("|");
        if(arrIDs.length < 1 || IsBlank(arrIDs[0])) return;

        strMsg = SmplEntry.AddSelectedItem(arrIDs[0], 2).value;
        if(strMsg == null || IsBlank(strMsg)) return;

        aRows = strMsg.split(')ROW(');
        for (i = 0; i < aRows.length; i++) {
            eval(aRows[i]);
        }      
	}

    function AddFromItem(ItemID_colorID) {
         if (AjaxObj == null) return;
         var strMsg = '', i, aRows, xarr;

         xarr = ItemID_colorID.split('|');
         if(xarr.length < 1 || IsBlank(xarr[0])) return;

         strMsg = SmplEntry.AddSelectedItem(xarr[0], 1).value;
         if(strMsg == null || IsBlank(strMsg)) return;
         aRows = strMsg.split(')ROW(');

         for (i = 0; i < aRows.length; i++) {
                eval(aRows[i]);
         }        
    }

    function OnLoadabilityItemQtyChange(ColNo)
        {
            var objItemQty;
            objItemQty = eval('document.Form1.txtItQtyContainer' + ColNo);
            objItemQty.value = getInteger(objItemQty.value);

            CalcLoadability('txtIPQtyContainer', ColNo, getInteger(document.Form1.txtIQty.value));
            CalcLoadability('txtOPQtyContainer', ColNo, getInteger(document.Form1.txtOQty.value));
            CalcLoadability('txtPalletQtyContainer', ColNo, getInteger(document.Form1.txtPalletQty.value));
        }
    function OnLoadabilityRowQtyChange(objQty, RowFldName, Rval)
        {
            objQty.value = getInteger(objQty.value);
            for(i=1;i<=4;i++) {
                    CalcLoadability(RowFldName, i, getInteger(objQty.value));
                }

                // Call this function For Calculating Master Pack Quantity Added By AMIT TIWARI On 18-Mar-2015 For AC Brothers
                if(Rval == 1)
                { 
                    CalcMasterPackQty();
                } 
        }

    // ------------------------------- Added to calculate Master pack Quantity By AMIT TIWARI On 18-Mar-2015 For AC Brothers -----------------------------------
    function CalcMasterPackQty()
    {
        var iIPNo1 = 0, iIPNo2 = 0, iMulIPNo = 0, iIQty = 0, iCalTotal = 0;
        iIPNo0 = getNumeric(GetValueByID('txtIPNo0'));
        iIPNo1 = getNumeric(GetValueByID('txtIPNo1'));
        iIPNo2 = getNumeric(GetValueByID('txtIPNo2'));
        iIQty = getNumeric(GetValueByID('txtIQty'));
        iMulIPNo = iIPNo0 * iIPNo1 * iIPNo2
        iCalTotal = iIQty * iMulIPNo

        SetValueByID('txtIPNo0', '', iIPNo0);
        SetValueByID('txtIPNo1', '', iIPNo1);
        SetValueByID('txtIPNo2', '', iIPNo2);
        SetValueByID('txtOQty', '', iCalTotal);
    }
    // ------------------------------------------------------------------ END -------------------------------------------------------------------------------------

    function CalcLoadability(RowFldName, ColNo, DivByQty)
        {
            var obj, objQ;
            obj = eval('document.Form1.' + RowFldName + ColNo);
            objQ = eval('document.Form1.txtItQtyContainer' + ColNo);
            obj.value = ( (DivByQty>0) ? getInteger(objQ.value) / DivByQty : 0);
        }
       
        //========================New Functions For Sampling ==========================
    	function EditGenDef(jGenID,jMainID)
			{
				switch (jGenID) {
				    case 'MM' :     // Material Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&intmode=2");
            				break;
				    case 'TA' :     // T n A Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Tna/TnaNav.aspx?OptionID=301064000&intmode=2");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
			}
	    function OpenTnaHelp(jCalTp)
		    {
				    var TxtText;
				    var txtID;
				    var hdBase;
				    var jSearchOn;
				    hdBase = document.Form1.hdTnaTemp.value; 
//                    if (IsBlank(document.Form1.hdTnaTemp.value))
//		                {
//			                alert('Select the Base Material');
//				            return;
//		                }
                    jSearchOn = "ISNULL(Tna.BaseMat,'') in ('"+ hdBase +"','') And Tna.ActivityCalendarType="+ jCalTp +"";
				    if(jCalTp>0) {
				            TxtText ="hdSTTna";
				            txtID = "hdSTTnaID";
				        }
				        else {
				            TxtText ="hdTna";
				            txtID = "hdTnaID";
				        }
                    window.open("../helps/HelpForm.aspx?HelpNo=229&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon="+jSearchOn+"","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
        function OpenTna()
            {
               var pRowID = document.Form1.hdTnaID.value;
               if (!IsBlank(pRowID))
                   {
                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&intmode=2&pRowID="+pRowID+"","_blank","toolbar=no,scrollbars, status=no, width=900, height=500");
                   }
            }

        
        //===================================================================================			
	    // ====== End - Price Quote ==================================================
     	function checkAll(objCheck, Value2Set)
			{
				var I ;
				if (objCheck.length == undefined)
						objCheck.checked = Value2Set;
				else
					for (I=0; I < objCheck.length; I++)
						objCheck(I).checked = Value2Set;
			}
        // ====== End - Images Entry =================================================

        // ====== Tech Spec Entry ====================================================
        function SRTechSpecEntry(jSpecType, jSpecRowID)
            {
		        window.open("SmplTechSpec.aspx?OptionID=<%=strOptionID%>&TemplateTypeID="+jSpecType+"&SRID=<%=strpRowID%>&TechSpecRowID="+jSpecRowID+"&Mode=<%=intMode%>&EditTechSpec=<%=Iif(blnEditTechnicalSpecs,"1","0")%>"); //,"Image","toolbars=no, scrollbars=no, status, width=480, height=200");
            }
        // ====== End - Tech Spec Entry ==============================================

        // ====== Open Sample Request Entry ====================================================
        function SRqstHdr(jpRowID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jpRowID+"&Param=");
            }
        // ====== End - Tech Spec Entry ==============================================

        // ====== Save Details =======================================================
		function callSubmit(jStatus) {
            var oTxt, sSRID, iSRStatus = 0, iItemStatus = 0, jShowItemStatus = 0;
            
            oTxt = GetObjectByID('txtOCRecvd');    
            if(oTxt != null && IsBlank(oTxt.value)) 
            { alert('Please specify Concept Receiving Date!'); oTxt.focus(); return; }

            oTxt = GetObjectByID('txtReciptDate');    
            if(oTxt != null && IsBlank(oTxt.value)) 
            { alert('Please specify Sample Receiving Date!'); oTxt.focus(); return; }

            if(PriceQuote_Save) if(!PriceQuote_Save()) return;            
            if(jsOnSave_ProductSpecification) if(!jsOnSave_ProductSpecification()) return;
            if(Critical_Save) if(!Critical_Save()) return;
            
            <% 
                If dtHdr.Rows(0).Item("ColorApplicable") <> 0 Then 
                    Response.Write("if(Color_Save) if(!Color_Save()) return;" & vbNewLine)
                End if 
                Response.Write("sSRID = " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ";" & vbNewLine)
                Response.Write("iSRStatus = " & Val(dtHdr.Rows(0).Item("Status")) & ";" & vbNewLine)
                Response.Write("iItemStatus = " & Val(dtHdr.Rows(0).Item("ItemStatus")) & ";" & vbNewLine)
            %>
            if(Component_Save) if(!Component_Save()) return;
            if(jsOnSave_Images) if(!jsOnSave_Images()) return;

            // 0 - Update; 20 - Approve; 50 - Change Request; 340 - Cancel; 343 - Rework (Cancelled or Closed SR)
            if(iSRStatus != 65 && jStatus == 343) {     // If Closed SR; prompt
                if(!ConfirmMessage('Are you sure to Rework the SR No. ' + sSRID + '?')) return;
                jStatus = 342;
            }

            if(jStatus == 50){
                if(!ConfirmMessage('The action shall Archieve the current Sample Request '+ sSRID +' and shall initiate a fresh sampling process cycle.\n\nPlease confirm')) return;
            }


            SetValueByID('hdBulkUpdateID', '', jStatus);
            SetValueByID('hdBulkUpdateAddParam', '', '');

            // Cancel or Rework Cancelled SR
            if(jStatus == 340 || jStatus == 343) {    // Get Cancellation Reason
                var jCancelReason = '', aCancelReason;
                if(jStatus == 343 && iItemStatus == 0)
                    jShowItemStatus = 2;
                else if(jStatus == 340 && iItemStatus == 1)
                    jShowItemStatus = 1;
                jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId='+ jStatus +'&OptionID=<%=strOptionID%>&ShowItemStatus='+jShowItemStatus+'&ReturnField=hdBulkUpdateAddParam&PostActionButton=btnSubmit', 'Specify Cancellation Reason...', 1, false, false, 400, 300);
                return;
            }

            // Update CostSheet
            <%              
            If dtHdr.Rows(0).Item("pRowID") <> "" Then
                If blnViewCostsheet Then Response.Write("   if(SampleCostsheet_Save) if(!SampleCostsheet_Save()) return;" & vbNewLine)                 
            End If
            %>
            //Courier Detail Validation Start
            var T1=CompareDateTimeNew(GetValueByID('txtCSDispatchDt'),GetValueByID('txtCSReceivedDt'));
            
            if(getInteger(T1)<0){
            var DisDtV=  GetObjectByID('txtCSDispatchDt');DisDtV.focus();
             alert('Courier dispatch date could not greater than Received Date!');   return;
            }
            
            //Courier Detail Validation End

            // Update; Rework Closed SR; Approvel or Close (Change Request)
            SetAttributeByID('<%=btnSubmit.ClientID%>','','click','');
        }
        // ====== End Save Details ===================================================

        // ====== Validate Dates =====================================================
        function OnChangeRequestDate()
            {
                ValidatingDateField(document.Form1.txtReciptDate, 0, 'hdReciptDate', 0, 1);
                if(allTrim(document.Form1.txtReciptDate.value) == allTrim(document.Form1.hdReciptDate2.value)) return;
                document.Form1.hdReciptDate2.value = document.Form1.txtReciptDate.value;

                // if(<%=Iif(IsStillAdding,1,0)%> == 1) 
                // {
                    document.Form1.txtReqDt.value = jsDateAdd(document.Form1.txtReciptDate.value, getInteger(document.Form1.hdTnADays.value), 0, 0); // AddDaysToDate(document.Form1.txtReciptDate.value, getInteger(document.Form1.hdTnADays.value),<=intDtFormat%>);
                    document.Form1.hdReqDt.value = document.Form1.txtReqDt.value;
                    OnChangeRequiredByDate(0);
                // }
            }
        function OnChangeRequiredByDate(jCalledFrom)
            {
                if(jCalledFrom == 1) 
                {
                    ValidatingDateField(document.Form1.txtReqDt, 0, 'hdReqDt', 0, 1);
                    if(allTrim(document.Form1.txtReqDt.value) == allTrim(document.Form1.hdReqDt2.value)) return;
                    document.Form1.hdReqDt2.value = document.Form1.txtReqDt.value;
                }

                else if(jCalledFrom == 2) 
                {
                    document.Form1.txtPaddingDays.value = getInteger(document.Form1.txtPaddingDays.value);
                    if(getInteger(document.Form1.txtPaddingDays.value) == getInteger(document.Form1.hdPaddingDays.value)) return;
                    document.Form1.hdPaddingDays.value = getInteger(document.Form1.txtPaddingDays.value);
                }

                document.Form1.txtTnAEndDt.value = jsDateAdd(document.Form1.txtReqDt.value, 0 - getInteger(document.Form1.txtPaddingDays.value), 0, 0); //AddDaysToDate(document.Form1.txtReqDt.value, 0-getInteger(document.Form1.txtPaddingDays.value),<%=intDtFormat%>);
                document.Form1.hdTnAEndDt.value = document.Form1.txtTnAEndDt.value;
                // if(<%=Iif(IsStillAdding,1,0)%> == 1)
                // {
                        document.Form1.txtVendorTargetDt.value = document.Form1.txtTnAEndDt.value;
                        document.Form1.hdVendorTargetDt.value = document.Form1.txtVendorTargetDt.value;
               // }
            }
            function OnChangeVendorTargetDate()
            {
                
                ValidatingDateField(document.Form1.txtVendorTargetDt, 0, 'hdVendorTargetDt', 0, 1); //checkDate(document.Form1.txtVendorTargetDt,0,0)

                if (compareDateV5(document.Form1.txtVendorTargetDt.value, document.Form1.txtReqDt.value,0) > 0)
                    {
                        alert("Vendor target date cannot be greater the required by date " + document.Form1.txtReqDt.value +".");
                        document.Form1.txtVendorTargetDt.value = document.Form1.txtReqDt.value;
                        document.Form1.txtVendorTargetDt.focus();
                    }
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
                if(jCalledFrom==2) OnLoadabilityRowQtyChange(document.Form1.txtOQty, 'txtOPQtyContainer')
            }

        function OnChangeMasterPackCBM()
            {
                document.Form1.txtOCBM.value = getNumeric(document.Form1.txtOCBM.value);
                if(getNumeric(document.Form1.txtOCBM.value) <= 0) CalcMasterPackCBM();
            }
        function CalcMasterPackCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtOPDimn0 == null || document.Form1.txtOPDimn1 == null || document.Form1.txtOPDimn2 == null) return;
			    
			    document.Form1.txtOPDimn0.value = getNumeric(document.Form1.txtOPDimn0.value);
			    document.Form1.txtOPDimn1.value = getNumeric(document.Form1.txtOPDimn1.value);
			    document.Form1.txtOPDimn2.value = getNumeric(document.Form1.txtOPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtOPDimn0.value) * getNumeric(document.Form1.txtOPDimn1.value) * getNumeric(document.Form1.txtOPDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtOCBM.value = roundfloat(jCBM,4);
                document.Form1.txtODescr.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
			            Response.Write("CalcItemCBMFromOPQty(0);" & vbNewLine)
                    End If
                %>

                <% If intPackCalculation > 0 Then %>
                        UpdateMaterialCBM(1);
                <% End If %>  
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
                var iMargin0 = 0, iMargin1 = 0, iMargin2 = 0, IDimn0 = 0, IDimn1 = 0, IDimn2 = 0, iIPNo0 = 0, iIPNo1 = 0, iIPNo2 = 0, iMulIPNo = 0, iIQty = 0, iCalTotal = 0;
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

                // ---------------------- Adding these lines for calculating Master Pack Quantity By AMIT TIWARI On 18-Mar-2015 For AC Brothers ------------------
                iIQty = getNumeric(GetValueByID('txtIQty'));
                iMulIPNo = iIPNo0 * iIPNo1 * iIPNo2
                iCalTotal = iIQty * iMulIPNo
                // -------------------------------------------------------------- End ---------------------------------------------------------------

                SetValueByID('txtIPNo0', '', iIPNo0);
                SetValueByID('txtIPNo1', '', iIPNo1);
                SetValueByID('txtIPNo2', '', iIPNo2);

                // ----------------- Set the Total Value in Master pack Quantity Column BY AMIT TIWARI On 18-Mar-2015 For AC Brothers ------------------------------
                SetValueByID('txtOQty', '', iCalTotal);               
                // -------------------------------------------------------------- End --------------------------------------------------------------

                SetValueByID('txtOPDimn0', '', iMargin0 + (IDimn0 * iIPNo0));
                SetValueByID('txtOPDimn1', '', iMargin1 + (IDimn1 * iIPNo1));
                SetValueByID('txtOPDimn2', '', iMargin2 + (IDimn2 * iIPNo2));

                SetValueByID('txtIPNo', '', 0 +'x'+ iIPNo0 +'x'+ iIPNo1 +'x'+ iIPNo2);
                SetValueByID('txtOPMargin', '', 0 +'x'+ iMargin0 +'x'+ iMargin1 +'x'+ iMargin2);

                //OnChangeMasterPackCBM()
                CalcMasterPackCBM()
                calculateCBM();
            }

        function CalcItemCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtIDimn0 == null || document.Form1.txtIDimn1 == null || document.Form1.txtIDimn2 == null) return;
			    
			    document.Form1.txtIDimn0.value = getNumeric(document.Form1.txtIDimn0.value);
			    document.Form1.txtIDimn1.value = getNumeric(document.Form1.txtIDimn1.value);
			    document.Form1.txtIDimn2.value = getNumeric(document.Form1.txtIDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) = 0 Then
			            Response.Write("jCBM = getNumeric(document.Form1.txtIDimn0.value) * getNumeric(document.Form1.txtIDimn1.value) * getNumeric(document.Form1.txtIDimn2.value);" & vbNewLine)
                        Response.Write("if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54);" & vbNewLine)
                        Response.Write("jCBM = jCBM / (100*100*100);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>

                document.Form1.txtIDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn2.value);

                    <% If intPackCalculation > 0 Then %>
                        OnChangeItemMargin();
                    <% End If %>                
			}

        function OnChangeSmplCBM()
            {
                document.Form1.txtSmplCBM.value = getNumeric(document.Form1.txtSmplCBM.value);
                if(getNumeric(document.Form1.txtSmplCBM.value) <= 0) CalcSmplCBM();
            }
			
        function CalcSmplCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtSmplDimn0 == null || document.Form1.txtSmplDimn1 == null || document.Form1.txtSmplDimn2 == null) return;
			    
			    document.Form1.txtSmplDimn0.value = getNumeric(document.Form1.txtSmplDimn0.value);
			    document.Form1.txtSmplDimn1.value = getNumeric(document.Form1.txtSmplDimn1.value);
			    document.Form1.txtSmplDimn2.value = getNumeric(document.Form1.txtSmplDimn2.value);

	            jCBM = getNumeric(document.Form1.txtSmplDimn0.value) * getNumeric(document.Form1.txtSmplDimn1.value) * getNumeric(document.Form1.txtSmplDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54);
                jCBM = jCBM / (100*100*100);
                document.Form1.txtSmplCBM.value = roundfloat(jCBM,4);

                document.Form1.txtSmplDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn2.value);
			}
			
        function OnChangeInnerPackCBM()
            {
                document.Form1.txtICBM.value = getNumeric(document.Form1.txtICBM.value);
                if(getNumeric(document.Form1.txtICBM.value) <= 0) CalcInnerPackCBM();
            }
        function CalcInnerPackCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtIPDimn0 == null || document.Form1.txtIPDimn1 == null || document.Form1.txtIPDimn2 == null) return;
			    
			    document.Form1.txtIPDimn0.value = getNumeric(document.Form1.txtIPDimn0.value);
			    document.Form1.txtIPDimn1.value = getNumeric(document.Form1.txtIPDimn1.value);
			    document.Form1.txtIPDimn2.value = getNumeric(document.Form1.txtIPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtIPDimn0.value) * getNumeric(document.Form1.txtIPDimn1.value) * getNumeric(document.Form1.txtIPDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtICBM.value = roundfloat(jCBM,4);
                document.Form1.txtIPDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn2.value);
                <% If intPackCalculation > 0 Then %>
                    UpdateMaterialCBM(0);
                <% End If %>  
			}
			
        function OnChangePalletCBM()
            {
                document.Form1.txtPalletCBM.value = getNumeric(document.Form1.txtPalletCBM.value);
                if(getNumeric(document.Form1.txtPalletCBM.value) <= 0) CalcPalletCBM();
            }
        function CalcPalletCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtPalletDimn0 == null || document.Form1.txtPalletDimn1 == null || document.Form1.txtPalletDimn2 == null) return;
			    
			    document.Form1.txtPalletDimn0.value = getNumeric(document.Form1.txtPalletDimn0.value);
			    document.Form1.txtPalletDimn1.value = getNumeric(document.Form1.txtPalletDimn1.value);
			    document.Form1.txtPalletDimn2.value = getNumeric(document.Form1.txtPalletDimn2.value);

			    jCBM = getNumeric(document.Form1.txtPalletDimn0.value) * getNumeric(document.Form1.txtPalletDimn1.value) * getNumeric(document.Form1.txtPalletDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtPalletCBM.value = roundfloat(jCBM,4);
                document.Form1.txtPalletDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn2.value);
			}
			
		function SetOPDimnUnit(jValue)
			{
                if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null) return;
                document.Form1.rdOPDimn[jValue].checked = true;
                document.Form1.hdOpDimnUnit.value = jValue;
                CalcSmplCBM();
                CalcItemCBM();
                CalcInnerPackCBM();
                CalcMasterPackCBM();
                CalcPalletCBM();
                 if(document.Form1.rdOPDimn[0].checked) {setupControlsCF();}
                if(document.Form1.rdOPDimn[1].checked) { setupControlsCM();}
			}
			
		function SetOpWtRadio(jValue)
			{
                if(document.Form1.rdOPWt == null || document.Form1.rdOPWt.length == null) return;
                document.Form1.rdOPWt[jValue].checked = true;
                document.Form1.hdOpWtDescr.value = jValue;
                document.Form1.hdWeightUnit.value = jValue;
			}
		
		function SetSampleWtRadio(jValue)
		    {
                if(document.Form1.rdWT == null || document.Form1.rdWT.length == null) return;
                document.Form1.rdWT[jValue].checked = true;
                document.Form1.hdWeightUnit.value = jValue;
            }
            
        // ====== End Validate Dates =================================================

        // ====== Call Master & Helps ================================================
		 function PBaseHelp()
            {
                if(IsBlank(document.Form1.txtPBMat2.value)) return;

                document.Form1.hdPBMat.value = document.Form1.txtPBMat2.value;
                document.Form1.txtPBMat2.value = "";
                
                var ItemID = document.Form1.hdPBMatID.value;
			    var arrItem = ItemID.split("|");
			    document.Form1.hdPBMatID.value =  arrItem[0];
			    if(arrItem.length > 1) document.Form1.hdTnaTemp.value =  arrItem[1];
            }
		 function SBaseHelp()
            {
                if(IsBlank(document.Form1.txtSBMat2.value)) return;

                document.Form1.hdSBMat.value = document.Form1.txtSBMat2.value;
                document.Form1.txtSBMat2.value = "";

                var ItemID = document.Form1.hdSBMatID.value;
			    var arrItem = ItemID.split("|");
			    document.Form1.hdSBMatID.value =  arrItem[0];
            }

            function OpenMaterialHelp1(txtID, txtText, sItemTypeID, sItemCatgID) {
            var sURL, sParam, sSearchOn;
            sItemCatgID = '';
            sItemTypeID = '';
            sParam = "OptionID=301068000&IdField="+txtID+"&TextField="+txtText+"&ItemTypeID="+sItemTypeID+"&ItemCatgID="+sItemCatgID+"&intmode=2&NAVMode=6";
            OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
            }

            function OpenMaterialHelp(txtID, txtText) {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/MaterialHelpList.aspx?IdField="+txtID+"&TextField="+txtText+"&CatgID=02&CallingRef=<%=strOptionID%>|<%=strpRowID%>")
            }
		 
        function BaseMaterial_OnHelpSelected() {
            var sID, sDs, aVal, IsChanged;

            sDs = GetValueByID('hdBMat2');
            sID = GetValueByID('hdPBMatID');
            //SetValueByID('hdPBMatID', '', ''); 
            SetValueByID('hdBMat2', '', '');
            if (IsBlank(sDs)) return;

            document.Form1.hdPBMat.value = document.Form1.hdBMat2.value;

            aVal = sID.split('|');
            if (aVal.length < 2) return;

	        IsChanged = allTrim(GetValueByID('hdBMatID')) != allTrim(aVal[0]);

            SetValueByID('hdPBMat', '', sDs);
            SetValueByID('hdPBMatID', '', allTrim(aVal[0]));
            SetValueByID('hdTnaTemp', '', allTrim(aVal[1]));
			    
	        if(!IsChanged) return;

            <% If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Response.Write("return;" & vbNewLine)  %>

            SampleCostsheetMaterial_UpdateSampleCostsheetMaterial();

            <% If intPackCalculation > 0 Then %>
                    jsChangePackType();
            <% End If %>
        }

        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function PrintStyleSheet()
		    {
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID & "|" & dtHdr.Rows(0).Item("SRRateRowID")%>&rptType=STYLESHEET");
				return;
            }  
            function PrintLabel()
		    {
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID & "|" & dtHdr.Rows(0).Item("SRRateRowID")%>&rptType=PRINTLABEL");
				return;
            }   
        function CallComments(jRowID, jType)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType=61&ContextString="+jType+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                    
            }
        function CallEnclosures(jRowID, jType)
            {
               window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType=61&ContextString="+jType+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'ASSONAV' :     // Customer
    		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jRowID+"&AssoType="+jRowID+"&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=99&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
				    case 'MM' :     // Material Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&intmode=2");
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
                    case 'HIS':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplNav.aspx?OptionID=<%=strOptionID%>&mode=&RefID="+jRowID+"&DtlID=&ItemID=");
            				break;
                    case 'COLOR':    
                            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenDetail.aspx"%>?GenID='+jType+"&MainID=&pRowID="+jRowID+"&Mode=2&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=180");
                            break;
                    case 'SIZE':    
                            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenDetail.aspx"%>?GenID='+jType+"&MainID=&pRowID="+jRowID+"&Mode=2&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=180");
                            break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
        function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
        function CallAsso(jGenID, jRowID, jType, hdObj)
            {
                switch (jGenID)
                    {
                        case 'ASSONAV': 
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jType+"&AssoType="+jType+"&AssoID=&Mode=&Param=1","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
                            break;
                       case 'ASSOENTRY': 
                            if(IsBlank(jRowID) && hdObj != null) jRowID = hdObj.value;
                            if(IsBlank(jRowID)) return;
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jType+"&AssoType="+jType+"&AssoID="+jRowID+"&Mode=1&Param=1","_blank","toolbar=no, status=yes, scrollbars");
                            break;
                    }
            } 

		function CopySR()
			{
			    window.location = "SmplAddEntry.aspx?OptionID=<%=strOptionID%>&SrcSRID=<%=strpRowID%>";
			}

              //======================== Costsheet ==================================================
        function ShowCSTree(jCSID, jCSType, jCSReverse) {
            ShowTree(jCSID, jCSReverse);

            objEx =  GetObjectByID('ex' +jCSID);
            if(objEx == null ) return;
            
            var jCSShow = GetDisplayStyle(objEx);
            objEx = GetObjectByID('ancCaption' +jCSID);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');

            objEx = GetObjectByID('txtCSCost' +jCSType);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');
            
        }
       
      // Added By vinay -----------------------------------------------
      function calAvailableQty()
      {
      var RQstQty=GetValueByID('txtRequestQty');
      var DsptchQty=GetValueByID('txtDispatchedQty');
      var AvailQty=RQstQty-DsptchQty;
      if (AvailQty<0)
      {
      SetValueByID('txtAvailableQty', '', 0);
      }
      else
      {
      SetValueByID('txtAvailableQty', '', AvailQty);
      }
      }

        // ====== End - Call Master & Helps ==========================================
        </script>
    </div>
    <form id='Form1' method='post' runat='server'>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>

    <% If Not blnAdvanceMode Then%>
    <table cellpadding='1' cellspacing='0' width='100%' border='0'>
       <%  FrontObject.GetPageHeader("SmplEntry", False, False, 5, 1, CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01"), "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")%>
        
        <% If lblErrorMsg.Visible Or btnSubmit.Visible Or btnDelete.Visible Then%>
        <tr height='26'>
            <td align="left" colspan="4" valign="top">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
            <td align="right" colspan="2" nowrap>
                &nbsp;
                <%
                    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") Then%>
                <input type="submit" id="btnStyleUpdate" name="btnStyleUpdate" value="Update In Style" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 100px; height: 20px" tabindex='' />
                    <%End If%>
                <%
                    If (blnEdit Or blnEditCritical Or blnEditPriceQuote Or blnEditImage Or blnEditTechnicalSpecs Or blnLogistics) And Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                        Response.Write("<input type='button' name='btnJSUpdate' id='btnJSUpdate' value='Update' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='callSubmit(0);calculateCBM();' />&nbsp;")
                    End If
                    If blnVerify Then
                        Response.Write("<input type='button' name='btnVerify' id='btnVerify' value='Verify' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px'  onclick='return ShowEmailBox();' />&nbsp;")
                    End If
                    
                    If blnEdit Or blnApprove Then
                        Response.Write("<input type='button' name='btnCopy' id='btnCopy' value='Save As...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px'  onclick='CopySR()' />&nbsp;")
                    End If
                %>

                <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px" tabindex='' />
                <%
                    If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "SAMPLEENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                    Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
                    If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                        Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='PrintStyleSheet()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                    End If
                    
                    '' For Label Print Rights and Link Added By Niraj 21-Aprl-2015- Client Source One
                    
                    If Trim(strpRowID) <> "" And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "042") Then
                        Response.Write("<input type='button' id='btnlblPrint' name='btnlblPrint' value='Print Label' onclick='PrintLabel()' class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px'/>&nbsp;")
                    End If
                %>
            </td>
        </tr>
        <%End If%>
        <!----- Customer, Department, & SO Ref -------------------------------->
        <tr>
            <td class="BorderLeft BorderBottom BorderTop questext2" nowrap="nowrap" valign="middle"
                style="width: 2%">
                <%
                    Response.Write("&nbsp;<a class='questext' href='javascript:jsCallMasterForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")'>Customer</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop" style="width: 28%">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'>" &  Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("CustomerAbbrv")), Trim(dtHdr.Rows(0).Item("Customer"))), "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop questext2" valign="middle" style="width: 12%">
                <%
                    Response.Write("&nbsp;<a class='questions' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'>Department</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop questext2 Bold" nowrap="nowrap" style="width: 28%">
                <asp:DropDownList ID="cboDepartment" runat="server" Height="22" Width="98%" CssClass="questext2">
                </asp:DropDownList>
                <%
                    If Not cboDepartment.Visible And cboDepartment.Items.Count > 0 Then
                        Response.Write("&nbsp;<span class='questext2'>" & cboDepartment.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboDepartment.Visible Then
                        Response.Write("&nbsp;")
                    End If
                    'Response.Write(dtHdr.Rows(0).Item("Department"))
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom BorderTopSilver questext2" nowrap="nowrap"
                valign="middle" style="width: 12%">
                &nbsp;SO Ref.&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom BorderTopSilver questext2" nowrap="nowrap"
                style="width: 18%">
                <%
                    Response.Write("<input type='text' id='txtSampleRef' name='txtSampleRef' maxLength='100' class='InputBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "&#39;") & "' style='width: 40%' TabIndex='51' />&nbsp;&nbsp;")
                    Response.Write("<input type='text' id='txtOrderRef' name='txtOrderRef' maxLength='100' class='InputBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "&#39;") & "' style='width: 40%' TabIndex='52' />")
                %>
                &nbsp;
            </td>
        </tr>
        <!----- Vendor, Buyer, & Sample Type ---------------------------------->
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    If blnShowVendor Then
                        Response.Write("&nbsp;<a class='questext' href='javascript:CallForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>Vendor</a>&nbsp;")
                    Else
                        Response.Write("&nbsp;<a class='questext' href='#'>Company</a>&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='hidden' id='hdCBM20' name='hdCBM20' value='" & dtCmb20.Rows(0).Item("CBM20") & "' />")
                    Response.Write("<input type='hidden' id='hdCBM40' name='hdCBM40' value='" & dtCmb40.Rows(0).Item("CBM40") & "' />")
                    Response.Write("<input type='hidden' id='hdCBM40HQ' name='hdCBM40HQ' value='" & dtCmb40HQ.Rows(0).Item("CBM40HQ") & "' />")
                    Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                    Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor"))), "'", "&#39;") & "' " _
                    & IIf(blnShowVendor, " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID)'", "") & "" _
                    & " readonly class='inputNoBorder AncHomePage' style='width:90%'  />")
                    If blnEditVendor And intMode <> 0 And blnShowVendor Then
                        Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & IIf(IsAbbrv, "961", "960") & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'  />")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;Buyer&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboBuyer" runat="server" Height="22" Width="100%" CssClass="questext2">
                </asp:DropDownList>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<a href="javascript:CallForm('338', '', '')" class="AncHomePage">Sample Type</a>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <asp:DropDownList ID="cboSampleType" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="53">
                </asp:DropDownList>
            </td>
        </tr>
        <!----- Vendor Contact, Season, & Request Date ------------------------>
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;Contact Person&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboMerch" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="12">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;<a href="javascript:CallForm('005', '', '')" class="questions">Season</a>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboSeason" runat="server" Height="22" Width="100%" CssClass="questext2 Bold"
                    TabIndex="14">
                </asp:DropDownList>
                <%
                    If Not cboSeason.Visible And cboSeason.Items.Count > 0 Then
                        Response.Write("&nbsp;<span class='questext2'>" & cboSeason.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not cboSeason.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<%=CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21")%>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <% 				    
                    Response.Write("<input id='hdTnADays' name='hdTnADays' type='hidden' value='" & Val(dtHdr.Rows(0).Item("TnADays")) & "' />")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT")), , intMode > 0, True, , True, "OnChangeRequestDate()"))
                    Response.Write("<input id='hdReciptDate2' name='hdReciptDate2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT")) & "' />")
                %>
            </td>
        </tr>
        <!----- Factory, Theme & Required by Date ----------------------->
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a class='questext' href='javascript:CallForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61") & "</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%  
                    Response.Write("<input type='hidden' id='hdVendorID2' name='hdVendorID2' value='" & dtHdr.Rows(0).Item("VendorID2") & "' />")
                    Response.Write("<input id='hdVendor2' name='hdVendor2' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;") & "' " _
                    & " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID2)' " _
                    & " readonly class='inputNoBorder questext2' style='width:90%' />")
                    If intMode <> 0 Then
                        Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor2" & Chr(34) & ", " & Chr(34) & "hdVendorID2" & Chr(34) & ")' alt='Select Vendor Factory' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'  />")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "007" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
                    Response.Write("" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & "</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <%--<td nowrap class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input id='hdTheme' name='hdTheme' type='text' value='" & Replace(dtHdr.Rows(0).Item("ThemeDescr"), "'", "&#39;") & "' readonly class='inputNoBorder questext2' style='width:90%'>")
                    Response.Write("<input type='hidden' id='hdThemeID' name='hdThemeID' value='" & dtHdr.Rows(0).Item("ThemeID") & "' /> ")
                    If intMode <> 0 Then
                        Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "973" & Chr(34) & ", " & Chr(34) & "hdTheme" & Chr(34) & ", " & Chr(34) & "hdThemeID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='153' />")
                    End If
                %>
            </td>--%>

            <%--Added By Niraj For Theme AutoComplete 27 May 2015--%>

            <td nowrap class="BorderLeft BorderBottom questext2" style="width: 30%">
                <%
                    
                       
                    Response.Write("<input id='hdTheme' name='hdTheme' type='text' value='" & Replace(dtHdr.Rows(0).Item("ThemeDescr"), "'", "&#39;") & "' " & IIf(intThemeHelp = 2, "readonly", "") & " class='InputBorder Questions' style='width:85%' TabIndex='68'/>")
                    Response.Write("<input type='hidden' id='hdThemeID' name='hdThemeID' value='" & dtHdr.Rows(0).Item("ThemeID") & "' /> ")
                    Response.Write("<input type='hidden' id='hdThemeDescr' name='hdThemeDescr' value='" & dtHdr.Rows(0).Item("ThemeDescr") & "' /> ")
                    Response.Write("<input type='hidden' id='hdThemeidOld' name='hdThemeidOld' value='" & dtHdr.Rows(0).Item("ThemeID") & "' /> ")
                    If intMode <> 0 Then
                        Response.Write("<img style='cursor: pointer; display: " & IIf(intThemeHelp = 1, "none", "") & "' onclick='OpenHelp(" & Chr(34) & "973" & Chr(34) & ", " & Chr(34) & "hdTheme" & Chr(34) & ", " & Chr(34) & "hdThemeID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='' />")
                    End If
                %>
            </td>

            <%--End--%>
            <td nowrap class="BorderLeftSilver BorderBottom questext2" valign="middle" style="width: 18">
                &nbsp;<%= IIf(CommonFxn.User.ContactType = 2, "", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22"))%>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtReqDt", "hdReqDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt")), , intMode > 0 AndAlso CommonFxn.User.ContactType <> 2, True, , True, "OnChangeRequiredByDate(1)", , , , "ErrorMessage Bold", IIf(CommonFxn.User.ContactType = 2, "visibility: hidden;", "")))
                    Response.Write("<input id='hdReqDt2' name='hdReqDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt")) & "' />")
                %>
            </td>
        </tr>
        <%--==========================Added By Vinay Rai For PO ref On 14-Jun-2017========================--%>
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;Po Ref.&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2"  style="width: 28%">
                <%  
                   
                    Response.Write("<input type='text' id='txtPoRef' name='txtPoRef' maxLength='100' class='InputBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("PORef")), "'", "&#39;") & "' style='width: 90%' TabIndex='69' />")
                %>
            </td>
             <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left'
            valign='middle' style="width: 2%">
            
            <% If blnPaymentType Then%>
            Sample Payment Type&nbsp;
            <%End If%>
            
        </td>
        <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>
            <% If blnPaymentType Then%>
            <asp:DropDownList ID="cboPaymentType" runat="server" Width="100%" CssClass="questext2" Visible="true"
                Height="22px" TabIndex="24">
                <asp:ListItem Text="[Not Selected]" Value="0"></asp:ListItem>
                <asp:ListItem Text="Free" Value="1"></asp:ListItem>
                <asp:ListItem Text="Paid" Value="2"></asp:ListItem>
                <asp:ListItem Text="Adjust Against PO Invoice" Value="3"></asp:ListItem>
            </asp:DropDownList>
            <%End If%>
        </td>
           <td class="BorderLeft BorderBottom questext2" colspan="3"></td>
        </tr>
        <!----- MR, Style No. & Vendor's Target ----------------------->
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    intExShowSampleHeader = FrontObject.GetFormConfig(dtFormConfig, "SampleHdr")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "SampleHdr" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgSampleHdr' id='exImgSampleHdr' />")

                    Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "SampleHdr" & Chr(34) & ")'/>")
                    '' Response.Write("&nbsp;<a href=javascript:CallForm('LR','','01') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("MRTeam") & Chr(34) & ")'>" & Replace(dtHdr.Rows(0).Item("MR"), "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;<a href="javascript:CallForm('ITEM', '', '')" class="questext">Style No.</a>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "&#39;") & "</a>")
                    Else
                        Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2), "'", "&#39;") & "</a>")
                    End If
                        
                    Dim strStatusValue, strToolTip As String
                    strStatusValue = IIf(dtHdr.Rows(0).Item("Status") = "20", "Approved", IIf(dtHdr.Rows(0).Item("Status") = "50", "Archieve", IIf(dtHdr.Rows(0).Item("Status") = "65", "Cancel", "")))
                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "65" And Trim(dtHdr.Rows(0).Item("SRCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("SRCancelReasonDescr")), "'", "&#039;") & "]'", "")
                    End If
                    Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strStatusValue & "</sup></span>")
                    '---------------------------------------------------------------------------
                        
                    If dtHdr.Rows(0).Item("ColorApplicable") = 1 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "" Then
                        Response.Write("&nbsp;<span class='questext2 Bold'>" & dtHdr.Rows(0).Item("ColorDescr") & "</span>")
                        ' Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "010" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>" & dtHdr.Rows(0).Item("ColorDescr") & "</a>")
                    End If
                %>
                &nbsp;
                <asp:DropDownList ID="cboSize" runat="server" Height="22" Width="50px" CssClass='questext2'
                    TabIndex="27">
                </asp:DropDownList>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">&nbsp;Vendor's Target&nbsp;</td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtVendorTargetDt", "hdVendorTargetDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorTargetDt")), , intMode > 0, True, , True, "OnChangeVendorTargetDate()"))
                %>
            </td>
        </tr>
        <!----- Team, Brief Description & Padding Days ------------------------------->
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;<%="" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "" %>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    strQry = Trim(dtHdr.Rows(0).Item("Team"))
                    If InStr(strQry, Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))) < 1 Then strQry &= " - " & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("TeamID") & Chr(34) & ")'>" & Replace(strQry, "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22"))%>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' name='txtItemBriefDescr' id='txtItemBriefDescr' maxlength='100' id='txtItemBriefDescr' value='" & Replace(dtHdr.Rows(0).Item("ItemBriefDescr"), "'", "&#039;") & "'readOnly class='InputNoBorder questext2' style='width:99%'  />")
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<% = iif(CommonFxn.User.ContactType=2,"","Padding&nbsp;") %>
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write("<input id='txtPaddingDays' name='txtPaddingDays' type='text' maxLength='4' value='" & Val(dtHdr.Rows(0).Item("PaddingDays")) & "' onblue='OnChangeRequiredByDate(2)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2'  style='" & IIf(CommonFxn.User.ContactType = 2, "visibility: hidden;width:40px;Text-Align:Right", "width:40px;Text-Align:Right") & "' TabIndex='65' />")
                    Response.Write("<input id='hdPaddingDays' name='hdPaddingDays' type='hidden' value='" & Val(dtHdr.Rows(0).Item("PaddingDays")) & "' />")
                    Response.Write("<span class='questext2'>&nbsp;" & IIf(Val(CommonFxn.User.ContactType) <> 2, "days", "") & "</span>")
                %>
                &nbsp;
            </td>
        </tr>
        <!----- QR, Customer Reference & TnA End Date ----------------------->
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','03') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboQR" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="21">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17"))%>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtCustRefNo' name='txtCustRefNo' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("CustRefNo"), "'", "&#39;") & "' style='width: 99%' TabIndex='31' />")
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;T &amp; A End Date&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtTnAEndDt", "hdTnAEndDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TnAEndDt")), , False And intMode > 0, True))
                %>
            </td>
        </tr>
        <!----- LR, Article No. & Original Request ----------------------->
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','02') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboLR" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="22">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~16"))%>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtCustRefNo2' name='txtCustRefNo2' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("CustRefNo2"), "'", "&#39;") & "' style='width: 99%' TabIndex='32' />")
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;Original Request&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtOCRecvd", "hdOCRecvd", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecvdDt")), , intMode > 0, True))
                %>
            </td>
        </tr>
        <!----- QPA, Vendor Reference, & _________ -------------------------->
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','04') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboQPA" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="23">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")) %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtVenRefNo' name='txtVenRefNo' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("VenRefNo"), "'", "&#39;") & "' style='width: 99%' TabIndex='33' />")
                %>
            </td>
             <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left' valign='middle' style="width: 2%">&nbsp;Sample Cost&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>
                <%
                    Response.Write("<input type='text' id='txtSampleCost' name='txtSampleCost' value='" & Format(dtHdr.Rows(0).Item("SmplCost"), "##0.##") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:110px;text-align:Right' TabIndex='71' />")
                %>
                &nbsp;
            </td>
        </tr>
        <!----- Designer, BarCode, & Sample Cost ------------------------------>
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;<%=IIf(cboDesigner.Visible, "Designer", "")%>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="cboDesigner" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="24">
                </asp:DropDownList>
                <%If Not cboDesigner.Visible Then Response.Write("&nbsp;")%>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
                &nbsp;BarCode&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
                &nbsp;
                <%
                    Response.Write("<input type='text' id='txtUPC'  name='txtUPC' maxLength='10' class='InputBorder questext2' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtUPC, document.Form1.txtItemBarCode)' ", "readonly") & " value=" & IIf(Trim(dtHdr.Rows(0).Item("UPC")) = "", "UPC", Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "&#39;")) & " style='width:40px;text-align:left' TabIndex='34' />")
                    Response.Write("<span>&nbsp;<font color='Silver'>|</font></span>")
                    Response.Write("<input type='text' id='txtUPCValue' name='txtUPCValue' maxLength='50' class='InputBorder questext2' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtUPCValue, document.Form1.txtItemBarCodeValue)' ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("UPCValue"), "'", "&#39;") & "' style='width:90px;text-align:left' TabIndex='35' />")
                %>
            </td>
             <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">&nbsp;Sample Status&nbsp;</td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtSampleStatusDescr' name='txtSampleStatusDescr' value='" & Replace(dtHdr.Rows(0).Item("SampleStatusDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " maxlength='250' class='InputNoBorder questext2' style='width:99%' TabIndex='101' />")
                %>
            </td>
        </tr>
        <!----- _________, Sample Status, & Dispatched Qty ------------------------>
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
        <% If blnDisplayBlncQty Then%>
           <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">&nbsp;Request Qty&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>               
                <%
                    Response.Write("<input type='text' id='txtRequestQty' name='txtRequestQty' value='" & Format(dtHdr.Rows(0).Item("RequestQty"), "##0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0),calAvailableQty()' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right'  />")
                %>
            </td>
            <% End If %>
              <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left' valign='middle' style="width: 2%">&nbsp;Qty Dispatched&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>               
                <%
                    Response.Write("<input type='text' id='txtDispatchedQty' name='txtDispatchedQty' value='" & Format(dtHdr.Rows(0).Item("DispatchedQty"), "##0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0) ,calAvailableQty()' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' />")
                %>
            </td>
            <%  If blnDisplayBlncQty Then %>
            <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left' valign='middle' style="width: 2%">&nbsp;Qty Available&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>               
                <%
                    Dim intDespatchQty As Integer=Val(Format(dtHdr.Rows(0).Item("DispatchedQty"), "##0"))
                    Dim intRequestQty As Integer = Val(Format(dtHdr.Rows(0).Item("RequestQty"), "##0"))
                    Dim intAvailableQty As Integer = Val(Format(dtHdr.Rows(0).Item("RequestQty"), "##0"))-Val(Format(dtHdr.Rows(0).Item("DispatchedQty"), "##0"))
                    intAvailableQty=IIf(intAvailableQty<0,0,intAvailableQty)
                    Response.Write("<input type='text' id='txtAvailableQty' name='txtAvailableQty' value='" & Format(intAvailableQty, "##0") & "'    class='InputBorder XXSmall' style='width:50px;text-align:right' readonly />")
                %>
            </td>
            <% End If %>
        </tr>

        <!-----------------------------Production Lead Time and MOQ------------------------------------------------------------------>
        <% If CommonFxn.GetValidationValue("105") > 0 Then   %>
        <tr>
         <%
             Response.Write("<id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                 Production Lead Time(in Day's)&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%"> 
                <%
                    Response.Write("<input type='text' id='txtPLT' name='txtPLT' value='" & Replace(dtHdr.Rows(0).Item("PLT"), "'", "&#39;") & "' maxlength='250' class='InputNoBorder questext2' style='width:50%;text-align:right' TabIndex='101' />")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
                &nbsp;Minimum Ordr Qty(MOQ)&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
              
                <%
                    Response.Write("<input type='text' id='txtMOQ' name='txtMOQ' value='" & Replace(dtHdr.Rows(0).Item("MOQ"), "'", "&#39;") & "' maxlength='250' class='InputNoBorder questext2' style='width:50%;text-align:right' TabIndex='101' />")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" colspan="3"></td>
        </tr>
        <% End If%>
        <!------------------- --------------------------------------------->

        <!----- CAPTIONS - Order Projetion, Base Material,  & Sample Description ----------------------->
        <tr>
            <td class="BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold SmallCaps" nowrap="nowrap" align='center' valign="middle" colspan='2' style="width: 30%">
                &nbsp;Order Projections&nbsp;
            </td>
            <td class="BorderTopSilver silver questext2 Bold SmallCaps" nowrap="nowrap" align='center'
                valign="middle" colspan='2' style="width: 30%">
                &nbsp;Sample Description&nbsp;
            </td>

            <td class="BorderLeftSilver BorderTopSilver BorderRightSilver BorderBottom silver questext2 Bold SmallCaps" nowrap="nowrap" align='center' valign="middle" colspan='2' style="width: 30%">
                &nbsp;
                <%
                    Response.Write("<a class='AncHomePage SmallCaps' href='javascript:CallForm(" & Chr(34) & "MM" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Base Material</a>")
                %>
                &nbsp;
            </td>
        </tr>
        <!------ Primary Base Material , Sample Description 0, & Projected Order Season ----------------------->
        <tr>
            <!------ Order Projection Details ----->
            <td nowrap width='30%' colspan='2' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
               <table cellpadding='1' cellspacing='0' width='100%' border='0'>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Qty&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input type='text' id='txtExpOrderQty' name='txtExpOrderQty' value='" & Format(dtHdr.Rows(0).Item("ExpOrderQty"), "##0.####") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:103px;text-align:right' TabIndex='72' />")
                            %>
                        </td>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Value&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input type='text' id='txtExpOrderValue' name='txtExpOrderValue' value='" & Format(dtHdr.Rows(0).Item("ExpOrderValue"), "##0.####") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:103px;text-align:right' TabIndex='73' />")
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Order By&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtExpOrderDt", "hdExpOrderDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderDt")), , intMode > 0))
                            %>
                        </td>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Ship By&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtExpOrderShipDt", "hdExpOrderShipDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderShipDt")), , intMode > 0))
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >
                            &nbsp;<a href="javascript:CallForm('005', '', '')" class="questions">Season</a>&nbsp;
                        </td>
                        <td nowrap colspan="3" width='48%' class="BorderTop questext2">
                            <asp:DropDownList ID="cboPOSeason" runat="server" Height="22" Width="98%" CssClass="questext2" TabIndex="14">
                            </asp:DropDownList>
                            <%
                                If Not cboPOSeason.Visible And cboPOSeason.Items.Count > 0 Then
                                    Response.Write("&nbsp;<span class='questext2'>" & cboPOSeason.SelectedItem.Text & "</span>&nbsp;")
                                ElseIf Not cboPOSeason.Visible Then
                                    Response.Write("&nbsp;")
                                End If
                            %>
                        </td>
                    </tr>
               </table>
            </td>
            <!--- END --- Order Projection Details ----->

            <!------ Sample Description ----->
            <td nowrap width='30%' colspan='2' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
                <textarea id='txtStyleDescr' name='txtStyleDescr' tabindex='38' rows='4' class='inputNoBorder'
                    style='width: 96%' onblur='javascript:CheckTextAreaLength(this,2000)' <%=iif(intMode=0," readOnly ", "")%>><%=dtHdr.Rows(0).Item("ItemDescr")%></textarea>
            </td>
            <!--- END --- Sample Description ----->

            <!------ Base Material Details ----->
            <td nowrap width='30%' colspan='2' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
               <table cellpadding='1' cellspacing='0' width='100%' border='0'>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Primary&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdPBMat' name='hdPBMat' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("PBaseMaterialDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2 Bold' style='width:120px' />")
                                Response.Write("<input id='txtPBMat2' name='txtPBMat2' type='text' value='' readonly style='width:0px;height:0px' onfocus='PBaseHelp() '/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PBaseMaterial") & "' name='hdPBMatID' id='hdPBMatID'/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PBaseMaterialCatgID") & "' name='hdTnaTemp' id='hdTnaTemp'>")
                                Response.Write("<input type='hidden' name='hdBMatID2' id='hdBMatID2' value='' />")
                                Response.Write("<input type='text' id='hdBMat2' name='hdBMat2' value='' style='width:0px; height: 0px' onfocus='BaseMaterial_OnHelpSelected()' />")
                                If intMode <> 0 Then
                                    Response.Write("<IMG style='CURSOR: pointer' onclick='OpenMaterialHelp(" & Chr(34) & "hdPBMatID" & Chr(34) & "," & Chr(34) & "hdBMat2" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
                                End If
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Secondary&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdSBMat' name='hdSBMat' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("SBaseMaterialDescr"), "'", "&#39;") & "' readonly class='inputNoBorder questext2' style='width:120px' />")
                                Response.Write("<input id='txtSBMat2' name='txtSBMat2' type='text' value='' readonly style='width:0px;height:0px' onfocus='SBaseHelp()'/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("SBaseMaterial") & "' name='hdSBMatID' id='hdSBMatID'/>")
                                If intMode <> 0 Then
                                    Response.Write("<IMG style='CURSOR: pointer' onclick='OpenMaterialHelp(" & Chr(34) & "hdSBMatID" & Chr(34) & "," & Chr(34) & "txtSBMat2" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='' />")
                                End If
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >
                            <%= "&nbsp;<a class='questext' href='javascript:EditGenDef(" & Chr(34) & "TA" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Production Route</a>&nbsp;"%>
                        </td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdTna' name='hdTna' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("ProdRoute"), "'", "&#39;") & "' readonly class='inputNoBorder AncHomePage' style='width:115px; cursor :pointer' onclick=OpenTna()>")
                                Response.Write("<input type=hidden value='" & dtHdr.Rows(0).Item("TnAID") & "' name='hdTnaID' id='hdTnaID' TabIndex='15' > ")
                                If intMode <> 0 Then
                                    Response.Write("&nbsp;<img style='cursor: pointer' onclick='OpenTnaHelp(0)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex=''>")
                                End If
                            %>
                        </td>
                    </tr>
               </table>
            </td>
            <!--- END --- Base Material Details ----->
        </tr>

        <%
            If blnApprove Or (blnEdit And CommonFxn.User.ContactType <> 2) Then
                Response.Write("<tr><td class='FourPX' colspan='6'>&nbsp;</td></tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='6' align='center' valign='middle'>")

                If blnApprove And Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                    Response.Write("<input type='button' name='btnJSApprove' id='btnJSApprove' value='Approve Sample' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(20)' />")
                    Response.Write("<input type='button' name='btnJSCancel' id='btnJSCancel' value='Cancel / Drop Style' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(340)' />")
                End If
                If (blnEdit Or blnApprove) And CommonFxn.User.ContactType <> 2 Then
                    Response.Write("<input type='button' name='btnJSChangeRequest' id='btnJSChangeRequest' value='Change Request Received' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(50)' />")
                End If

                If blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 0 Then
                    Response.Write("<input type='button' name='btnJSRework' id='btnJSRework' value='Rework' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(343)' />")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
              
            End If
        %>
        <tr>
            <td class='FourPX' colspan='6'>
                &nbsp;
            </td>
        </tr>
        <tr bgcolor="lightyellow">
            <td align='center' valign='middle' colspan='6'>
                <%
                    Dim blnCompliant As Boolean
                    blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                    Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questions", "ErrorMessage Bold") & "'>")
                    Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")


                    'Written By Ashish Junior to Handle Critical Analysis if it is Hidden on form
                    
                    'Previous Commented by Ashish Junior
                    'Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    'Response.Write("<a href='#TechSpecs' class='questext2' id='TechSpecs1'>Specifications</a>")
                    'Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    'Response.Write("<a href='#exHdrCriticalAnalysisAndCallOuts' class='questext2' id='A1'>Critical Analysis</a>")
                    
                    'New
                    'Techincal Specifications
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "TechncalSpecification")
                    If (intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand Or intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Collapse) Then
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='#exHdrTechncalSpecification' class='questions' id='TechSpecs1'>Specifications</a>")
                    End If
                    
                    'Critical Analysis And Call Outs
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CriticalAnalysisAndCallOuts")
                    If (intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand Or intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Collapse) Then
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='#exHdrCriticalAnalysisAndCallOuts' class='questions' id='A1'>Critical Analysis</a>")
                    End If
                    'End By Ashish junior
		       
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & ")' class='questions'>T &amp; A</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "HIS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & ")' class='questions'>History</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                    Dim strCommText, strCommStyle As String
                    strCommText = "" : strCommStyle = ""
                    strCommText = POFxn.GetCommentText("61", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                    Response.Write("<a href='javascript:CallComments(" & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & "SR " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & " - " & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2) & " " & Trim(dtHdr.Rows(0).Item("ColorDescr")) & Chr(34) & ")' class='" & strCommStyle & "'>" & strCommText & "</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                
                    Response.Write("<a href='javascript:CallEnclosures(" & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & "SR " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & " - " & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2) & " " & Trim(dtHdr.Rows(0).Item("ColorDescr")) & Chr(34) & ")' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                    Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                    If dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0 Then
                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                    End If
                %>
            </td>
        </tr>


        
        <tr>
            <td class='ElevenPX' colspan='6'>
                &nbsp;
            </td>
        </tr>
    </table>
    <%Else%>
    <table cellpadding='1' cellspacing='0' width='100%' border='0'>
   <%  FrontObject.GetPageHeader("SmplEntry", False, False, 5, 1, CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01"), "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")%>
        
        <% If lblErrorMsg.Visible Or btnSubmit.Visible Or btnDelete.Visible Then%>
        <tr height='26'>
            <td align="left" colspan="4" valign="top">
                <asp:Label ID="Label1" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
            <td align="right" colspan="2" nowrap>
                &nbsp;
                <%
                    If (blnEdit Or blnEditCritical Or blnEditPriceQuote Or blnEditImage Or blnEditTechnicalSpecs Or blnLogistics) And Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                        Response.Write("<input type='button' name='btnJSUpdate' id='btnJSUpdate' value='Update' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='callSubmit(0)' />")
                    End If
                    If blnEdit Or blnApprove Then
                        Response.Write("<input type='button' name='btnCopy' id='btnCopy' value='Save As...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px'  onclick='CopySR()' />&nbsp;")
                    End If
                %>
                <input type="submit" id="Submit1" name="btnDelete" value="Delete" runat="server"
                    class="InputButtonBorder XXSmall" style="width: 60px; height: 20px" tabindex='194' />
                <%
                    If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "SAMPLEENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                    Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
                    If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                        Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='PrintStyleSheet()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                    End If
                %>
            </td>
        </tr>
        <%End If%>
        <!----- Customer, Department, & SO Ref -------------------------------->
        <tr>
            <td class="BorderLeft BorderBottom BorderTop questext2" nowrap="nowrap" valign="middle"
                style="width: 2%">
                <%
                    Response.Write("&nbsp;<a class='questext' href='javascript:jsCallMasterForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")'>Customer</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop" style="width: 28%">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'>" &  Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("CustomerAbbrv")), Trim(dtHdr.Rows(0).Item("Customer"))), "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop questext2" valign="middle" style="width: 12%">
                <%
                    Response.Write("&nbsp;<a class='questions' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'>Department</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom BorderTop questext2 Bold" nowrap="nowrap" style="width: 28%">
                <asp:DropDownList ID="AdvcboDepartment" runat="server" Height="22" Width="98%" CssClass="questext2">
                </asp:DropDownList>
                <%
                    If Not AdvcboDepartment.Visible And AdvcboDepartment.Items.Count > 0 Then
                        Response.Write("&nbsp;<span class='questext2'>" & AdvcboDepartment.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not AdvcboDepartment.Visible Then
                        Response.Write("&nbsp;")
                    End If
                    'Response.Write(dtHdr.Rows(0).Item("Department"))
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom BorderTopSilver questext2" nowrap="nowrap"
                valign="middle" style="width: 12%">
                &nbsp;SO Ref.&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom BorderTopSilver questext2" nowrap="nowrap"
                style="width: 18%">
                <%
                    Response.Write("<input type='text' id='txtSampleRef' name='txtSampleRef' maxLength='100' class='InputBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "&#39;") & "' style='width: 40%' TabIndex='51' />&nbsp;&nbsp;")
                    Response.Write("<input type='text' id='txtOrderRef' name='txtOrderRef' maxLength='100' class='InputBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "&#39;") & "' style='width: 40%' TabIndex='52' />")
                %>
                &nbsp;
            </td>
        </tr>
        <!----- Vendor, Buyer, & Sample Type ---------------------------------->
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    If blnShowVendor Then
                        Response.Write("&nbsp;<a class='questext' href='javascript:CallForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>Vendor</a>&nbsp;")
                    Else
                        Response.Write("&nbsp;<a class='questext' href='#'>Company</a>&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                   
                    Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                    Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor"))), "'", "&#39;") & "' " _
                    & IIf(blnShowVendor, " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID)'", "") & "" _
                    & " class='inputNoBorder AncHomePage' style='width:90%'  />")
                    If blnEditVendor And intMode <> 0 And blnShowVendor Then
                        Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & IIf(IsAbbrv, "961", "960") & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'  />")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;Buyer&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboBuyer" runat="server" Height="22" Width="100%" CssClass="questext2">
                </asp:DropDownList>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<a href="javascript:CallForm('338', '', '')" class="AncHomePage">Sample Type</a>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <asp:DropDownList ID="AdvcboSampleType" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="53">
                </asp:DropDownList>
            </td>
        </tr>
        <!----- Vendor Contact, Season, & Request Date ------------------------>
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;Contact Person&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboMerch" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="12">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                &nbsp;<a href="javascript:CallForm('005', '', '')" class="questions">Season</a>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboSeason" runat="server" Height="22" Width="100%" CssClass="questext2 Bold"
                    TabIndex="14">
                </asp:DropDownList>
                <%
                    If Not AdvcboSeason.Visible And AdvcboSeason.Items.Count > 0 Then
                        Response.Write("&nbsp;<span class='questext2'>" & AdvcboSeason.SelectedItem.Text & "</span>&nbsp;")
                    ElseIf Not AdvcboSeason.Visible Then
                        Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<%=CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21")%>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <% 				    
                    Response.Write("<input id='hdTnADays' name='hdTnADays' type='hidden' value='" & Val(dtHdr.Rows(0).Item("TnADays")) & "' />")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT")), , intMode > 0, True, , True, "OnChangeRequestDate()"))
                    Response.Write("<input id='hdReciptDate2' name='hdReciptDate2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT")) & "' />")
                %>
            </td>
        </tr>
        <!----- Factory, Theme & Required by Date ----------------------->
        <tr>
        
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "007" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
                    Response.Write("" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & "</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <td nowrap class="BorderLeft BorderBottom questext2" style="width: 30%">
                <%
                    
                       
                    Response.Write("<input id='hdTheme' name='hdTheme' type='text' value='" & Replace(dtHdr.Rows(0).Item("ThemeDescr"), "'", "&#39;") & "' " & IIf(intThemeHelp = 2, "readonly", "") & " class='InputBorder Questions' style='width:93%' TabIndex='68'/>")
                    Response.Write("<input type='hidden' id='hdThemeID' name='hdThemeID' value='" & dtHdr.Rows(0).Item("ThemeID") & "' /> ")
                    Response.Write("<input type='hidden' id='hdThemeDescr' name='hdThemeDescr' value='" & dtHdr.Rows(0).Item("ThemeDescr") & "' /> ")
                    Response.Write("<input type='hidden' id='hdThemeidOld' name='hdThemeidOld' value='" & dtHdr.Rows(0).Item("ThemeID") & "' /> ")
                    If intMode <> 0 Then
                        Response.Write("<img style='cursor: pointer; display: " & IIf(intThemeHelp = 1, "none", "") & "' onclick='OpenHelp(" & Chr(34) & "973" & Chr(34) & ", " & Chr(34) & "hdTheme" & Chr(34) & ", " & Chr(34) & "hdThemeID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='153' />")
                    End If
                %>
            </td>
            <td nowrap class="BorderLeftSilver BorderBottom questext2" valign="middle" style="width: 18">
                &nbsp;<%= IIf(CommonFxn.User.ContactType = 2, "", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22"))%>&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtReqDt", "hdReqDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt")), , intMode > 0 AndAlso CommonFxn.User.ContactType <> 2, True, , True, "OnChangeRequiredByDate(1)", , , , "ErrorMessage Bold", IIf(CommonFxn.User.ContactType = 2, "visibility: hidden;", "")))
                    Response.Write("<input id='hdReqDt2' name='hdReqDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt")) & "' />")
                %>
            </td>
             <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">&nbsp;Vendor's Target&nbsp;</td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtVendorTargetDt", "hdVendorTargetDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorTargetDt")), , intMode > 0, True, , True, "OnChangeVendorTargetDate()"))
                %>
            </td>
            
        </tr>

        <!----- MR, Style No. & Vendor's Target ----------------------->
        <tr>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    intExShowSampleHeader = FrontObject.GetFormConfig(dtFormConfig, "SampleHdr")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "SampleHdr" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgSampleHdr' id='exImgSampleHdr' />")

                    Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "SampleHdr" & Chr(34) & ")'/>")
                    '' Response.Write("&nbsp;<a href=javascript:CallForm('LR','','01') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom BorderRight questext2" style="width: 28%" colspan="5">
                <%
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("MRTeam") & Chr(34) & ")'>" & Replace(dtHdr.Rows(0).Item("MR"), "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
           
           
        </tr> 

        <!----- LR, Article No. & Original Request ----------------------->
            <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
              <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;<% = iif(CommonFxn.User.ContactType=2,"","Padding&nbsp;") %>
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write("<input id='txtPaddingDays' name='txtPaddingDays' type='text' maxLength='4' value='" & Val(dtHdr.Rows(0).Item("PaddingDays")) & "' onblue='OnChangeRequiredByDate(2)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2'  style='" & IIf(CommonFxn.User.ContactType = 2, "visibility: hidden;width:40px;Text-Align:Right", "width:40px;Text-Align:Right") & "' TabIndex='65' />")
                    Response.Write("<input id='hdPaddingDays' name='hdPaddingDays' type='hidden' value='" & Val(dtHdr.Rows(0).Item("PaddingDays")) & "' />")
                    Response.Write("<span class='questext2'>&nbsp;" & IIf(Val(CommonFxn.User.ContactType) <> 2, "days", "") & "</span>")
                %>
                &nbsp;
            </td>
             <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;T &amp; A End Date&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtTnAEndDt", "hdTnAEndDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TnAEndDt")), , False And intMode > 0, True))
                %>
            </td>
            <td class="BorderLeftSilver BorderBottom questext2" nowrap="nowrap" valign="middle"
                style="width: 12%">
                &nbsp;Original Request&nbsp;
            </td>
            <td class="BorderLeft BorderRightSilver BorderBottom questext2" nowrap="nowrap" style="width: 18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtOCRecvd", "hdOCRecvd", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecvdDt")), , intMode > 0, True))
                %>
            </td>
        </tr>
       
        <!----- Designer, BarCode, & Sample Cost ------------------------------>
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            
            


             <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22"))%>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
               <%-- <%
                    Response.Write("<input type='text' name='txtItemBriefDescr' id='txtItemBriefDescr' maxlength='100' id='txtItemBriefDescr' value='" & Replace(dtHdr.Rows(0).Item("ItemBriefDescr"), "'", "&#039;") & "'readOnly class='InputNoBorder questext2' style='width:99%' TabIndex='155' />")
                %>--%>

                 <%
                     Response.Write("<textarea name='txtItemBriefDescr' rows='2' id='txtItemBriefDescr' maxlength='100' id='txtItemBriefDescr' readOnly class='InputNoBorder questext2' style='width:99%'  />" & Replace(dtHdr.Rows(0).Item("ItemDescrItm"), "'", "&#039;") & "</textarea>")
                %>

            </td>

            <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left' valign='middle' style="width: 2%">&nbsp;Sample Cost&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>
                <%
                    Response.Write("<input type='text' id='txtSampleCost' name='txtSampleCost' value='" & Format(dtHdr.Rows(0).Item("SmplCost"), "##0.##") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:110px;text-align:Right' TabIndex='71' />")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 12%">&nbsp;Sample Status&nbsp;</td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtSampleStatusDescr' name='txtSampleStatusDescr' value='" & Replace(dtHdr.Rows(0).Item("SampleStatusDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " maxlength='250' class='InputNoBorder questext2' style='width:99%' TabIndex='101' />")
                %>
            </td>
        </tr>
        <!----- _________, Sample Status, & Dispatched Qty ------------------------>
        <%
            Response.Write("<tr id='exSampleHdr' name='exSampleHdr' " _
                & " style='display: " & IIf(intExShowSampleHeader = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        %>
            
            
            <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left' valign='middle' style="width: 2%">&nbsp;Qty Dispatched&nbsp;</td>
            <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>               
                <%
                    Response.Write("<input type='text' id='txtDispatchedQty' name='txtDispatchedQty' value='" & Format(dtHdr.Rows(0).Item("DispatchedQty"), "##0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='109' />")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign='middle' nowrap="nowrap" style="width: 2%" >
                &nbsp;<%=IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) > 0, "Designer", "")%>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2"  valign='middle' style="width: 28%">
              
                <asp:DropDownList ID="AdvcboDesigner" runat="server" Width="100%" Visible="false" Height="22px"
                    TabIndex="24">
                </asp:DropDownList>

                <%
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                        
                        'For Designer
                        Response.Write("<input id='txtDesigner' name='txtDesigner' valign='middle' type='text' height='22' value='" & Replace(dtHdr.Rows(0).Item("DesignerDescr"), "'", "&#39;") & "' class='questext2' style='width:99%'/>")
                        'Response.Write("<input type='hidden' id='hdDesignerID' name='hdCboID' value='" & dtHdr.Rows(0).Item("DesignerTeamID") & "' /> ")
                        'Response.Write("<input type='hidden' id='hdDesignerDescr' name='hdCboDescr' value='" & dtHdr.Rows(0).Item("DesignerDesc") & "' /> ")
                        'Response.Write("<input type='hidden' id='hdDesigneridOld' name='hdCboidOld' value='" & dtHdr.Rows(0).Item("DesignerTeamID") & "' /> ")
                        
                        'ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 1 Then
                        
                        '    'For Mr Team
                        
                        '    Response.Write("<input id='hdDesigner' name='hdDesigner' type='text' value='" & Replace(dtHdr.Rows(0).Item("DesignerMrDesc"), "'", "&#39;") & "' class='InputBorder Questions Bold' style='width:100%' TabIndex='68'/>")
                        '    Response.Write("<input type='hidden' id='hdDesignerID' name='hdCboID' value='" & dtHdr.Rows(0).Item("DesignerID") & "' /> ")
                        '    Response.Write("<input type='hidden' id='hdDesignerDescr' name='hdCboDescr' value='" & dtHdr.Rows(0).Item("DesignerMrDesc") & "' /> ")
                        '    Response.Write("<input type='hidden' id='hdDesigneridOld' name='hdCboidOld' value='" & dtHdr.Rows(0).Item("DesignerID") & "' /> ")
                        
                    ElseIf (Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 1) Then
                        
                        cboDesigner.Visible = True
                        
                    Else
                        
                        Response.Write("&nbsp;")
                        
                    End If
                    %>

               <%-- <%If Not cboDesigner.Visible Then Response.Write("&nbsp;")%>--%>
            </td>
        <td class='BorderLeftSilver BorderBottom questext2' nowrap='nowrap' align='left'
            valign='middle' style="width: 2%">
            &nbsp;
            <% If blnPaymentType Then%>
            Sample Payment Type
            <%End If%>
            &nbsp;
        </td>
        <td class='BorderLeft BorderBottom BorderRightSilver questext2' width='28%'>
            <% If blnPaymentType Then%>
            <asp:DropDownList ID="AdvcboPaymentType" runat="server" Width="100%" CssClass="questext2" Visible="true"
                Height="22px" TabIndex="24">
                <asp:ListItem Text="[Not Selected]" Value="0"></asp:ListItem>
                <asp:ListItem Text="Free" Value="1"></asp:ListItem>
                <asp:ListItem Text="Paid" Value="2"></asp:ListItem>
                <asp:ListItem Text="Adjust Against PO Invoice" Value="3"></asp:ListItem>
            </asp:DropDownList>
            <%End If%>
        </td>
        </tr>
        <!------------------- --------------------------------------------->

        <!----------------------------Start Advance field Addedd By Niraj Added Date : 23 Feb 2014 For Client Spiral---->
        
            <%
              Response.Write("<tr id='tradv' name='tradv'  " _
                & " style='display: " & IIf(intAdvField = 1, "", "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom BorderRight questext2" nowrap="nowrap" valign="middle" style="width: 2%" colspan="6"  >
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
            </tr>
            <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a class='questext' href='javascript:CallForm(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>Factory</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%  
                    Response.Write("<input type='hidden' id='hdVendorID2' name='hdVendorID2' value='" & dtHdr.Rows(0).Item("VendorID2") & "' />")
                    Response.Write("<input id='hdVendor2' name='hdVendor2' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;") & "' " _
                    & " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID2)' " _
                    & " readonly class='inputNoBorder questext2' style='width:90%'  />")
                    If intMode <> 0 Then
                        Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor2" & Chr(34) & ", " & Chr(34) & "hdVendorID2" & Chr(34) & ")' alt='Select Vendor Factory' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'  />")
                    End If
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;<%="" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "" %>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    strQry = Trim(dtHdr.Rows(0).Item("Team"))
                    If InStr(strQry, Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))) < 1 Then strQry &= " - " & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))
                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("TeamID") & Chr(34) & ")'>" & Replace(strQry, "'", "&#39;") & "</a>")
                %>
                &nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','03') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboQR" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="21">
                </asp:DropDownList>
            </td>
            </tr>
            <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" nowrap valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','02') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboLR" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="22">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                <%
                    Response.Write("&nbsp;<a href=javascript:CallForm('LR','','04') class='questext'>")
                    Response.Write(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"), "'", "&#39;"))
                    Response.Write("</a>&nbsp;")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <asp:DropDownList ID="AdvcboQPA" runat="server" Height="22" Width="100%" CssClass="questext2"
                    TabIndex="23">
                </asp:DropDownList>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~16"))%>&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtCustRefNo2' name='txtCustRefNo2' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("CustRefNo2"), "'", "&#39;") & "' style='width: 99%' TabIndex='32' />")
                %>
            </td>
            </tr>
             <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17"))%>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtCustRefNo' name='txtCustRefNo' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("CustRefNo"), "'", "&#39;") & "' style='width: 99%' TabIndex='31' />")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" valign="middle" nowrap style="width: 12%">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")) %>
            </td>
            <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    Response.Write("<input type='text' id='txtVenRefNo' name='txtVenRefNo' maxLength='50' class='InputNoBorder questext2' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("VenRefNo"), "'", "&#39;") & "' style='width: 99%' TabIndex='33' />")
                %>
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
                &nbsp;BarCode&nbsp;
            </td>
            <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" align='left' valign="middle"
                style="width: 30%">
                &nbsp;
                <%
                    Response.Write("<input type='text' id='txtUPC'  name='txtUPC' maxLength='10' class='InputBorder questext2' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtUPC, document.Form1.txtItemBarCode)' ", "readonly") & " value=" & IIf(Trim(dtHdr.Rows(0).Item("UPC")) = "", "UPC", Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "&#39;")) & " style='width:40px;text-align:left' TabIndex='34' />")
                    Response.Write("<span>&nbsp;<font color='Silver'>|</font></span>")
                    Response.Write("<input type='text' id='txtUPCValue' name='txtUPCValue' maxLength='50' class='InputBorder questext2' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtUPCValue, document.Form1.txtItemBarCodeValue)' ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("UPCValue"), "'", "&#39;") & "' style='width:90px;text-align:left' TabIndex='35' />")
                %>
            </td>
            </tr>
             <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
             <td class="BorderLeft BorderBottom questext2" nowrap="nowrap" valign="middle" style="width: 2%">
                &nbsp;<a href="javascript:CallForm('ITEM', '', '')" class="questext">Style No.</a>&nbsp;
            </td>
             <td class="BorderLeft BorderBottom questext2" style="width: 28%">
                <%
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "&#39;") & "</a>")
                    Else
                        Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2), "'", "&#39;") & "</a>")
                    End If
                        
                    Dim strStatusValue, strToolTip As String
                    strStatusValue = IIf(dtHdr.Rows(0).Item("Status") = "20", "Approved", IIf(dtHdr.Rows(0).Item("Status") = "50", "Archieve", IIf(dtHdr.Rows(0).Item("Status") = "65", "Cancel", "")))
                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "65" And Trim(dtHdr.Rows(0).Item("SRCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("SRCancelReasonDescr")), "'", "&#039;") & "]'", "")
                    End If
                    Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strStatusValue & "</sup></span>")
                    '---------------------------------------------------------------------------
                        
                    If dtHdr.Rows(0).Item("ColorApplicable") = 1 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "" Then
                        Response.Write("&nbsp;<span class='questext2 Bold'>" & dtHdr.Rows(0).Item("ColorDescr") & "</span>")
                        ' Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "010" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>" & dtHdr.Rows(0).Item("ColorDescr") & "</a>")
                    End If
                %>
                &nbsp;
                <asp:DropDownList ID="AdvcboSize" runat="server" Height="22" Width="50px" CssClass='questext2'
                    TabIndex="27">
                </asp:DropDownList>
            </td>
             </tr>
             <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
             <td class="BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold SmallCaps" nowrap="nowrap" align='center' colspan="6" valign="middle" style="width: 90%">
                &nbsp;Order Projections&nbsp;
            </td>
             </tr>
             <%
                Response.Write("<tr id='exAdvfield' name='Advfield'  " _
                & " style='display: " & IIf(intExShowAdvfield = BuyerEaseBH.FrontCommon.FormContentShow.Expand, IIf(intAdvField = 1, "", "none"), "none") & "'>")
        %>
             <!------ Order Projection Details ----->
             <td nowrap width='90%' colspan='6' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
               <table cellpadding='1' cellspacing='0' align='center' width='90' border='0'>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Qty&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input type='text' id='txtExpOrderQty' name='txtExpOrderQty' value='" & Format(dtHdr.Rows(0).Item("ExpOrderQty"), "##0.####") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:103px;text-align:right' TabIndex='72' />")
                            %>
                        </td>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Value&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input type='text' id='txtExpOrderValue' name='txtExpOrderValue' value='" & Format(dtHdr.Rows(0).Item("ExpOrderValue"), "##0.####") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:103px;text-align:right' TabIndex='73' />")
                            %>
                        </td>
                  
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Order By&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtExpOrderDt", "hdExpOrderDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderDt")), , intMode > 0))
                            %>
                        </td>
                       
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Ship By&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write(FrontObject.GetC1DateTextHTML("txtExpOrderShipDt", "hdExpOrderShipDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderShipDt")), , intMode > 0))
                            %>
                        </td>
                    
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >
                            &nbsp;<a href="javascript:CallForm('005', '', '')" class="questions">Season</a>&nbsp;
                        </td>
                       
                        <td nowrap width='48%' class="BorderTop questext2">
                            <asp:DropDownList ID="AdvcboPOSeason" runat="server" Height="22" CssClass="questext2" TabIndex="14">
                            </asp:DropDownList>
                            <%
                                If Not AdvcboPOSeason.Visible And AdvcboPOSeason.Items.Count > 0 Then
                                    Response.Write("&nbsp;<span class='questext2'>" & AdvcboPOSeason.SelectedItem.Text & "</span>&nbsp;")
                                ElseIf Not AdvcboPOSeason.Visible Then
                                    Response.Write("&nbsp;")
                                End If
                            %>
                        </td>
                    </tr>
               </table>
            </td>
            <!--- END --- Order Projection Details ----->
            <!----------------------------End Advance field Addedd By Niraj---->
    
        <!----- CAPTIONS - Order Projetion, Base Material,  & Sample Description ----------------------->
        <tr>
            
            <td class="BorderTopSilver silver questext2 Bold SmallCaps" nowrap="nowrap" align='center'
                valign="middle" colspan='3' style="width: 45%">
                &nbsp;Sample Brief Description &nbsp;
            </td>

            <td class="BorderLeftSilver BorderTopSilver BorderRightSilver BorderBottom silver questext2 Bold SmallCaps" nowrap="nowrap" align='center' valign="middle" colspan='3' style="width: 45%">
                &nbsp;
                <%
                    Response.Write("<a class='AncHomePage SmallCaps' href='javascript:CallForm(" & Chr(34) & "MM" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Base Material</a>")
                %>
                &nbsp;
            </td>
        </tr>
        <!------ Primary Base Material , Sample Description 0, & Projected Order Season ----------------------->
                  <!------ Sample Description ----->
            <td nowrap width='45%' colspan='3' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
                <textarea id='Textarea1' name='txtStyleDescr' tabindex='38' rows='4' class='inputNoBorder'
                    style='width: 96%' onblur='javascript:CheckTextAreaLength(this,2000)' <%=iif(intMode=0," readOnly ", "")%>><%=dtHdr.Rows(0).Item("ItemDescr")%></textarea>
            </td>
            <!--- END --- Sample Description ----->

            <!------ Base Material Details ----->
            <td nowrap width='90%' colspan='3' align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>
               <table cellpadding='1' cellspacing='0' width='100%' border='0'>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Primary&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdPBMat' name='hdPBMat' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("PBaseMaterialDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2 Bold' style='width:120px' />")
                                Response.Write("<input id='txtPBMat2' name='txtPBMat2' type='text' value='' readonly style='width:0px;height:0px' onfocus='PBaseHelp() '/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PBaseMaterial") & "' name='hdPBMatID' id='hdPBMatID'/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PBaseMaterialCatgID") & "' name='hdTnaTemp' id='hdTnaTemp'>")
                                Response.Write("<input type='hidden' name='hdBMatID2' id='hdBMatID2' value='' />")
                                Response.Write("<input type='text' id='hdBMat2' name='hdBMat2' value='' style='width:0px; height: 0px' onfocus='BaseMaterial_OnHelpSelected()' />")
                                If intMode <> 0 Then
                                    Response.Write("<IMG style='CURSOR: pointer' onclick='OpenMaterialHelp(" & Chr(34) & "hdPBMatID" & Chr(34) & "," & Chr(34) & "hdBMat2" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='141' />")
                                End If
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >&nbsp;Secondary&nbsp;</td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdSBMat' name='hdSBMat' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("SBaseMaterialDescr"), "'", "&#39;") & "' readonly class='inputNoBorder questext2' style='width:120px' />")
                                Response.Write("<input id='txtSBMat2' name='txtSBMat2' type='text' value='' readonly style='width:0px;height:0px' onfocus='SBaseHelp()'/>")
                                Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("SBaseMaterial") & "' name='hdSBMatID' id='hdSBMatID'/>")
                                If intMode <> 0 Then
                                    Response.Write("<IMG style='CURSOR: pointer' onclick='OpenMaterialHelp(" & Chr(34) & "hdSBMatID" & Chr(34) & "," & Chr(34) & "txtSBMat2" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='142' />")
                                End If
                            %>
                        </td>
                    </tr>
                    <tr>
                        <td nowrap width="2%" align='left' valign='middle' class='questext2' >
                            <%= "&nbsp;<a class='questext' href='javascript:EditGenDef(" & Chr(34) & "TA" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Production Route</a>&nbsp;"%>
                        </td>
                        <td  width='48%' align='left' valign='middle' class='questext2'>
                            <%
                                Response.Write("<input id='hdTna' name='hdTna' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("ProdRoute"), "'", "&#39;") & "' readonly class='inputNoBorder AncHomePage' style='width:115px; cursor :pointer' onclick=OpenTna()>")
                                Response.Write("<input type=hidden value='" & dtHdr.Rows(0).Item("TnAID") & "' name='hdTnaID' id='hdTnaID' TabIndex='15' > ")
                                If intMode <> 0 Then
                                    Response.Write("&nbsp;<img style='cursor: pointer' onclick='OpenTnaHelp(0)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex=''>")
                                End If
                            %>
                        </td>
                    </tr>
               </table>
            </td>
            <!--- END --- Base Material Details ----->
        </tr>

        <%
            If blnApprove Or (blnEdit And CommonFxn.User.ContactType <> 2) Then
                Response.Write("<tr><td class='FourPX' colspan='6'>&nbsp;</td></tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='6' align='center' valign='middle'>")

                If blnApprove And Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                    Response.Write("<input type='button' name='btnJSApprove' id='btnJSApprove' value='Approve Sample' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(20)' />")
                    Response.Write("<input type='button' name='btnJSCancel' id='btnJSCancel' value='Cancel / Drop Style' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(340)' />")
                End If
                If (blnEdit Or blnApprove) And CommonFxn.User.ContactType <> 2 Then
                    Response.Write("<input type='button' name='btnJSChangeRequest' id='btnJSChangeRequest' value='Change Request Received' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(50)' />")
                End If

                If blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 0 Then
                    Response.Write("<input type='button' name='btnJSRework' id='btnJSRework' value='Rework' class='InputButtonBorder XXSmall' style='width: 160px; height: 20px' onclick='callSubmit(343)' />")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
              
            End If
        %>
        <tr>
            <td class='FourPX' colspan='6'>
                &nbsp;
            </td>
        </tr>
        <tr bgcolor="lightyellow">
            <td align='center' valign='middle' colspan='6'>
                <%
                    Dim blnCompliant As Boolean
                    blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                    Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & IIf(blnCompliant, "questions", "ErrorMessage Bold") & "'>")
                    Response.Write("Compliance: <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")


                    'Written By Ashish Junior to Handle Critical Analysis if it is Hidden on form
                    
                    'Previous Commented by Ashish Junior
                    'Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    'Response.Write("<a href='#TechSpecs' class='questext2' id='TechSpecs1'>Specifications</a>")
                    'Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    'Response.Write("<a href='#exHdrCriticalAnalysisAndCallOuts' class='questext2' id='A1'>Critical Analysis</a>")
                    
                    'New
                    'Techincal Specifications
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "TechncalSpecification")
                    If (intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand Or intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Collapse) Then
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='#exHdrTechncalSpecification' class='questions' id='TechSpecs1'>Specifications</a>")
                    End If
                    
                    'Critical Analysis And Call Outs
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CriticalAnalysisAndCallOuts")
                    If (intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand Or intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Collapse) Then
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='#exHdrCriticalAnalysisAndCallOuts' class='questions' id='A1'>Critical Analysis</a>")
                    End If
                    'End By Ashish junior
		       
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & ")' class='questions'>T &amp; A</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "HIS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & ")' class='questions'>History</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                    Dim strCommText, strCommStyle As String
                    strCommText = "" : strCommStyle = ""
                    strCommText = POFxn.GetCommentText("61", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                    Response.Write("<a href='javascript:CallComments(" & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & "SR " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & " - " & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2) & " " & Trim(dtHdr.Rows(0).Item("ColorDescr")) & Chr(34) & ")' class='" & strCommStyle & "'>" & strCommText & "</a>")
                    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                
                    Response.Write("<a href='javascript:CallEnclosures(" & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & "SR " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & " - " & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2) & " " & Trim(dtHdr.Rows(0).Item("ColorDescr")) & Chr(34) & ")' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                    Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                    If dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0 Then
                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                    End If
                %>
            </td>
        </tr>


        
        <tr>
            <td class='ElevenPX' colspan='6'>
                &nbsp;
            </td>
        </tr>
    </table>
    <%End If%>
 
    <!--===== TabList Div =============================================================================-->
    <div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
            <ul id="tabUL1">
                <li><a id = "exHdrColorMatrix_a" onclick="MakeMeSelected(this.id,'exHdrColorMatrix')"; ><strong>Color Matrix</strong></a></li>
                <li><a id = "exHdrComponentMatrix_a" onclick="MakeMeSelected(this.id,'exHdrComponentMatrix')"; ><strong>Components</strong></a></li>
                <li><a id = "exHdrImageMatrix_a" onclick="MakeMeSelected(this.id,'exHdrImageMatrix')"; ><strong>Images</strong></a></li>
                <li><a id = "exHdrSampleCostsheet_a" onclick="MakeMeSelected(this.id,'exHdrSampleCostsheet')"; ><strong>Sample Costsheet</strong></a></li>
                <li><a id = "exHdrPriceQuote_a" onclick="MakeMeSelected(this.id,'exHdrPriceQuote')"; ><strong>Price Quote</strong></a></li>
                <li><a id = "exHdrProductSpecification_a" onclick="MakeMeSelected(this.id,'exHdrProductSpecification')"; ><strong>Product Specifications</strong></a></li>
                <li><a id = "exHdrLogisticDetails_a" onclick="MakeMeSelected(this.id,'exHdrLogisticDetails')"; ><strong>Logistic Details</strong></a></li>
                <li><a id = "exHdrTechncalSpecification_a" onclick="MakeMeSelected(this.id,'exHdrTechncalSpecification')"; ><strong>Technical Specifications</strong></a></li>
                <li><a id = "exHdrCriticalAnalysisAndCallOuts_a" onclick="MakeMeSelected(this.id,'exHdrCriticalAnalysisAndCallOuts')"; ><strong>Critical Analysis & Aeshtetic Call-outs</strong></a></li>
                <li><a id = "exHdrSRRemarks_a" onclick="MakeMeSelected(this.id,'exHdrSRRemarks')"; ><strong>Remarks</strong></a></li>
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
    <!--===== TabList Container Div Start =============================================================-->
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
    <!--===============================================================================================-->
    <%
        DisplayColorMatrix()
        DisplayComponentMatrix()
        DisplayImageMatrix()
        DisplaySampleCostSheet()
            
        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PriceQuote")
            
        '================== Price Quote Header ================================================
        Response.Write("<table name='exHdrPriceQuote' id='exHdrPriceQuote' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
        Response.Write("<tr class='silver' height='24'>")
        Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
        Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "PriceQuote" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgPriceQuote' id='exImgPriceQuote' />")
        Response.Write("</td>")

        Response.Write("<td nowrap colspan='" & IIf(blnVendorPriceQuote, 3, 1) & "' width='96%' align='left' valign='middle' class='BorderTopSilver'>")
        Response.Write("&nbsp;<a id='PriceQuote' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PriceQuote" & Chr(34) & ")'>")
        Response.Write("Price Quote")
        If dtDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtDtl.Rows.Count, "##,##0") & "]")
        Response.Write("</a>")
        Response.Write("<input type='hidden' id='hdPriceQuote_Save' name='hdPriceQuote_Save' />")
        If intSamplingPriceValidity > 0 Then
            Response.Write("&nbsp;&nbsp;<span class='ErrorMessage Bold'>Price Validity: " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT").AddMonths(intSamplingPriceValidity)) & " </span>")
        End If
        Response.Write("</td>")
        Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite'>")
        Response.Write("&nbsp;&nbsp;<input type='checkbox' id='chkIsPriceOkay' name='chkIsPriceOkay' value='1' " & IIf(intMode > 0, "", " disabled ") & " " & IIf(Val(dtHdr.Rows(0).Item("IsPriceOkay")) > 0, " checked ", "") & " />")
        Response.Write("&nbsp;<a class='ErrorMessage Bold' style='text-decoration: none' " & IIf(intMode > 0, "href='javascript:SetCheckBox(document.Form1.chkIsPriceOkay)'", "") & ">Is Price Okay?</a>")
        Response.Write("&nbsp;</td>")
        Response.Write("<td nowrap width='1%' id='exPriceQuote' name='exPriceQuote' align='right' valign='middle' " _
            & " class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        If intMode <> 0 Or blnEditPriceQuote Then
            If (Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
            Response.Write("<input name='btnAddPriceQuotes' id='btnAddPriceQuotes' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:PriceQuote_Add()' >")
        End If
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
        Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
        Response.Write("</td>")
        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PriceQuote" & Chr(34) & ",true)' " & _
            " nowrap align='center' valign='middle' style='cursor: pointer' " & _
            " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
        Response.Write("</tr>")
        '============== End - Price Quote Header ==============================================

        '============== Price Quote Table =====================================================
        Response.Write("<tr id='exPriceQuote' name='exPriceQuote' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td colspan='6' width='100%' valign='top' class='yellow BorderLeftSilver BorderRightSilver'>")
        Response.Write("<table id='PriceQuote_Table' name='PriceQuote_Table'  cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
        Response.Write("</td>")
        If blnVendorPriceQuote Then
            Response.Write("<td colspan='2' rowspan='2' width='100%' valign='top' class='BorderRightSilver'>")
            DisplayVendorsPriceQuote()
            Response.Write("</td>")
        End If
        Response.Write("</tr>")
        '============== End - Price Quote Table ===============================================

        '============== Price Quote Currency & Price Terms, payment Term ====================================
        Response.Write("<tr height='24px' id='exPriceQuote' name='exPriceQuote' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
        Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "180" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Currency</a>:&nbsp;")
    %>
    <asp:DropDownList ID="cboCurrency" runat="server" Height="22" Width="180px" Font-Size="X-Small"
        TabIndex="41">
    </asp:DropDownList>
    
    <%  
        ' Amount In INR For INDINA INC BY ANOOP
        Response.Write("&nbsp;&nbsp;<a href='' class='AncHomePage'>&nbsp;=&nbsp;</a>&nbsp;")
        Response.Write("<input type='text' id='txtINRAmount' name='txtINRAmount' " _
             & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
             & " value='" & Trim(dtHdr.Rows(0).Item("INRAmount")) & "'  " _
             & " class='InputBorder questext2' style='width:50px; Text-Align: right' />")
        Response.Write("&nbsp;&nbsp;<a href='' class='AncHomePage'>In INR&nbsp;</a>&nbsp;")
        '-------------------------------------------------------------------------------------------------
        Response.Write("&nbsp;&nbsp;<a href='javascript:CallForm(" & Chr(34) & "165" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Price Term</a>:&nbsp;")
    %>
    <asp:DropDownList ID="cboPriceTerm" runat="server" Height="22" Width="180px" Font-Size="X-Small"
        TabIndex="41">
    </asp:DropDownList>
    <%
        Response.Write("&nbsp;&nbsp;<a href='javascript:CallForm(" & Chr(34) & "170" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Payment Term</a>:&nbsp;")
    %>
    <asp:DropDownList ID="cboPaymentTerm" runat="server" Height="22" Width="180px" Font-Size="X-Small"
        TabIndex="41">
    </asp:DropDownList>
    <%
                
        Response.Write("&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr><td colspan='" & IIf(blnVendorPriceQuote, 8, 6) & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
        Response.Write("</table>")
        '============== End - Price Quote Currency & Price Terms ==============================
                
        '============== Product Specification =================================================
        DisplayProductSpecification()
        '============== End Product Specification =============================================
               
        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "LogisticDetails")
        '================== Logistic Details Header ===========================================
                
        Response.Write("<table name='exHdrLogisticDetails' id='exHdrLogisticDetails' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
        Response.Write("<tr class='silver' height='24'>")
        Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
        Response.Write("&nbsp;<img style='cursor: pointer' " & _
            " onclick='ShowTree(" & Chr(34) & "LogisticDetails" & Chr(34) & ")' " & _
            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
            " name='exImgLogisticDetails' id='exImgLogisticDetails' />")
        Response.Write("</td>")

        Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
        Response.Write("&nbsp;<a id='Logistics' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "LogisticDetails" & Chr(34) & ")'>")
        Response.Write("Logistic Details")
        Response.Write("</a>")
        Response.Write("</td>")
        Response.Write("<td nowrap width='1%' class='BorderTopSilver'>&nbsp;</td>")
        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
        If (blnLogistics And Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
        Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
        Response.Write("</td>")
        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LogisticDetails" & Chr(34) & ",true)' " & _
            " nowrap align='center' valign='middle' style='cursor: pointer' " & _
            " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
        Response.Write("</tr>")
        '============== End - Logistic Details Header =========================================

        '============== Logistic Details ======================================================
        Response.Write("<tr id='exLogisticDetails' name='exLogisticDetails' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td colspan='6' width='100%' valign='top' class='silver BorderLeftSilver BorderRightSilver'>")
        Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

        ' -- Heading -----------------------------------------------
        Response.Write("<tr class='' height='24'>")
        Response.Write("<td nowrap align='center' valign='middle' rowspan='3' colspan='2' width='55%' class='BorderTopSilver BorderSilver Bold XXSmall'>Description</td>")
        Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderTopSilver BorderLeftSilver BorderSilver Bold XXSmall'>Ply</td>")
        ' Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='45%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Description&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Dimensions&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' rowspan='3' colspan='2' style='width:2%' class=' BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Barcode</td>")
        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Weight&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;&nbsp;&nbsp;CFM/CBM&nbsp;&nbsp;&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Qty&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' colspan='4' rowspan='2' width='4%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>&nbsp;Loadability&nbsp;</td>")
        Response.Write("</tr>")
        ' -- End - Heading -----------------------------------------

        ' -- Weight & Dimension Units ------------------------------
        Dim arrVal(), a1, arrSampleVal(), arrItemVal(), arrIPVal(), arrPalletVal(), arrIPMargin(), arrIPNo(), arrOPMargin() As String
        arrVal = Split(dtHdr.Rows(0).Item("OPDescr"), "x")
        If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
        a1 = dtHdr.Rows(0).Item("OpWtDescr")

        arrOPMargin = Split(dtHdr.Rows(0).Item("OPMargin"), "x")
        If arrOPMargin.Length < 4 Then ReDim Preserve arrOPMargin(3)
        
        arrItemVal = Split(dtHdr.Rows(0).Item("IDimn"), "x")
        If arrItemVal.Length < 4 Then ReDim Preserve arrItemVal(3)

        arrSampleVal = Split(dtHdr.Rows(0).Item("SmplDimn"), "x")
        If arrSampleVal.Length < 4 Then ReDim Preserve arrSampleVal(3)

        arrIPVal = Split(dtHdr.Rows(0).Item("IPDimn"), "x")
        If arrIPVal.Length < 4 Then ReDim Preserve arrIPVal(3)

        arrIPMargin = Split(dtHdr.Rows(0).Item("IPMargin"), "x")
        If arrIPMargin.Length < 4 Then ReDim Preserve arrIPMargin(3)
        
        arrIPNo = Split(dtHdr.Rows(0).Item("IPNo"), "x")
        If arrIPNo.Length < 4 Then ReDim Preserve arrIPNo(3)
        
        arrPalletVal = Split(dtHdr.Rows(0).Item("PalletDimn"), "x")
        If arrPalletVal.Length < 4 Then ReDim Preserve arrPalletVal(3)

        Response.Write("<tr>")
        Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderLeftSilver XXSmall'>")
        Response.Write("<input type='hidden' id='hdOpDimnUnit' name='hdOpDimnUnit' value='" & Val(arrVal(0)) & "' />")
        Response.Write("<input type=radio id='rdOPDimn' name='rdOPDimn' value='0' " & IIf(Val(arrVal(0)) = 0, " checked ", "") & " " & IIf(intMode > 0 Or blnLogistics, " onclick='SetOPDimnUnit(0)' ", " disabled ") & " TabIndex='101' />")
        Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetOPDimnUnit(0)'", "") & " />inches</a>")
        Response.Write("&nbsp;")
        Response.Write("<input type=radio id='rdOPDimn' name='rdOPDimn' value='1' " & IIf(Val(arrVal(0)) <> 0, " checked ", "") & " " & IIf(intMode > 0 Or blnLogistics, " onclick='SetOPDimnUnit(1)' ", " disabled ") & " TabIndex='101' />")
        Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetOPDimnUnit(1)'", "") & " />cms</a>")
        Response.Write("&nbsp;</td>")

        Response.Write("<td nowrap rowspan='2' align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>")
        Response.Write("<input type='hidden' id='hdOpWtDescr' name='hdOpWtDescr' value='" & dtHdr.Rows(0).Item("OpWtDescr") & "' />")
        Response.Write("<Input type=radio id='rdOPWt' name='rdOPWt' value='0' " & IIf(Val(a1) = 0, " checked ", "") & " " & IIf(intMode > 0 Or blnLogistics, "", " disabled ") & "  onclick='SetOpWtRadio(0)' TabIndex='101' />")
        Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetOpWtRadio(0)'", "") & " />Kgs</a>")
        Response.Write("<br />")
        Response.Write("<Input type=radio id='rdOPWt' name='rdOPWt' value='1' " & IIf(Val(a1) <> 0, " checked ", "") & " " & IIf(intMode > 0 Or blnLogistics, "", " disabled ") & "  onclick='SetOpWtRadio(1)' TabIndex='101' />")
        Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetOpWtRadio(1)'", "") & " />Lbs</a>")
        Response.Write("&nbsp;</td>")
                                     
        Response.Write("</tr>")

        Response.Write("<tr>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver Bold XXSmall'>&nbsp;L&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='Bold XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='Bold XXSmall'>&nbsp;W&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='Bold XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='Bold XXSmall'>&nbsp;H&nbsp;</td>")
                

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopWhite Bold XXSmall'>&nbsp;20 FT&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftWhite BorderTopWhite Bold XXSmall'>&nbsp;40 FT&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftWhite BorderTopWhite Bold XXSmall'>&nbsp;40 HQ&nbsp;</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopWhite Bold XXSmall'>&nbsp;45 FT&nbsp;</td>")
        Response.Write("</tr>")
        ' -- End - Weight & Dimension Units ------------------------

        ' -- Sample ------------------------------------------------
        Response.Write("<tr>")
        Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>Sample</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='45%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtSmplIDescr' name='txtSmplIDescr' value='" & Replace(dtHdr.Rows(0).Item("SmplDescr"), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='101' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>&nbsp;</td>")

        Response.Write("<td nowrap align='center' txtSmplDimn0='middle' width='9%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtSmplDimn0' name='txtSmplDimn0' value='" & Format(Val(arrSampleVal(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcSmplCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='102' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtSmplDimn1' name='txtSmplDimn1' value='" & Format(Val(arrSampleVal(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcSmplCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='103' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtSmplDimn2' name='txtSmplDimn2' value='" & Format(Val(arrSampleVal(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcSmplCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='104' />")
        Response.Write("<input type='hidden' id='txtSmplDimn' name='txtSmplDimn' value='" & dtHdr.Rows(0).Item("SmplDimn") & "' />")
        Response.Write("<input type='hidden' id='hdWeightUnit' name='hdWeightUnit' value='" & dtHdr.Rows(0).Item("SmplWeightUnit") & "' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtSmplUPC' name='txtSmplUPC' value='" & IIf(Trim(dtHdr.Rows(0).Item("SmplUPC")) = "", "UPC", Replace(Trim(dtHdr.Rows(0).Item("SmplUPC")), "'", "&#39;")) & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='105' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtSmplUPCValue' name='txtSmplUPCValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPCValue")), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='106' />")
        Response.Write("</td>")
    
        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtSmplWeight' name='txtSmplWeight' value='" & Format(dtHdr.Rows(0).Item("SmplWeight"), "##0.###") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='107' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtSmplCBM' name='txtSmplCBM' value='" & Format(dtHdr.Rows(0).Item("SmplCBM"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeSmplCBM()' ", "") & "  class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='108' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtQty' name='txtQty' value='" & Format(dtHdr.Rows(0).Item("SQty"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkInteger(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='109' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>&nbsp;</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>&nbsp;</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>&nbsp;</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopSilver XXSmall silver'>&nbsp;</td>")
        Response.Write("</tr>")
        ' -- End - Sample ------------------------------------------

        ' -- Item --------------------------------------------------
        Response.Write("<tr>")
        Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>Item</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='45%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtItemDescr' name='txtItemDescr' value='" & Replace(dtHdr.Rows(0).Item("IDescr"), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='116' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>&nbsp;</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIDimn0' name='txtIDimn0' value='" & Format(Val(arrItemVal(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='117' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIDimn1' name='txtIDimn1' value='" & Format(Val(arrItemVal(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='118' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIDimn2' name='txtIDimn2' value='" & Format(Val(arrItemVal(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='119' />")
        Response.Write("<input type='hidden' id='txtIDimn' name='txtIDimn' value='" & dtHdr.Rows(0).Item("IDimn") & "' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItemBarCode' name='txtItemBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("UPC")) = "", "UPC", Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "&#39;")) & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CopyFieldValue(document.Form1.txtItemBarCode, document.Form1.txtUPC)' ", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='121' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItemBarCodeValue' name='txtItemBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("UPCValue")), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CopyFieldValue(document.Form1.txtItemBarCodeValue, document.Form1.txtUPCValue)' ", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='122' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtWt' name='txtWt' value='" & Format(dtHdr.Rows(0).Item("IWt"), "##0.###") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='123' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtCBM' name='txtCBM' value='" & Format(dtHdr.Rows(0).Item("ICBM"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeItemCBM()' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='124' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("&nbsp;")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItQtyContainer1' name='txtItQtyContainer1' value='" & Format(dtHdr.Rows(0).Item("ItQtyContainer1"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='OnLoadabilityItemQtyChange(1)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='126' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItQtyContainer2' name='txtItQtyContainer2' value='" & Format(dtHdr.Rows(0).Item("ItQtyContainer2"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='OnLoadabilityItemQtyChange(2)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='127' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItQtyContainer3' name='txtItQtyContainer3' value='" & Format(dtHdr.Rows(0).Item("ItQtyContainer3"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='OnLoadabilityItemQtyChange(3)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='128' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtItQtyContainer4' name='txtItQtyContainer4' value='" & Format(dtHdr.Rows(0).Item("ItQtyContainer4"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='OnLoadabilityItemQtyChange(4)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='129' />")
        Response.Write("</td>")
        Response.Write("<td>")
        Response.Write("<input type='hidden' id='hidden20FT' name='hidden20FT' Value='" & Format(dtCmb20.Rows(0).Item("CBM20"), "##0") & "'>")
        Response.Write("<input type='hidden' id='hidden40FT' name='hidden40FT' Value='" & Format(dtCmb40.Rows(0).Item("CBM40"), "##0") & "'>")
        Response.Write("<input type='hidden' id='hidden40HQ' name='hidden40HQ' Value='" & Format(dtCmb40HQ.Rows(0).Item("CBM40HQ"), "##0") & "'>")
        Response.Write("</td>")
        

        Response.Write("</tr>")
        ' -- End - Item --------------------------------------------
        
        ' -- IP Margin ---------------------------------------------
        If intPackCalculation > 0 Then
            Response.Write("<tr>")
            Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>Margin&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='45%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver XXSmall'>")
            Response.Write("<input type='text' id='txtIPMargin0' name='txtIPMargin0' value='" & Format(Val(arrIPMargin(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtIPMargin1' name='txtIPMargin1' value='" & Format(Val(arrIPMargin(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtIPMargin2' name='txtIPMargin2' value='" & Format(Val(arrIPMargin(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
            Response.Write("<input type='hidden' id='txtIPMargin' name='txtIPMargin' value='" & Trim(dtHdr.Rows(0).Item("IPMargin")) & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft XXSmall silver'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")
      
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver XXSmall silver'>&nbsp;</td>")
            
            Response.Write("</tr>")
        End If
        ' -- End - IP Margin ---------------------------------------

        ' -- Inner Pack --------------------------------------------
        Response.Write("<tr>")
        Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>Inner Pack</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='45%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIPDescr' name='txtIPDescr' value='" & Replace(dtHdr.Rows(0).Item("IPDescr"), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='131' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtInnerPly' name='txtInnerPly' value='" & Format(dtHdr.Rows(0).Item("InnerPly"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='148' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIPDimn0' name='txtIPDimn0' value='" & Format(Val(arrIPVal(1)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='132' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIPDimn1' name='txtIPDimn1' value='" & Format(Val(arrIPVal(2)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='133' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtIPDimn2' name='txtIPDimn2' value='" & Format(Val(arrIPVal(3)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='134' />")
        Response.Write("<input type='hidden' id='txtIPDimn' name='txtIPDimn' value='" & dtHdr.Rows(0).Item("IPDimn") & "' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtInnerBarCode' name='txtInnerBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("InnerBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:left' TabIndex='135' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtInnerBarCodeValue' name='txtInnerBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px;text-align:left' TabIndex='136' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtIWt' name='txtIWt' value='" & Format(dtHdr.Rows(0).Item("IPWt"), "##0.###") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='137' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtICBM' name='txtICBM' value='" & Format(dtHdr.Rows(0).Item("IPCBM"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackCBM()' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='138' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        
        'Changes Done By AMIT TIWARI On 18-Mar-2015 Added a parameter in function OnLoadabilityRowQtyChange for Calculating Total Master Pack Quantity For AC Brothers
        Response.Write("<input type='text' id='txtIQty' name='txtIQty' value='" & Format(dtHdr.Rows(0).Item("IPQty"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='OnLoadabilityRowQtyChange(this," & Chr(34) & "txtIPQtyContainer" & Chr(34) & ", " & intPackCalculation & " )' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtIPQtyContainer1' name='txtIPQtyContainer1' value='" & Format(IIf(dtHdr.Rows(0).Item("IPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer1") / dtHdr.Rows(0).Item("IPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtIPQtyContainer2' name='txtIPQtyContainer2' value='" & Format(IIf(dtHdr.Rows(0).Item("IPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer2") / dtHdr.Rows(0).Item("IPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtIPQtyContainer3' name='txtIPQtyContainer3' value='" & Format(IIf(dtHdr.Rows(0).Item("IPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer3") / dtHdr.Rows(0).Item("IPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtIPQtyContainer4' name='txtIPQtyContainer4' value='" & Format(IIf(dtHdr.Rows(0).Item("IPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer4") / dtHdr.Rows(0).Item("IPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -- End - Inner Pack --------------------------------------
        
        ' -- Inner Nos. And OP Margin ------------------------------
        If intPackCalculation > 0 Then
            Response.Write("<tr>")
            Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>No.&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='45%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver XXSmall'>")
            Response.Write("<input type='text' id='txtIPNo0' name='txtIPNo0' value='" & Format(Val(arrIPNo(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtIPNo1' name='txtIPNo1' value='" & Format(Val(arrIPNo(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtIPNo2' name='txtIPNo2' value='" & Format(Val(arrIPNo(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("<input type='hidden' id='txtIPNo' name='txtIPNo' value='" & Trim(dtHdr.Rows(0).Item("IPNo")) & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft XXSmall silver'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")
      
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver XXSmall silver'>&nbsp;</td>")
            
            Response.Write("</tr>")
            
            Response.Write("<tr>")
            Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>Margin&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='45%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver XXSmall'>")
            Response.Write("<input type='text' id='txtOPMargin0' name='txtOPMargin0' value='" & Format(Val(arrOPMargin(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtOPMargin1' name='txtOPMargin1' value='" & Format(Val(arrOPMargin(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='XXSmall'>")
            Response.Write("<input type='text' id='txtOPMargin2' name='txtOPMargin2' value='" & Format(Val(arrOPMargin(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
            Response.Write("<input type='hidden' id='txtOPMargin' name='txtOPMargin' value='" & Trim(dtHdr.Rows(0).Item("OPMargin")) & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft XXSmall silver'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")
      
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite XXSmall silver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver XXSmall silver'>&nbsp;</td>")
            
            Response.Write("</tr>")
        End If
        ' -- End - Inner Nos. And OP Margin ------------------------

        ' -- Master Pack -------------------------------------------
        Response.Write("<tr>")
        Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>Master Pack</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='45%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
    %>
    <asp:DropDownList ID="cboMPType" runat="server" Height="22" Width="100%" Font-Size="XX-Small"
        TabIndex="141">
    </asp:DropDownList>
    <%
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtMasterPly' name='txtMasterPly' value='" & Format(dtHdr.Rows(0).Item("MasterPly"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='148' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtOPDimn0' name='txtOPDimn0' value='" & Format(Val(arrVal(1)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='142' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtOPDimn1' name='txtOPDimn1' value='" & Format(Val(arrVal(2)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='143' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtOPDimn2' name='txtOPDimn2' value='" & Format(Val(arrVal(3)), "##0.##") & "' " & IIf((intMode > 0 Or blnLogistics) AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='144' />")
        Response.Write("<input type='hidden' id='txtODescr' name='txtODescr' value='" & dtHdr.Rows(0).Item("OPDescr") & "' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtBarCode' name='txtBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("MstPackBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:left' TabIndex='145' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtBarCodeValue' name='txtBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px;text-align:left' TabIndex='146' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtOWt' name='txtOWt' value='" & Format(dtHdr.Rows(0).Item("OPWt"), "##0.###") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='checkNumeric(this,0);calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='147' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtOCBM' name='txtOCBM' value='" & Format(dtHdr.Rows(0).Item("OPCBM"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onblur='CalcItemCBMFromOPQty(1); CalcFreight();' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='148' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
        Response.Write("<input type='text' id='txtOQty' name='txtOQty' value='" & Format(dtHdr.Rows(0).Item("OPQty"), "##0") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='autocalculation20Ft40FT40HQ();CalcItemCBMFromOPQty(2); CalcFreight();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='149' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtOPQtyContainer1' name='txtOPQtyContainer1' value='" & Format(IIf(dtHdr.Rows(0).Item("OPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer1") / dtHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtOPQtyContainer2' name='txtOPQtyContainer2' value='" & Format(IIf(dtHdr.Rows(0).Item("OPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer2") / dtHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtOPQtyContainer3' name='txtOPQtyContainer3' value='" & Format(IIf(dtHdr.Rows(0).Item("OPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer3") / dtHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtOPQtyContainer4' name='txtOPQtyContainer4' value='" & Format(IIf(dtHdr.Rows(0).Item("OPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer4") / dtHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -- End - Master Pack -------------------------------------

        ' -- Pallet ------------------------------------------------
        Response.Write("<tr>")
        Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>Pallet</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='45%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtPalletDescr' name='txtPalletDescr' value='" & Replace(dtHdr.Rows(0).Item("PalletDescr"), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='151' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall'>&nbsp;</td>")

        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtPalletDimn0' name='txtPalletDimn0' value='" & Format(Val(arrPalletVal(1)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='152' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtPalletDimn1' name='txtPalletDimn1' value='" & Format(Val(arrPalletVal(2)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='153' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTopSilver XXSmall'>")
        Response.Write("<input type='text' id='txtPalletDimn2' name='txtPalletDimn2' value='" & Format(Val(arrPalletVal(3)), "##0.##") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='154' />")
        Response.Write("<input type='hidden' id='txtPalletDimn' name='txtPalletDimn' value='" & dtHdr.Rows(0).Item("PalletDimn") & "' />")
        Response.Write("</td>")


        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletBarCode' name='txtPalletBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("PalletBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:left' TabIndex='155' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletBarCodeValue' name='txtPalletBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0 Or blnLogistics, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px;text-align:left' TabIndex='156' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='center' valign='middle' style='width:2%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtPalletWt' name='txtPalletWt' value='" & Format(dtHdr.Rows(0).Item("PalletWt"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='157' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
        Response.Write("<input type='text' id='txtPalletCBM' name='txtPalletCBM' value='" & Format(dtHdr.Rows(0).Item("PalletCBM"), "##0.####") & "' " & IIf(intMode > 0 Or blnLogistics, " onchange='OnChangePalletCBM()' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='158' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
        Response.Write("<input type='text' id='txtPalletQty' name='txtPalletQty' value='" & Format(dtHdr.Rows(0).Item("PalletQty"), "##0") & "' " & IIf(intMode > 0, " onblur='OnLoadabilityRowQtyChange(this," & Chr(34) & "txtPalletQtyContainer" & Chr(34) & ")' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='159' />")
        Response.Write("</td>")

        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletQtyContainer1' name='txtPalletQtyContainer1' value='" & Format(IIf(dtHdr.Rows(0).Item("PalletQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer1") / dtHdr.Rows(0).Item("PalletQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletQtyContainer2' name='txtPalletQtyContainer2' value='" & Format(IIf(dtHdr.Rows(0).Item("PalletQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer2") / dtHdr.Rows(0).Item("PalletQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletQtyContainer3' name='txtPalletQtyContainer3' value='" & Format(IIf(dtHdr.Rows(0).Item("PalletQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer3") / dtHdr.Rows(0).Item("PalletQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeftWhite BorderRightSilver BorderTopSilver XXSmall silver'>")
        Response.Write("<input type='text' id='txtPalletQtyContainer4' name='txtPalletQtyContainer4' value='" & Format(IIf(dtHdr.Rows(0).Item("PalletQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer4") / dtHdr.Rows(0).Item("PalletQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall silver Bold' style='width:50px;text-align:right' TabIndex='179' />")
        Response.Write("</td>")
        Response.Write("</tr>")
        
        '--------------------Container Loadabily by Vinay Kumar Rai--------------------------
        If blnContainerCapacity Then

            Response.Write("<tr>")
            Response.Write("<td colspan='17'><Div><table>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Min</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt20min' name='txt20min' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_20Ft"), "##0") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Max</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt20max' name='txt20max' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_20Ft"), "##0") & "'class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Min</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt40min' name='txt40min' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_40Ft"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='368' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Max</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt40max' name='txt40max' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_40Ft"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='369' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Min</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt40hcmin' name='txt40hcmin' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_40Ft_HC"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='370' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Max</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt40hcmax' name='txt40hcmax' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_40Ft_HC"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='371' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table></Div></td>")
            Response.Write("</tr>")

            '=============================CBM Blance Added by Vinay Rai====================================
            Response.Write("<tr>")
            Response.Write("<td colspan='17'><Div><table>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (20 FT)</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt20BlncCBM' name='txt20BlncCBM' type='text' maxLength='100' readonly value='" & dtHdr.Rows(0).Item("CbmBlnc_20") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (40 FT)</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txt40BlncCBM' name='txt40BlncCBM' type='text' maxLength='100' readonly value='" & dtHdr.Rows(0).Item("CbmBlnc_40") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
            Response.Write("</td>")
            ' Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (40HQ)</td>")
            'Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            'Response.Write("<input id='txt40HQBlncCBM' name='txt40HQBlncCBM' type='text' maxLength='100' readonly value='" & dtHdr.Rows(0).Item("CbmBlnc_40") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
            'Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table></Div></td>")
            Response.Write("</tr>")
                   
        End If
        ' -- End - Pallet ------------------------------------------

        Response.Write("</table></td></tr>")
        Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
        Response.Write("</table>")
        '============== End - Logistic Header ===========================================

        DisplayTechSpec()
        DisplayCriticalAnalysisAndAeshteticCallOuts()
        
        'Courier Section By Deepak(27June2015)--Start
        DisplayCourierSection(strCourierDtl)
        'Courier Section By Deepak(27June2015)--End
        
        DisplayRemarks()
        %>
    <!--===== TabList Container Div Close =============================================================-->
    </div>
    <!--===============================================================================================-->

        <%
        '============== Audit Log & footer Note ===============================================
            'Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
            'Response.Write("<tr>")
            'Response.Write("<td class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
            'Response.Write("<td class='BorderPageBottom silver XXSmall Italic' align='right'>")
            'Response.Write("All dates are in dd/MMM/yyyy Format&nbsp;</font> ")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            '    Response.Write("</table>")
            FrontObject.GetPageFooter("SmplEntry", False, True, 5, 1, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")
        '============== Audit Log & footer Note ===============================================
    %>
    <!-- Hidden Fields ------------------------>
    <input type="hidden" id="hdSRRowID" name="hdSRRowID" value="<%=strpRowID%>" />
    <input type="hidden" id="hdRecEnable" name="hdRecEnable" value="0" />
    <input id='btnSubmit' style='width: 0px; height: 0px; visibility: hidden' type='button'
        value='' name='btnSubmit' runat='server' />
    <input type="hidden" id="hdBulkUpdateAddParam" name="hdBulkUpdateAddParam" value="" />
    <input type="hidden" id="hdBulkUpdateID" name="hdBulkUpdateID" value="" />
    <input type="hidden" id="hdSaveImages" name="hdSaveImages" value="" />
    <input type="hidden" id="hdSampleColorList" name="hdSampleColorList" value="" />
    <input type="hidden" id="hdSampleSizeList" name="hdSampleSizeList" value="" runat="server" />
    <input type="hidden" id="hdHasColor" name="hdHasColor" value="" />
    <input type="hidden" id="hdHasSize" name="hdHasSize" value="" />
    <input type='hidden' id='hdSizeGroupDescr' name='hdSizeGroupDescr' value='<%=dtHdr.Rows(0).Item("SizeGroupDescr")%>' />
    <!----------------------------------------->
    <!-- Calender ----------------------------->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!----------------------------------------->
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
     <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="True"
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
         <div id ="dvHeaderMsg" name="dvHeaderMsg">Your sample has been entered in the System. If you want to send verification mail to buyer or vendor than click to send mail...</div><br />
          <center>
            <%DisplaySmplMail()%>
          <div id ="dvSuccessMsg" name="dvSuccessMsg" style="font-weight:bold;"></div>
          </center>        
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
