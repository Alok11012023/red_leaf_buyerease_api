<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.StyleEntry"
    CodeFile="StyleEntry.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrStyleEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
     <script type="text/javascript" src="https://cdnjs.cloudflare.com/ajax/libs/bluebird/3.3.5/bluebird.min.js"></script>
    <script type="text/javascript" src="https://ajax.googleapis.com/ajax/libs/jquery/1.9.1/jquery.min.js"></script>
    <script type="text/javascript" src="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/js/bootstrap.min.js"></script>
    <link rel="stylesheet" href="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css" />
    <script type="text/javascript" src='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.min.js'></script>
    <link media="screen" rel="stylesheet" href='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.min.css' />
    <link media="screen" rel="stylesheet" href='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.css' />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">

    <div runat="server">
    
    
        <script type="text/javascript" language="javascript">  
        //======================== Form Level =================================================
        var windHelp = null;
        function ItemDescrSize(jIn) {
            var oTxt = GetObjectByID('txtStyleDescr');
            if(oTxt == null) return;
            oTxt.rows = ( (jIn) ? 4 : 1);
            if(!jIn && !oTxt.readOnly) return CheckTextAreaLength(oTxt,2000);
        }
        
        function onEstablishDateChange() {            
            if (IsBlank(GetValueByID('txtHologram_EstablishDt')))
                return;

            var oDt = GetObjectByID("txtHologram_EstablishDt");
            ValidatingDateField(oDt, 0, 'hdHologram_EstablishDt', 0, 0);
            var Dt = jsDateAdd(oDt.value,1,2,0);
            SetValueByID('txtHologram_ExpiryDt','',Dt);
            SetValueByID('hdHologram_ExpiryDt','',Dt);
        }

        function CustomerHelpSelected() {
            var sID, sID2, sRtnVal = '', aVal;
            sID2 = GetValueByID('hdCustomerID2'); SetValueByID('hdCustomerID2', '', '');
            if(IsBlank(sID2)) return;

            sID = GetValueByID('hdCustomerID'); SetValueByID('hdCustomerID', '', sID2);
            if(sID == sID2) return;

            if(AjaxObj != null) 
                sRtnVal = AjaxObj.CustomerHasDepartment_ViaAJAX(sID2, GetValueByID('hdCustDeptID'));
            
            if (sRtnVal == null || sRtnVal.value == null) sRtnVal = '';
            else sRtnVal = sRtnVal.value;

            aVal = sRtnVal.split('|');
            sID = ''; sID2 = '';
            if(aVal.length > 2 && !IsBlank(aVal[1])  && !IsBlank(aVal[2]))
            { sID = aVal[1]; sID2 = aVal[2]; }

            SetValueByID('hdCustDeptID', '', sID)
            SetValueByID('hdCustDept', '', sID2)
            SetAttributeByID('hdCustDept', '', 'display', ((getNumeric(aVal[0]) > 0) ? '' : 'none'));
            SetAttributeByID('imgHelpCustDeptID', 'html', 'display', ((getNumeric(aVal[0]) > 0) ? '' : 'none'));
            SetAttributeByID('spnHelpCustDeptID', 'html', 'display', ((getNumeric(aVal[0]) > 0) ? 'none' : ''));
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

        //======================== Sample & Artwork============================================
        function SetSmplArtAvalable(sChk, sTxt, iCalledFrom) {
            var oChk = GetObjectByID(sChk);
            if(oChk == null) return;
            if(iCalledFrom > 0) oChk.checked = !oChk.checked;
            SetAttributeByID(sTxt, '', 'visibility', (oChk.checked ? 'visible' : 'hidden'));
        }
        //======================== Material & TnA =============================================
        function OpenMaterialHelp(txtText, txtID, sItemTypeID, sItemCatgID) {
            var sURL, sParam, sSearchOn;
            sParam = "OptionID=301068000&IdField="+txtID+"&TextField="+txtText+"&ItemTypeID="+sItemTypeID+"&ItemCatgID="+sItemCatgID+"&intmode=2&NAVMode=6";
            OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
        }

        function ShowValidation()
        {
               var MandatoryEnclouser = $("#hdMandatoryEnclCount").val();
               var Enclouser = $("#hdEnclCount").val();
                if(MandatoryEnclouser==undefined)
                {
                   MandatoryEnclouser=0;
                }
                if(Enclouser==undefined)
                {
                   Enclouser=0;
                }
               if ($("#txtStyleDescr").val() == "")
               {
                 $("#txtStyleDescr").focus();
                  return;
               }
               if ($("#txtIntroCode").val() == "")
               {
                 $("#txtIntroCode").focus();
                  return;
               }

               
              if ( $("#txtIntroCode2").val() == "" && $("#txtBStyleDescr").val() == "" && $("#hdSeason").val() == "" && $("#txtDesignNO").val() == "" && $("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Article No<br>Style Name<br>Season<br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                                                       
                    });
               }

               else if ( $("#txtBStyleDescr").val() == "" && $("#hdSeason").val() == "" && $("#txtDesignNO").val() == "" && $("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Style Name<br>Season<br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details <br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                        
                    });
               }


               else if ( $("#txtIntroCode2").val() == "" && $("#txtBStyleDescr").val() == ""  && $("#hdSeason").val() == "" && $("#txtDesignNO").val() == "" && $("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == ""  && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Article No <br>Style Name<br>Season<br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details <br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                        
                    });
               }


               else if ( $("#hdSeason").val() == "" && $("#txtDesignNO").val() == "" && $("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Season<br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details <br>MandatoryEnclouser<br>Enclosures ',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }

               else if (  $("#txtDesignNO").val() == "" && $("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details <br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }

               else if ($("#hdCustomer").val() == "" && $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                        // Called if you click No.
//                        if (no == 'cancel') {
//                            swal('Cancelled', '', 'error');
//                        }
                    });
               }

               else if ( $("#hdBuyer").val() == "" && $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == "" && MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Buyer<br>Currency<br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }
               else if (  $("#hdCurrency").val() == "" && $("#hdTna").val() == "" && $("#txtIDescr").val() == ""&& MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Currency<br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }
               else if ( $("#hdTna").val() == "" && $("#txtIDescr").val() == ""&& MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br><br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }
               else if (  $("#txtIDescr").val() == ""&& MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }

                else if ( MandatoryEnclouser==0 && Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }

               else if ( Enclouser==0)
               {
                    swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        // Called if you click Yes.
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                       
                    });
               }

               else
               {

                swal({
                    title: 'Notification',
                    html:'You have not filled these Columns,if You want to go ahead then Press Yes otherwise  Press No? <br> <br>Article No<br>Style Name<br>Season<br>Design No<br>Customer<br>Buyer<br>Currency<br>Production Route<br>Logistic Details<br>MandatoryEnclouser<br>Enclosures',
                    showCancelButton: true,
                    showConfirmButton: true,
                    confirmButtonText: 'Yes',
                    cancelButtonText: 'No',
                    confirmButtonClass: 'btn btn-success',
                    cancelButtonClass: 'btn btn-danger',
                    type: 'info',
                    buttonsStyling: false
                    }).then(function (yes) {
                        
                        if (yes) {
                            CallSubmit();
                        }
                    },
                    function (no) {
                                                       
                    });
               }
                   
               
        }
        
        function BaseMaterial_OnHelpSelected() {
            var sID, sDs, aVal, IsChanged;

            sDs = GetValueByID('hdBMat2');
            sID = GetValueByID('hdBMatID2');
            SetValueByID('hdBMatID2', '', ''); SetValueByID('hdBMat2', '', '');
            if (IsBlank(sDs)) return;

            aVal = sID.split('|');
            if (aVal.length < 2) return;

	        IsChanged = allTrim(GetValueByID('hdBMatID')) != allTrim(aVal[0]);

            SetValueByID('hdBMat', '', sDs);
            SetValueByID('hdBMatID', '', allTrim(aVal[0]));
            SetValueByID('hdTnaTemp', '', allTrim(aVal[1]));
			    
	        if(!IsChanged) return;

            <% If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Response.Write("return;" & vbNewLine)  %>

            StyleCostsheetMaterial_UpdateStyleCostsheetMaterial();
        }
        function OpenActivityTemplate(jCalTp) {
            var pRowID;
            if(jCalTp > 0) pRowID = GetValueByID('hhdSTTnaID');
                else pRowID = GetValueByID('hhdTnaID');
            if(!IsBlank(pRowID))
                jsCallMasterForm('TNA', pRowID);
        }
        function OpenActivityTemplateHelp(sActivityCalendarType) {
	        var sBaseMaterialID, sSearchOn;

	        sBaseMaterialID = GetValueByID('hdTnaTemp'); 
            sSearchOn = "ISNULL(Tna.BaseMat,'') in ('"+ sBaseMaterialID +"','') And Tna.ActivityCalendarType="+ sActivityCalendarType +"";

	        if(sActivityCalendarType > 0) {
			        jsOpenHelp('229', 'hdSTTna', 'hdSTTnaID', '', sSearchOn, -1, 1);
		        }
	        else {
	            jsOpenHelp('229', 'hdTna', 'hdTnaID', '', sSearchOn, -1, 1);
	        }
        }
      
        function OpenHelp(jHelpID, TxtText, txtID) {
            var sSearchOn = '';

            switch (jHelpID) {	
                case '10':           // Customer's Department
                case '231':           // Customer's Contact 
                    sSearchOn = GetValueByID('hdCustomerID');
                    if(IsBlank(sSearchOn)) 
                    { alert('Please select Customer first'); return; }
                    sSearchOn = "AssoID in ('" + strTrans(sSearchOn, ",", "','") + "')";
                break;
            }
            jsOpenHelp(jHelpID, TxtText, txtID, '', sSearchOn, -1, 1, '');
        }
        //======================== Style Size Pack Matrix =================================
        function OpenSizePackEntry(jSizePackRowID) {
            var sURL = '', sParam='', sSetting='';
            sURL ="StyleColorSizeMatrix.aspx";
            sParam ="OptionID=<%=strOptionID%>&ItemID=<%=strpRowID%>&SizePackRowID="+jSizePackRowID+"&Mode=<%=intMode%>";
            OpenFormParamEx(sURL, sParam,'','');
        }

       //=================================================================================

        //========================= Open Masters / Help ===================================
        function CallSKUCount(jRepID) {
            var jStr='',sRepID='', sOptionID='', sDefValue='', sDefText='';
            switch (jRepID) {
                case '016':                 // Sample Listing
                    sOptionID ='401036000';
                    sDefValue ='016||||||||||||||||||||||||0|9|0||||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>||||||||||||||||||';
                    sDefText ='||||||||||||||||||||||';
                    break;
                case '017':                 // PO Listing
                    sOptionID ='401031000';
                    sDefValue ='017|||||||||||||||||||||||0|0||99|0|0||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>|||||||||||||||||||||||';
                    sDefText ='||||||||||||||||||||||';
                    break;
                case '011T':                // Test Reports
                    sOptionID ='<%=strOptionID%>';
                    sDefValue ='011T||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>||||||||||||||||||';
                    sDefText ='||||||||||||||||||||||';
                    break;
                case '120':                 // Quality Inspection Listing
                    sOptionID ='401042000';
                    sDefValue ='120||||||||||||||||||||||||0|SYS0000003|996||||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>||||||||||||||';
                    sDefText ='||||||||||||||||||||||';
                    break;
                case '021':                 // Invoice Listing
                    sOptionID ='401051000';
                    sDefValue ='021||||||||||||||||||||||||0|0||||0|0||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>|||||||';
                    sDefText ='||||||||||||||||||||||';
                    break;
            }
            jsOpenReport(jRepID, sOptionID, 1, 0, 0, 0, sDefValue, sDefText, "", "", "", "", "", "", "", 1);
        }

        function CallHistory(){
            var sURL = '', sParam='', sSetting='';
            sURL ="Helps/ColorHistory.aspx";
            sParam ="OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=11&type=CH";
            sSetting ='toolbar=no, status=yes, scrollbars, width=700, height=450';
            OpenFormParamEx(jRootPath + "/" + sURL, sParam, '_blank', sSetting, 0);
        }

        //---Calling Forms ---    
        function CallSampling() {
            var sURL = '', sParam='';
            sURL ="Sampling/SmplNav.aspx";
            sParam ="OptionID=301006000&mode=&RefID=&DtlID=&ItemID=<%=strpRowID%>";
            OpenFormParamEx(jRootPath + "/" + sURL, sParam, '_blank', '', 0);
        }
        //----------------------------------------------------------------- 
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

  //======== Loadability ======================================================
       function OnLoadabilityItemQtyChange()
        {
            document.Form1.txtItQtyContainer.value = getInteger(document.Form1.txtItQtyContainer.value);

            CalcLoadability(document.Form1.txtIQty, document.Form1.txtIPQtyContainer);
            CalcLoadability(document.Form1.txtOQty, document.Form1.txtOPQtyContainer);
            CalcLoadability(document.Form1.txtPalletQty, document.Form1.txtPalletQtyContainer);
        }
       function CalcLoadability(objQty, objConQty, Rval)
        {
            objQty.value = getInteger(objQty.value);
            if(objConQty != null) objConQty.value = ( (getInteger(objQty.value)>0) ? getInteger(document.Form1.txtItQtyContainer.value) / getInteger(objQty.value) : 0);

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

    // ===========================================================================

      // ============== Logisic - CBM / Weight Functions ===========================
        function SetDimnRadio(objRd)
		    {
            	SetRadioLabel(objRd);
			    CalcItemCBM()
			    CalcInnerPackCBM();
			    CalcMasterPackCBM();
			    CalcPalletCBM();
                if(document.Form1.rdOPDimn[0].checked)
                {               
                    setupControlsCF();               
                }
                if(document.Form1.rdOPDimn[1].checked)
                {
                    setupControlsCM();
                }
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
                CalcMasterPackCBM();
                calculateCBM();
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
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtOCBM.value = roundfloat(jCBM,4);
                document.Form1.txtODescr.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : '1')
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
                        Response.Write("jCBM = jCBM / (100*100*100);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>


                document.Form1.txtIDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : '1')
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
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtICBM.value = roundfloat(jCBM,4);
                document.Form1.txtIPDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : '1')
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
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtPalletCBM.value = roundfloat(jCBM,4);
                document.Form1.txtPalletDimn.value = ( (document.Form1.rdOPDimn[0].checked) ? '0' : '1')
                    +'x'+ getNumeric(document.Form1.txtPalletDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn2.value);
		    }

            function UpdatePOLogistic()
            {
                SetAttributeByID('btnUpdateLogistic','','click');
            }

        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <%
        Dim strValue As String

        ' === Style Header ==================================================================================
        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
        ' --- Form Title --------------------------------------------------
        Response.Write("<tr class='GroupHead' height='22'>")
        Response.Write("<td nowrap colspan='15' align='left'>")
        Response.Write("<a name='Top'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ProdDescr")) & IIf(IsSet <> 0, "- Set", "") & "&nbsp;Details")
        Response.Write(" - " & IIf(Trim(strpRowID) = "", "New Item", FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"))) & "")
        Response.Write("</a>&nbsp;</td>")
        Response.Write("<td nowrap align='right'>")
        Response.Write("<input id='btnbck' name='btnbck' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' TabIndex='76' />&nbsp;")
        Response.Write("</td>")
        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        ' --- Item Code, Enable, Intro Code, Alert, Buttons ---------------
        Response.Write("<tr height='22px'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;Code&nbsp;</td>")
        Response.Write("<td noWrap width='15%' colspan='1' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        
        '------------------ Start -------------------- Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code ---------------------------
        'If dtHdr.Rows(0).Item("ItemNo") <> "" Then
        'Response.Write("<input id='txtItemNo' readonly name='txtItemNo' type='text' style='width:100%' maxlength='50' value=' AC-" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='InputNoBorder questext2 Bold' TabIndex='1' />")
        'Else
        'If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
        '        Response.Write("<input id='txtItemNo' name='txtItemNo' type='text' style='width:100%' maxlength='50' value='" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='InputNoBorder questext2 Bold' TabIndex='1' />")
        'Else
        Response.Write("<input id='txtItemNo' name='txtItemNo' type='text' style='width:87' maxlength='50' " & IIf((intMode > 0) And CommonFxn.CodeGenerationLogic.IsFeedable("92"), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("ItemNo"), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' TabIndex='1' />")
        'End If
        
        'End If
        '------------------ End -------------------- Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code ---------------------------
        
        Response.Write("</td>")

        Response.Write("<td nowrap width='5%' align='right' valign='middle' class='BorderRight BorderTop questext2'>")
        If intMode > 0 Then
            Response.Write("<input type='checkbox' name='chkEnable' id='chkEnable' value='1' " & IIf(dtHdr.Rows(0).Item("recEnable") = 1, " checked ", "") & " />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(GetObjectByID(" & Chr(34) & "chkEnable" & Chr(34) & "))'>Enable</a>")
        Else : Response.Write("&nbsp;" & IIf(dtHdr.Rows(0).Item("recEnable") = 1, "Enabled", "Disabled") & "&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        If intMode > 0 Then
            Response.Write(FrontObject.BuildHTMLCombo("Self~0|Customer~1|Vendor~2", "cboIntro", Val(dtHdr.Rows(0).Item("Introby")), _
                "SetComboBoxByID(" & Chr(34) & "cboIntro" & Chr(34) & "," & Chr(34) & "hdIntro" & Chr(34) & ")", 0, intMode > 0, "90px", ""))
        Else
            Response.Write("" & IIf(dtHdr.Rows(0).Item("Introby") = 2, "Vendor", IIf(dtHdr.Rows(0).Item("Introby") = 1, "Customer", "Self")) & "")
        End If
        Response.Write("<h0 style=color:red>&nbsp; Code&nbsp;<sup style='color:red'>*</sup></h0><input type='hidden' name='hdIntro' id='hdIntro' value='" & dtHdr.Rows(0).Item("Introby") & "' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
        Response.Write("<input id='txtIntroCode' name='txtIntroCode' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("IntroCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='16'>")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;Design NO.&nbsp;</td>")
        Response.Write("<td nowrap width='23%'  align='left' valign='middle' class='BorderRight BorderTop'>")
        Response.Write("<input id='txtDesignNO' name='txtDesignNO' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("DesignNO"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='16'>")
        Response.Write("</td>")
        If blnAlertColorLevel Then
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Alert&nbsp;</td>")
            Response.Write("<td noWrap width='21%' align='left' valign='middle' class='BorderTop'>")
            If intMode > 0 Then
                Response.Write(FrontObject.BuildHTMLCombo("Red~0|Yellow~1|Green~2", "cboAlertColorCode", Val(dtHdr.Rows(0).Item("ColorID")), _
                    "SetComboBoxByID(" & Chr(34) & "cboAlertColorCode" & Chr(34) & "," & Chr(34) & "hdAlertColorCode" & Chr(34) & ")", 0, intMode > 0))
            Else
                Response.Write("" & IIf(dtHdr.Rows(0).Item("ColorID") = 2, "Green", IIf(dtHdr.Rows(0).Item("ColorID") = 1, "Yellow", "Red")) & "")
            End If
            Response.Write("<input type='hidden' name='hdAlertColorCode' id='hdAlertColorCode' value='" & dtHdr.Rows(0).Item("ColorID") & "' />")
            Response.Write("<input type='hidden' name='hdAlertColorCodeOld' id='hdAlertColorCodeOld' value='" & dtHdr.Rows(0).Item("ColorID") & "' />")
            Response.Write("<input type='hidden' name='hdColorRemarks' id='hdColorRemarks' value='' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
            If dtHdr.Rows(0).Item("AlertColorCodeCount") <> 0 Then
                Response.Write("<img style='cursor: pointer' alt='Alert History' onclick='CallHistory()' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
        Else : Response.Write("<td noWrap width='20%' colspan='4'>&nbsp;</td>")
        End If
                
        Response.Write("<td noWrap width='25%' colspan='4' align='right' valign='middle' class='BorderRight BorderTop'>&nbsp;")
        If btnUpdate.Visible Then Response.Write("<input type='button' id='btnUpdateNow' name='btnUpdateNow' value='Update'   onclick='ShowValidation();' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
        Response.Write("<input type='button' id='btnUpdateFinally' name='btnUpdateFinally' value='Update' onclick='CallSubmitFinally()' class='InputButtonBorder XXSmall' style='width:60px; height:20px; display: none;' />")
        If btnCopy.Visible Then Response.Write("<input type='button' id='btnCopyNow' name='btnCopyNow' value='Save As' onclick='ClickButton(GetObjectByID(" & Chr(34) & "btnCopy" & Chr(34) & "))' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
        If btnApprove.Visible Then Response.Write("<input type='button' id='btnApproveNow' name='btnApproveNow' value='Approve' onclick='ClickButton(GetObjectByID(" & Chr(34) & "btnApprove" & Chr(34) & "))' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
        If btnRework.Visible Then Response.Write("<input type='button' id='btnReworkNow' name='btnReworkNow' value='Rework' onclick='ClickButton(GetObjectByID(" & Chr(34) & "btnRework" & Chr(34) & "))' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
        If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "STYLEENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
        Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemDescription")
        ' --- Item Description, Image -------------------------------------
        Response.Write("<tr height='22px'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='top' class='BorderLeft BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<img style='cursor: pointer' " & _
            " onclick='ShowTree(" & Chr(34) & "ItemDescription" & Chr(34) & ")' " & _
            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
            " name='exImgItemDescription' id='exImgItemDescription' />")
        Response.Write("&nbsp;<a class='questions' style=color:red href='javascript:ShowTree(" & Chr(34) & "ItemDescription" & Chr(34) & ")'/>")
        Response.Write("Description</a>&nbsp;<sup style='color:red'>*</sup>&nbsp;</td>")


        Response.Write("<td noWrap width='73%' colspan='6' align='left' valign='top' class='BorderRight BorderTop questext2'>")
        Response.Write("<textarea id='txtStyleDescr' name='txtStyleDescr' TabIndex='4' rows='1' class='InputNoBorder questext2' style='width:100%' onblur='ItemDescrSize(false)' onfocus='ItemDescrSize(true)' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readOnly ", "") & ">" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "</textarea>")
        Response.Write("</td>")
                
        ' Customer
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")'>")
        Response.Write("Customer</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
        Response.Write("<input type='hidden' id='hdCustomerID2' name='hdCustomerID2' value='' />")
        Response.Write("<input type='button' id='btnCustomerHelpSelected' name='btnCustomerHelpSelected' onclick='javascript:CustomerHelpSelected()' style='display:none' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdCustomer' name='hdCustomer' type='text' value='" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "' " _
            & " onclick='javascript:jsCallMasterForm( " & Chr(34) & "CUS" & Chr(34) & ", GetValueByID( " & Chr(34) & "hdCustomerID" & Chr(34) & "))' " _
            & " readonly class='InputNoBorder questions' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            strValue = "jsOpenHelp('979','hdCustomer','hdCustomerID2','btnCustomerHelpSelected','',-1,0,'');"
            Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdCustomerID','hdCustomer') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")
            'Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "979" & Chr(34) & ", " & Chr(34) & "hdCustomer" & Chr(34) & ", " & Chr(34) & "hdCustomerID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
            '               & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
                
        Response.Write("<td rowspan='7' colspan='4' width='25%' align='center' valign='center' class='BorderRight'>")
        If Trim(strImageFileName) <> "" Then
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                   & "Images\" & Trim(dtHdr.Rows(0).Item("ImageName"))
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                   "&Width=180&Height=150"
            Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        ' --- Product, Code 2, & Department -------------------------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "035" & Chr(34) & ")'>")
        Response.Write("Product</a>&nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("" & Trim(dtHdr.Rows(0).Item("ProdDescr")) & "")
        Response.Write("</td>")

        ' Code 2
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21") & "&nbsp;</td>")
        Response.Write("</td>")
        Response.Write("<td nowrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
        Response.Write("<input id='txtIntroCode2' name='txtIntroCode2' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("IntroCode2"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='16'>")
        Response.Write("</td>")

        ' Customer Department
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Department&nbsp;")
        Response.Write("<input type='hidden' id='hdCustDeptID' name='hdCustDeptID' value='" & dtHdr.Rows(0).Item("CustDeptID") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop questext2'>")
        Response.Write("<input id='hdCustDept' name='hdCustDept' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("CustDept")), "'", "&#39;") & "' TabIndex='68' " _
            & " readonly class='InputNoBorder questext2' style='width:96%;" & IIf(Val(dtHdr.Rows(0).Item("CustomerHasDept")) < 1, "display:none;", "") & "'' />")
        Response.Write("<span name='spnHelpCustDeptID' id='spnHelpCustDeptID' style='" & IIf(Val(dtHdr.Rows(0).Item("CustomerHasDept")) < 1, "", "display:none;") & "'>Not Applicable</span>")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer; " & IIf(Val(dtHdr.Rows(0).Item("CustomerHasDept")) < 1, "display:none;", "") & "' onclick='OpenHelp(" & Chr(34) & "10" & Chr(34) & ", " & Chr(34) & "hdCustDept" & Chr(34) & ", " & Chr(34) & "hdCustDeptID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelpCustDeptID' id='imgHelpCustDeptID' TabIndex='125' />")
            
            
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------
                
        ' --- Product Category, Brief Description, & Product Manager ------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "015" & Chr(34) & ")'>")
        Response.Write("Category</a>&nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("" & Trim(dtHdr.Rows(0).Item("CatgDescr")) & "")
        Response.Write("</td>")

        ' Brief Description
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22") & "&nbsp;</td>")
        Response.Write("</td>")
        Response.Write("<td nowrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
        Response.Write("<input id='txtBStyleDescr' name='txtBStyleDescr' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("ItemBriefDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='16'>")
        Response.Write("</td>")

        ' Product Manager
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm( " & Chr(34) & "CUS" & Chr(34) & ", GetValueByID( " & Chr(34) & "hdCustomerID" & Chr(34) & "))'>")
        Response.Write("Product Manager</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdProductManagerID' name='hdProductManagerID' value='" & dtHdr.Rows(0).Item("ProductManagerID") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdProductManager' name='hdProductManager' type='text' value='" & Replace(dtHdr.Rows(0).Item("ProductManager"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "231" & Chr(34) & ", " & Chr(34) & "hdProductManager" & Chr(34) & ", " & Chr(34) & "hdProductManagerID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdProductManagerID','hdProductManager') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        ' --- Product Sub Category, Season, & Stylist ---------------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "020" & Chr(34) & ")'>")
        Response.Write("Sub Category</a>&nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("" & Trim(dtHdr.Rows(0).Item("SubCatgDescr")) & "")
        Response.Write("</td>")

        ' Season
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "005" & Chr(34) & ")'>")
        'Response.Write("Season</a>&nbsp;")
         Response.Write("" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~52") & "</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdSeasonID' name='hdSeasonID' value='" & dtHdr.Rows(0).Item("SeasonID") & "' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='21%' colspan='1' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdSeason' name='hdSeason' type='text' value='" & Replace(dtHdr.Rows(0).Item("SeasonDescr"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "203" & Chr(34) & ", " & Chr(34) & "hdSeason" & Chr(34) & ", " & Chr(34) & "hdSeasonID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdSeasonID','hdSeason') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")
            
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        ' Stylist
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm( " & Chr(34) & "CUS" & Chr(34) & ", GetValueByID( " & Chr(34) & "hdCustomerID" & Chr(34) & "))'>")
        Response.Write("Stylist</a>&nbsp;")
        Response.Write("<input type='hidden' name='hdStylistID' id='hdStylistID' value='" & dtHdr.Rows(0).Item("StylistID") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdStylist' name='hdStylist' type='text' value='" & Replace(dtHdr.Rows(0).Item("Stylist"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "231" & Chr(34) & ", " & Chr(34) & "hdStylist" & Chr(34) & ", " & Chr(34) & "hdStylistID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdStylistID','hdStylist') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        ' --- Theme, Sample Available, & Buyer ----------------------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "007" & Chr(34) & ")'>")
        Response.Write("" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & "</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdThemeID' name='hdThemeID' value='" & dtHdr.Rows(0).Item("ThemeID") & "' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='21%' colspan='1' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdTheme' name='hdTheme' type='text' value='" & Replace(dtHdr.Rows(0).Item("ThemeDescr"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "973" & Chr(34) & ", " & Chr(34) & "hdTheme" & Chr(34) & ", " & Chr(34) & "hdThemeID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdThemeID','hdTheme') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        ' Sample Available
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<input type='checkbox' name='chkSample' id='chkSample' value='1' " _
            & " " & IIf(Trim(dtHdr.Rows(0).Item("Sampleavlble")) = "", "", " checked ") & " " & IIf(intMode <> 0, " onclick='javascript:SetSmplArtAvalable(" & Chr(34) & "chkSample" & Chr(34) & ", " & Chr(34) & "txtSampleavlble" & Chr(34) & ", 0)' ", " disabled ") & " />")
        Response.Write("&nbsp;<a class='questext' " & IIf(intMode <> 0, " href='javascript:SetSmplArtAvalable(" & Chr(34) & "chkSample" & Chr(34) & ", " & Chr(34) & "txtSampleavlble" & Chr(34) & ", 1)' ", " disabled ") & ">Sample Available</a>&nbsp;")
        Response.Write("</td>")

        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("<input type='text' id='txtSampleavlble' name='txtSampleavlble' maxLength='200' class='InputNoBorder questext2 ' " _
            & " " & IIf(intMode = 0, "readonly", "") & " value='" & Replace(dtHdr.Rows(0).Item("Sampleavlble"), "'", "&#39;") & "' " _
            & " style='width:100%; visibility: " & IIf(Trim(dtHdr.Rows(0).Item("Sampleavlble")) = "", "hidden", "visible") & ";' />")
        Response.Write("</td>")

        ' Buyer
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm( " & Chr(34) & "CUS" & Chr(34) & ", GetValueByID( " & Chr(34) & "hdCustomerID" & Chr(34) & "))'>")
        Response.Write("Buyer</a>&nbsp;")
        Response.Write("<input type='hidden' name='hdBuyerID' id='hdBuyerID' value='" & dtHdr.Rows(0).Item("BuyerID") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdBuyer' name='hdBuyer' type='text' value='" & Replace(dtHdr.Rows(0).Item("Buyer"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "231" & Chr(34) & ", " & Chr(34) & "hdBuyer" & Chr(34) & ", " & Chr(34) & "hdBuyerID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdBuyerID','hdBuyer') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------

        ' --- Classification, Artwork Available, & Technician -------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "012" & Chr(34) & ")'>")
        Response.Write("" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26") & "</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdClassificationID' name='hdClassificationID' value='" & dtHdr.Rows(0).Item("ClassificationID") & "' />")
        Response.Write("</td>")
        Response.Write("<td nowrap width='21%' colspan='1' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdClassification' name='hdClassification' type='text' value='" & Replace(dtHdr.Rows(0).Item("ClassificationDescr"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "974" & Chr(34) & ", " & Chr(34) & "hdClassification" & Chr(34) & ", " & Chr(34) & "hdClassificationID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdClassificationID','hdClassification') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        ' Artwork Available
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<input type='checkbox' name='chkArtWork' id='chkArtWork' value='1' " _
            & " " & IIf(Trim(dtHdr.Rows(0).Item("Artworkavlble")) = "", "", " checked ") & " " & IIf(intMode <> 0, " onclick='javascript:SetSmplArtAvalable(" & Chr(34) & "chkArtWork" & Chr(34) & ", " & Chr(34) & "txtArtworkavlble" & Chr(34) & ", 0)' ", " disabled ") & " />")
        Response.Write("&nbsp;<a class='questext' " & IIf(intMode <> 0, " href='javascript:SetSmplArtAvalable(" & Chr(34) & "chkArtWork" & Chr(34) & ", " & Chr(34) & "txtArtworkavlble" & Chr(34) & ", 1)' ", " disabled ") & ">Artwork Available</a>&nbsp;")
        Response.Write("</td>")

        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("<input type='text' id='txtArtworkavlble' name='txtArtworkavlble' maxLength='200' class='InputNoBorder questext2 ' " _
            & " " & IIf(intMode = 0, "readonly", "") & " value='" & Replace(dtHdr.Rows(0).Item("Artworkavlble"), "'", "&#39;") & "' " _
            & " style='width:100%; visibility: " & IIf(Trim(dtHdr.Rows(0).Item("Artworkavlble")) = "", "hidden", "visible") & ";' />")
        Response.Write("</td>")

        ' Technician
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm( " & Chr(34) & "CUS" & Chr(34) & ", GetValueByID( " & Chr(34) & "hdCustomerID" & Chr(34) & "))'>")
        Response.Write("Technician</a>&nbsp;")
        Response.Write("<input type='hidden' id='hdDesignerID' name='hdDesignerID' value='" & dtHdr.Rows(0).Item("DesignerID") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
        Response.Write("<input id='hdDesigner' name='hdDesigner' type='text' value='" & Replace(dtHdr.Rows(0).Item("Designer"), "'", "&#39;") & "' " _
            & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "231" & Chr(34) & ", " & Chr(34) & "hdDesigner" & Chr(34) & ", " & Chr(34) & "hdDesignerID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdDesignerID','hdDesigner') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        Response.Write("</tr>")
        ' -----------------------------------------------------------------
                
        ' --- Unit, Size Group, & Brand -----------------------------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>")
        Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "050" & Chr(34) & ")'>")
        Response.Write("Unit</a>&nbsp;")
        Response.Write("</td>")
        Response.Write("<td nowrap width='23%' colspan='2' align='left' valign='middle' class='BorderTop'>")
    %>
    <asp:DropDownList ID="cboUnit" runat="server" Height="22" Width="100%" CssClass="questext2"
        TabIndex="34">
    </asp:DropDownList>
    <% 
        If Not cboUnit.Visible And cboUnit.Items.Count > 0 Then
            Response.Write(cboUnit.SelectedItem.Text)
        ElseIf Not cboUnit.Visible Then
            Response.Write("&nbsp;")
        End If
        Response.Write("</td>")

        ' Size Group
        If IsSize > 0 Then
            Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "025" & Chr(34) & ")'>")
            Response.Write("Size Group</a>&nbsp;</td>")
            Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
    %>
    <asp:DropDownList ID="cboSizeGroup" runat="server" Height="22" Width="100%" CssClass="questext2"
        TabIndex="34">
    </asp:DropDownList>
    <% 
 
        If Not cboSizeGroup.Visible And cboSizeGroup.Items.Count > 0 Then
            Response.Write("<span id='spnSizeGroupText' name='spnSizeGroupText'>" & Trim(cboSizeGroup.SelectedItem.Text) & "</span>")
        ElseIf Not cboSizeGroup.Visible Then
            Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
    Else
        Response.Write("<td noWrap width='25%' colspan='4' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;</td>")
    End If
                    
    ' Brand
    Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
    Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "022" & Chr(34) & ")'>")
    Response.Write("Brand</a>&nbsp;")
    Response.Write("<input type='hidden' id='hdBrandID' name='hdBrandID' value='" & dtHdr.Rows(0).Item("BrandID") & "' />")
    Response.Write("</td>")
    Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
    Response.Write("<input id='hdBrand' name='hdBrand' type='text' value='" & Replace(dtHdr.Rows(0).Item("BrandDescr"), "'", "&#39;") & "' " _
        & " readonly class='InputNoBorder questext2' style='width:96%' TabIndex='68' />")
    Response.Write("</td>")
    Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
    If intMode <> 0 Then
        Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "975" & Chr(34) & ", " & Chr(34) & "hdBrand" & Chr(34) & ", " & Chr(34) & "hdBrandID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
        Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdBrandID','hdBrand') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

    Else : Response.Write("&nbsp;")
    End If
    Response.Write("</td>")

    Response.Write("</tr>")
    ' -----------------------------------------------------------------
    
    ' --- Freights Start And Currency-------------------By Deepak 17Dec 2014
    Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
       & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand And intMode > 0, "", "none") & "'>")
    Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>")
    Response.Write("&nbsp;Freight&nbsp;</td>")
    Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
    Response.Write("<input type='text' id='txtFreight' name='txtFreight' maxLength='10' onchange='CalcStyleCSCost_Freight(0);' " _
        & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0); CalcStyleCSCost_Freight(0);'", " readonly ") & " " _
        & " value='" & Format(dtHdr.Rows(0).Item("FreightAmt"), "##0.####") & "'  " _
        & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
    Response.Write("</td>")
   
    Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>")
    Response.Write("&nbsp;Currency Conversion in INR&nbsp;</td>")
    Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
    Response.Write("<input type='text' id='txtINRAmount' name='txtINRAmount' maxLength='10' " _
       & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
       & " value='" & Format(dtHdr.Rows(0).Item("INRAmountMst"), "##0.##") & "'  " _
       & " class='InputBorder questext2' style='width:100px; text-align: right' />")
    Response.Write("</td>")  
    '----Currency ---------------------------------------------------------------------- BY Anoop
    
    Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
    Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "180" & Chr(34) & ")'>")
    Response.Write("Currency</a>&nbsp;")
    Response.Write("<input type='hidden' id='hdCurrencyID' name='hdCurrencyID' style='width:100px'  value='" & dtHdr.Rows(0).Item("CurrencyID") & "' />")
    Response.Write("</td>")
    Response.Write("<td noWrap width='21%' colspan='2' align='left' valign='middle' class='BorderTop'>")
    Response.Write("<input id='hdCurrency' name='hdCurrency' type='text' value='" & Replace(dtHdr.Rows(0).Item("CurrencyDescr"), "'", "&#39;") & "' " _
        & " readonly class='InputNoBorder questext2' style='width:100px' TabIndex='68' />")
    Response.Write("</td>")
    Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
    If intMode <> 0 Then
        Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "6" & Chr(34) & ", " & Chr(34) & "hdCurrency" & Chr(34) & ", " & Chr(34) & "hdCurrencyID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
        Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdCurrencyID','hdCurrency') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")
    Else : Response.Write("&nbsp;")
    End If
   
    
    ' --- Freights End-------------------By Deepak 17Dec 2014
 
    ' --- CBM, Weight, Stock Level, & Image Buttons -------------------
    Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

    Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
    Response.Write("&nbsp;CBM&nbsp;</td>")
    Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
    Response.Write("<input type='text' id='txtCBM' name='txtCBM' maxLength='10' " _
        & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
        & " value='" & Format(dtHdr.Rows(0).Item("CBM"), "##0.####") & "'  " _
        & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
    Response.Write("</td>")
                    
    ' Weight
    Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
    Response.Write("&nbsp;Weight&nbsp;</td>")
    Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
    Response.Write("<input type='text' id='txtweight' name='txtweight' maxLength='10' " _
        & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
        & " value='" & Format(dtHdr.Rows(0).Item("Weight"), "##0.##") & "'  " _
        & " class='InputBorder questext2' style='width:100px; text-align: right' />")
                    
    Response.Write("&nbsp;&nbsp;<input type='radio' id='rdOPwt_0' style='width:10px' value='0' name='rdOPWt' " & IIf(dtHdr.Rows(0).Item("weightunit") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdOPwt" & Chr(34) & "," & Chr(34) & "weightunit" & Chr(34) & ", 0)'    TabIndex='53' />")
    Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabelByID(" & Chr(34) & "rdOPwt" & Chr(34) & "," & Chr(34) & "weightunit" & Chr(34) & ", 0)'>Kgs</a>")
    Response.Write("&nbsp;&nbsp;<input type='radio' id='rdOPwt_1' style='width:10px' value'1' name='rdOPWt' " & IIf(dtHdr.Rows(0).Item("weightunit") <> 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdOPwt" & Chr(34) & "," & Chr(34) & "weightunit" & Chr(34) & ", 1)' TabIndex='54' />")
    Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabelByID(" & Chr(34) & "rdOPwt" & Chr(34) & "," & Chr(34) & "weightunit" & Chr(34) & ", 1)'>Lbs</a>")
    Response.Write("<input type='hidden' id='weightunit' name='weightunit' value='" & Val(dtHdr.Rows(0).Item("weightunit")) & " ' >")
    Response.Write("</td>")

    ' Stock Level
    If Trim(strpRowID) <> "" And (IsColor + IsSize) = 0 And IsSet = 0 And blnViewStockLevel Then
        Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Stock Level<sup>&nbsp;MIN</sup>&nbsp;</td></td>")
        Response.Write("<td noWrap width='23%' colspan='3' align='left' valign='middle' class='BorderRight BorderTop BorderBottom'>")
        Response.Write("<input type='text' id='txtItemMinStock' name='txtItemMinStock' maxLength='10' " _
            & " " & IIf(blnEditStockLevel, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
            & " value='" & Format(dtHdr.Rows(0).Item("MinStock"), "##0.##") & "'  " _
            & " class='InputNoBorder questext2' style='width:100px; Text-Align: right' />")
        Response.Write("<input type='hidden' id='txtItemStockRowID' name='txtItemStockRowID' value='" & Trim(dtHdr.Rows(0).Item("MinStockRowID")) & "' />")
        Response.Write("</td>")
    Else
        Response.Write("<td noWrap width='25%' colspan='4' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>&nbsp;</td>")
    End If

                    
    Response.Write("<td noWrap width='13%' colspan='2' align='right' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
    If intMode <> 0 Then
    %>
    <input type="file" id="inpfileup" name="inpfileup" runat="server" class="InputButtonBorder"
        style="width: 70px;" />
    <%
    End If
    Response.Write("&nbsp;</td>")

    Response.Write("<td noWrap width='12%' colspan='2' align='right' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>&nbsp;")
    If btnRemImage.Visible Then Response.Write("<input type='button' id='btnRemoveImage' name='btnRemoveImage' value='Remove' onclick='ClickButton(GetObjectByID(" & Chr(34) & "btnRemImage" & Chr(34) & "))' class='inputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
    Response.Write("</td>")

    Response.Write("</tr>")
    
    If blnHologram Then
        'Holograme 
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Hologram No. &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input type='text' id='txthologramNo' name='txthologramNo' " _
            & " value='" & Trim(dtHdr.Rows(0).Item("HologramNo")) & "'  " _
            & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
        Response.Write("</td>")
    
        'HoloGram Establish Date
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Hologram Establish Date &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write(FrontObject.GetC1DateTextHTML("txtHologram_EstablishDt", "hdHologram_EstablishDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_EstablishDt")), , intMode > 0,False,0,True,"onEstablishDateChange()"))
             
        
        'Exiry Date
        
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Hologram Expiry Date &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
    
        Response.Write(FrontObject.GetC1DateTextHTML("txtHologram_ExpiryDt", "hdHologram_ExpiryDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_ExpiryDt")), , intMode > 0))
    
        Response.Write("</tr>")
    
    
        'Holograme User 
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Hologram Responsible User &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input id='hdUser' name='hdUSer' type='text' value='" & Replace(dtHdr.Rows(0).Item("Holoram_User"), "'", "&#39;") & "' " _
        & " readonly class='InputNoBorder questext2' style='width:90%' TabIndex='68' />")
        'Response.Write("</td>")
        ' Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "36" & Chr(34) & ", " & Chr(34) & "hdUser" & Chr(34) & ", " & Chr(34) & "hdUserID" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
      
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
    End If
   
    If CommonFxn.GetValidationValue("105") > 0 Then     'Validation 105 for Indina INC BY Anoop 
        ' Vendor Name
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Vendor&nbsp;")
        Response.Write("<input type='hidden' name='hdVendorName' id='hdVendorName' value='" & dtHdr.Rows(0).Item("VendorName") & "' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input id='hdVendorDesp' name='hdVendorDesp' type='text' value='" & Replace(dtHdr.Rows(0).Item("VendorDesp"), "'", "&#39;") & "' " _
        & " readonly class='InputNoBorder questext2' style='width:90%' TabIndex='68' />")
        If intMode <> 0 Then
            Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "209" & Chr(34) & ", " & Chr(34) & "hdVendorDesp" & Chr(34) & ", " & Chr(34) & "hdVendorName" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
      
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
        
        ' Vendor Code 
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Vendor Code &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input type='text' id='txtVendorCode' name='txtVendorCode' " _
              & " value='" & Trim(dtHdr.Rows(0).Item("VendorCode")) & "'  " _
              & " class='InputBorder questext2' style='width:100px; Text-Align: Left' />")
       
        Response.Write("</tr>")
        '--------------------------------------------- Vendor Cap MOQ Production Lead Time    by Anoop  --------------------------------------------------------
        Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
               & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Vendor capacity (Per Month) &nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input type='text' id='hdVendorCap' name='hdVendorCap' maxLength='10' " _
                 & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
                 & " value='" & Format(dtHdr.Rows(0).Item("VendorCap"), "##0.####") & "'  " _
                 & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Minimum Order QTY(MOQ)&nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input type='text' id='txtMOQMst' name='txtMOQMst' " _
               & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
               & " value='" & Trim(dtHdr.Rows(0).Item("MOQMst")) & "'  " _
               & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
        Response.Write("</td>")
        Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("&nbsp;Production Lead Time(IN Day's)&nbsp;</td>")
        Response.Write("<td noWrap width='23%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
        Response.Write("<input type='text' id='txtPLTMst' name='txtPLTMst' " _
              & " " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " " _
              & " value='" & Trim(dtHdr.Rows(0).Item("PLTMst")) & "'  " _
              & " class='InputBorder questext2' style='width:100px; Text-Align: right' />")
        Response.Write("</td>")
        Response.Write("</tr>")
    End If
    ' -----------------------------------------------------------------
    Response.Write("</table>")
    '===================================================================================================
    %>
    <%

        ' === Yellow Band ===================================================================================
        If Trim(strpRowID) <> "" Then
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                    
            ' ------- Status Change ----------------------------------
            If Not IsDBNull(dtHdr.Rows(0).Item("StatusDate")) Then
                Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='6' class='BorderBottom questext2'>")
                strValue = "Item is " & IIf(dtHdr.Rows(0).Item("recEnable") = 1, "<span class='Bold'>Re-continued</span>", "<span class='ErrorMessage Bold'>Dis-continued</span>") _
                    & " on <u>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StatusDate"), intDtFormat, True) & "</u>" _
                    & " as " & Chr(34) & Trim(dtHdr.Rows(0).Item("StatusCancelDescr")) & Chr(34) & " "
                Response.Write(strValue & "</td></tr>")
            End If
                    
            ' ------- SKU Counts -------------------------------------
            Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='6' class='BorderBottom'>")
            Response.Write("<a " & IIf(dtHdr.Rows(0).Item("SKUCountSR") > 0, "href='javascript:CallSKUCount(" & Chr(34) & "016" & Chr(34) & ")'", " disabled ") & " class='questions'>" & Format(dtHdr.Rows(0).Item("SKUCountSR"), "##,##0") & " " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "</a>")
            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    
            Response.Write("<a " & IIf(dtHdr.Rows(0).Item("SKUCountPO") > 0, "href='javascript:CallSKUCount(" & Chr(34) & "017" & Chr(34) & ")'", " disabled ") & " class='questions'>" & Format(dtHdr.Rows(0).Item("SKUCountPO"), "##,##0") & " " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01") & "</a>")
            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    
            Response.Write("<a " & IIf(dtHdr.Rows(0).Item("SKUCountTestReport") > 0, "href='javascript:CallSKUCount(" & Chr(34) & "011T" & Chr(34) & ")'", " disabled ") & " class='questions'>" & Format(dtHdr.Rows(0).Item("SKUCountTestReport"), "##,##0") & " Test Reports</a>")
            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    
            Response.Write("<a " & IIf(dtHdr.Rows(0).Item("SKUCountInsp") > 0, "href='javascript:CallSKUCount(" & Chr(34) & "120" & Chr(34) & ")'", " disabled ") & " class='questions'>" & Format(dtHdr.Rows(0).Item("SKUCountInsp"), "##,##0") & " Inspections</a>")
            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                    
            Response.Write("<a " & IIf(dtHdr.Rows(0).Item("SKUCountShip") > 0, "href='javascript:CallSKUCount(" & Chr(34) & "021" & Chr(34) & ")'", " disabled ") & " class='questions'>" & Format(dtHdr.Rows(0).Item("SKUCountShip"), "##,##0") & " Shipments</a>")
            Response.Write("</td></tr>")

            Dim strCommText, strCommStyle, sContext As String
            sContext = Trim(dtHdr.Rows(0).Item("IntroCode"))
            sContext = IIf(Trim(sContext) <> "", " (", "") & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2) & IIf(Trim(sContext) <> "", ")", "")
            sContext = "Item " & FrontObject.FixURL(sContext, False)
                        
            ' ------- Comment & Enclosure - Yellow band --------------
            Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='6' class='GroupBorderBottom'>")
            Response.Write("<a href='javascript:CallSampling()' class='questions'>Sampling</a>")

            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
            strValue = "jsCallMasterForm(" & Chr(34) & "UDP" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & ")"
            Response.Write("<a class='questions' href='javascript:" & strValue & "'>More Details</a>")

            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
            strCommText = "" : strCommStyle = ""
            strCommText = POFxn.GetCommentText("11", strpRowID, strCommStyle, CommonFxn.User.ID, False)
            strValue = "jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
            Response.Write("<a href='javascript:" & strValue & "' class='" & strCommStyle & "'>" & strCommText & "</a>")

            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
            strValue = " jsCallMasterForm(" & Chr(34) & "MAN_ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
            Response.Write("<a href='javascript:" & strValue & "' class='questions" & IIf(dtHdr.Rows(0).Item("MandatoryEnclCount") > 0, " Bold", "") & "'>")
            Response.Write("<input type='hidden' id='hdMandatoryEnclCount' name='hdMandatoryEnclCount' value='" & dtHdr.Rows(0).Item("MandatoryEnclCount") & "' />")
            Response.Write("" & Format(dtHdr.Rows(0).Item("MandatoryEnclCount"), "0") & " Mandatory Enclosure(s)</a>")

            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
            strValue = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
            Response.Write("<a href='javascript:" & strValue & "' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
            Response.Write("<input type='hidden' id='hdEnclCount' name='hdEnclCount' value='" & dtHdr.Rows(0).Item("EnclCount") & "' />")
            Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td class='FourPX' valign='middle' colspan='6'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End If 
        ' ===================================================================================================
    If lblErrorMsg.Visible Then%>
        <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:Label>&nbsp;
    <% End If%>    
    
    <!--===== TabList Div =====================================================================================-->
    <div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">  
                    <li><a id = "exHdrItemColorMatrix_a" onclick="MakeMeSelected(this.id,'exHdrItemColorMatrix')"; ><strong>Color Matrix</strong></a></li>
                    <li><a id = "exHdrItemSizeMatrix_a" onclick="MakeMeSelected(this.id,'exHdrItemSizeMatrix')"; ><strong>Size Pack Matrix</strong></a></li>
                    <li><a id = "exHdrSourcingDetails_a" onclick="MakeMeSelected(this.id,'exHdrSourcingDetails')"; ><strong>Sourcing & Manufacturing Details</strong></a></li>
                    <li><a id = "exHdrRateList_a" onclick="MakeMeSelected(this.id,'exHdrRateList')"; ><strong>Rate List</strong></a></li>
                    <li><a id = "exHdrStockLevel_a" onclick="MakeMeSelected(this.id,'exHdrStockLevel')"; ><strong>Stock Level</strong></a></li>
                    <li><a id = "exHdrCatalogueDetails_a" onclick="MakeMeSelected(this.id,'exHdrCatalogueDetails')"; ><strong>Catalogue Details</strong></a></li>
                    <li><a id = "exHdrStyleCostsheet_a" onclick="MakeMeSelected(this.id,'exHdrStyleCostsheet')"; ><strong>Style Costsheet</strong></a></li>
                    <li><a id = "exHdrItemMatrix_a" onclick="MakeMeSelected(this.id,'exHdrItemMatrix')"; ><strong>Item Matrix</strong></a></li>
                    
                    <% If blnLogisticFromItem Then%>
                    <li><a id = "exHdrLogisticVoyage_a" onclick="MakeMeSelected(this.id,'exHdrLogisticVoyage')"; ><strong>Logistic Details</strong></a></li>
                    <% End If%>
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
    
        DisplayColorMatrix()
        DisplaySizePackMatrix()
        DisplaySourcingDetails()
        DisplayRateList()
        DisplayStockLevel()
        DisplayCatalogueSetting()
        DisplayStyleCostSheet()
        DisplayItemMatrix()
            If blnLogisticFromItem Then
                DisplayPOItemLogisticDetails()
            End If
        If blnHologram Then DisplayHologramImages()
            DisplayQRParam()
            DisplayStyleRemarks() ' add by rajeev for Something else on 08-06-2018
        %>
    </div>
    <% 
        
        ' === Footer ========================================================================================
        Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
        Response.Write("<tr>")
        Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
        Response.Write("<td nowrap align='Right' class='BorderPageBottom silver XXSmall' height='20'>&nbsp;")
        Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
             & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
             & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")

        Response.Write("&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr>")
        Response.Write("<td colspan='6'>")
        Response.Write("<input type='hidden' id='hdCBM20' name='hdCBM20' value='" & dtCmb20.Rows(0).Item("CBM20") & "' />")
        Response.Write("<input type='hidden' id='hdCBM40' name='hdCBM40' value='" & dtCmb40.Rows(0).Item("CBM40") & "' />")
        Response.Write("<input type='hidden' id='hdCBM40HQ' name='hdCBM40HQ' value='" & dtCmb40HQ.Rows(0).Item("CBM40HQ") & "' />")
        Response.Write("<input type='hidden' id='hdDtlID' name='hdDtlID' />")
        Response.Write("<input type='hidden' name='hdMatID' id='hdMatID' />")
        Response.Write("<input type='hidden' id='hdStyleRowID' name='hdStyleRowID' value='" & strpRowID & "' />")
        Response.Write("<input type='hidden' name='hdDoNotSaveColor' id='hdDoNotSaveColor' />")
        Response.Write("<input type='hidden' name='hdStockLevel_Save' id='hdStockLevel_Save' />")
	        
        'Response.Write("<input type='hidden' id='hdStyleCostsheet' name='hdStyleCostsheet' />")
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("</table>")
        ' ===================================================================================================
    %>
    <div style="display: none">
        <input type="button" id="btnUpdate" name="btnUpdate" value="Update" class="inputButtonBorder XXSmall" runat="server" />
        <input type="button" id="btnCopy" name="btnCopy" value='Save As' class="inputButtonBorder XXSmall" runat='server' />
        <input type="button" id="btnApprove" name="btnApprove" value='Approve' class="inputButtonBorder XXSmall" runat='server' />
        <input type="button" id="btnRework" name="btnRework" value='Rework' class="inputButtonBorder XXSmall" runat='server' />
        <input type="button" id='btnRemImage' name='btnRemImage' value='Remove Image' class='inputButtonBorder XXSmall' runat='server' />
        <input type="button" id='btnUpdateLogistic' name='btnUpdateLogistic' value='Update Logistic Details to all Open POs' class='inputButtonBorder XXSmall' runat='server' />
        <input type="button" id='btnQRParamSelect' name='btnQRParamSelect' value='' onclick='OnQRParamSelect()' style="display:none;" />

        <input type="hidden" id="hdQRParamText" name="hdQRParamText" value="" />
        <input type="hidden" id="hdQRParamID" name="hdQRParamID" value="" />
        <input type="hidden" id="hdReason" name="hdReason" value="" />
        <input type="hidden" id="hdUpdateRefToPO" name="hdUpdateRefToPO" value="" />
        <input type="hidden" id="hdrecEnable" name="hdrecEnable" value="<%=Val(dtHdr.Rows(0).Item("recEnable"))%>" />

        <input type="hidden" id="hdStyleColorList" name="hdStyleColorList" value="" />
        <input type="hidden" id="hdStyleSizeList" name="hdStyleSizeList" value="" runat="server" />
        <input type="hidden" id="hdHasColor" name="hdHasColor" value="" />
        <input type="hidden" id="hdHasSize" name="hdHasSize" value="" />
        <input type="hidden" id="hdSaveHologramImages" name="hdSaveHologramImages" value="" />

    </div>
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
