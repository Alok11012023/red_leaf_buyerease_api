<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POTnAWizard" CodeFile="POTnAWizard.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOTnAWizard" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div id = "dvScript" runat = "server">
	<script type="text/javascript" language="javascript">
		
	//===================Check Actual ALL========================//
 	   function OnChkUpdateAll()
		    {
                var chkRow, IsChecked;
                IsChecked = GetValueCheckbox("chkAll");
                chkRow = GetValueObj("chkUpdate");

                if(chkRow == null) return;
                
                if(chkRow.length == null)
                    {
                        if(!chkRow.disabled)
                        { chkRow.checked = IsChecked; OnChkUpdate(0); }
                    }
                else {
	                    for(i=0;i<chkRow.length;i++)
	                        {
                                if(!chkRow[i].disabled)
                                { chkRow[i].checked = IsChecked; OnChkUpdate(i); }
	                        }
                    }
		    }
	//===========================================================//
    /* 
        jType => 
             0 - Target Date; 1 Start Target Date; 
            10 - Actual Date; 11 - Start Actual Date; 
            16 - Plan Date
            20 - Revision Checkbox; 21 - Revision Remarks
            26 - Sub Team Member (Inspector)
            30 - Remarks
    */
	//==== Set Date on Hdr Date Change ===========================//
	function SetHdrDate(sDtHdr, sDtRow, jType) {    
        var dtHdr, hdHdr2, hdDtRow, i;

        dtHdr = GetValueObj("txt"+sDtHdr);
        hdHdr2 = GetValueObj("hd"+sDtHdr+"2");
        hdDtRow = GetValueObj("hd"+sDtRow);
        if(dtHdr == null || hdDtRow == null) return;

        if(jType < 20) ValidatingDateField(dtHdr, 0, "hd"+sDtHdr, 0 , 0); 
                
        if(jType != 20) {
            if(IsBlank(dtHdr.value)) return;
            if(hdHdr2 != null && allTrim(dtHdr.value) == allTrim(hdHdr2.value)) return;
            if(hdHdr2 != null) hdHdr2.value = dtHdr.value;
        }

	    if(hdDtRow.length == null) 
                SetRowDate(0, sDtRow, sDtHdr, jType);
	        else 
	            {
	                for(i=0;i<hdDtRow.length;i++)
                    { SetRowDate(i, sDtRow, sDtHdr, jType); }
	            }
	}
	function SetHdrHelp(sDtRow, jType) {    
        if(IsBlank(GetValueByID("hdA" + sDtRow + "ID"))) return;
        var i, hdRow;

        hdRow = GetValueObj("chkUpdate");
        if(hdRow == null) return;

	    if(hdRow.length == null) 
            SetRowHelp(0, sDtRow, jType);
	    else {
	            for(i=0;i<hdRow.length;i++)
                { SetRowHelp(i, sDtRow, jType); }
	        }
	}
	//===========================================================//
		
	//==== Set Date on Row Checkbox ==============================//
	    function OnChkUpdate(jIdx)
	        {
	            SetRowDate(jIdx, "Estimated", "TDate", 0);
                if(GetValueIndexObj("hdStartEstimated",jIdx) != null) 
                    SetRowDate(jIdx, "StartEstimated","StartTDate", 1);

	            SetRowDate(jIdx, "RevisionAsRejected", "ARevisionAsRejected", 20);
	            SetRowDate(jIdx, "RevisionReason", "ARevisionReason", 21);

	            SetRowDate(jIdx, "PlanDt", "TPlanDt", 16);

	            SetRowDate(jIdx, "Actual","ADate", 10);	      
	            if(GetValueIndexObj("hdStartActual",jIdx) != null) 
                    SetRowDate(jIdx, "StartActual","StartADate", 11);
	            SetRowDate(jIdx, "ResubmitStartActualDt","AResubmitStartActualDt", 22);
                      
	            SetRowHelp(jIdx, "SubTeamMember", 26);
	            SetRowDate(jIdx, "ActivityRemarks", "ARemarks", 30);
            }

       function SetRowHelp(jIdx, sDtRow, jType) {
            var dtHdrID, dtHdrDs, dtRowID, dtRowDs, IsChecked;
            IsChecked = GetValueCheckbox("chkUpdate",jIdx);

	        dtHdrDs = GetObjectByID("txtA" + sDtRow + "Ds");
            dtHdrID = GetObjectByID("hdA" + sDtRow + "ID");
            if(dtHdrDs == null || dtHdrID == null) return;

	        dtRowDs = GetObjectByID("txt" + sDtRow + "Ds_" + jIdx);
            dtRowID = GetObjectByID("hd" + sDtRow + "ID_" + jIdx);
            if(dtRowDs == null || dtRowID == null) return;

            dtRowDs.disabled = !IsChecked;
            SetAttributeByID("img" + sDtRow + "ID_" + jIdx,'img','visibility', (dtRowDs.disabled ? "hidden" : ""));
	        if(IsChecked && !dtRowDs.disabled && !IsBlank(dtHdrID.value))
	            {
                    dtRowID.value = dtHdrID.value; dtRowDs.value = dtHdrDs.value; 
	            }
	    }

       function SetRowDate(jIdx, sDtRow, sDtHdr, jType)
	        {
                var hdDtRow, dtHdr, dtRow, imgRow, IsChecked;
                IsChecked = GetValueCheckbox("chkUpdate",jIdx);

	            hdDtRow = GetValueObj("hd"+sDtRow);
                dtHdr = GetValueObj("txt"+sDtHdr);
                if(hdDtRow == null || dtHdr == null) return;

                if(hdDtRow.length == null) jIdx = 0;
                if(hdDtRow[jIdx]!=null) hdDtRow = hdDtRow[jIdx];
                
                dtRow = GetValueObj("txt"+sDtRow+"_" + jIdx);
                imgRow = GetValueObj("img_txt"+sDtRow+"_" + jIdx);
                if(dtRow == null) return;
	           
                if(jType == 20) { 
                    if(!dtRow.disabled) dtRow.checked = dtHdr.checked;
                    return;
                }
                else if(jType == 22) { 
                    if(!dtRow.disabled) {
                        dtRow.checked = dtHdr.checked;
                        dtRow.style.visibility = (IsChecked ? "" : "hidden");
                    }
                    return;
                }

	            if(IsChecked && !dtRow.readOnly && !IsBlank(dtHdr.value))
	                {
                        dtRow.value = dtHdr.value; hdDtRow.value = dtRow.value;

	                    switch (jType) {
	                        case 0:
                                    checkFedDate(jIdx, 'Estimated', 'hdEndDt', 0);      // Target Date 
	                                break;
	                        case 1:
                                    checkFedDate(jIdx, 'StartEstimated', 'hdEndDt', 1);  // Start Target Date 
	                                break;
                            case 10:
                                    checkFedDate(jIdx, 'Actual', '', 10);                //  Actual Date
	                                break;
	                        case 11:
                                    checkFedDate(jIdx, 'StartActual', 'hdActual', 11);  // Start Actual Date
	                                break;
	                        default:
	                                break;
                            } //switch
	                }
                dtRow.disabled = !IsChecked || dtRow.readOnly;
                if(imgRow != null) 
                { imgRow.disabled = dtRow.disabled; imgRow.src = jRootPath + (dtRow.disabled ? '/sysImages/blank.gif' : '/images/CalendarIcon.gif'); }
	        }
    
	function checkFedDate(jIdx, sDtRow, sCompareWith, jType)
	    {        
	        var dtRow, hdRow, hdRow2, hdCompareWith, iCompare;

            hdRow = GetValueObj("hd"+sDtRow);
            hdRow2 = GetValueObj("hd"+sDtRow+'2');
            if(!IsBlank(sCompareWith)) hdCompareWith = GetValueObj(sCompareWith);
            if(hdRow == null || hdRow2 == null) return;

            if(hdRow.length == null) jIdx = 0;
            if(hdRow[jIdx] != null) hdRow = hdRow[jIdx];
            if(hdRow2[jIdx] != null) hdRow2 = hdRow2[jIdx];
            if(hdCompareWith != null && hdCompareWith[jIdx] != null) hdCompareWith = hdCompareWith[jIdx];
                  
            dtRow = GetValueObj('txt'+sDtRow+'_'+jIdx);
            if(dtRow == null) return;
            ValidatingDateField(dtRow, 0, "hd"+sDtRow, jIdx, ((jType < 10) ? 1 : 0));

            // ------ Revision Reason ---------------------------------------
            if(jType < 10)
            { PromptForRevisionReason(jIdx); }
            // --------------------------------------------------------------

            // ------ Compare With ------------------------------------------
            if(hdCompareWith != null && !IsBlank(hdCompareWith.value))
            {
                iCompare = compareDateV5(hdCompareWith.value, hdRow.value,0);
                if(iCompare < 0) 
                { dtRow.value = hdCompareWith.value; hdRow.value = dtRow.value; }
                dtRow.style.fontWeight = ( (iCompare < 0) ? 'Bold' : '');
            }
            // --------------------------------------------------------------

            // ------ Calculate Target End Date -----------------------------
            if(jType == 1 || jType == 11)
                CalculateTargetEndDate(jIdx, jType);
            // --------------------------------------------------------------

            // ------ Calculate Limit ---------------------------------------
            if(jType == 10 || jType == 11)
                CalculateDateLimit(jIdx, jType);
            // --------------------------------------------------------------
        }
    function CalculateTargetEndDate(jIdx, jType) {
        var sDt, sDtVal, sDeliveryTargetLimit, iVal;
    
        if ('23'.indexOf(<%=intActivityType%>) < 0) return;

        // --- Initialize Variables -------------------------------------------------
        sDtVal = GetValueByID("txtStartActual_" + jIdx);
        if (IsBlank(sDtVal)) 
            sDtVal = GetValueByID("txtStartEstimated_" + jIdx);
        if (IsBlank(sDtVal)) return;

        sDeliveryTargetLimit = GetValueByID("txtEstimated_" + jIdx);
        if (IsBlank(sDeliveryTargetLimit)) return;
        // ---------------------------------------------------------

        // ------  Check Target Date Against Cap -------------------
        if (compareDateV5(sDtVal, sDeliveryTargetLimit, 0) <= 0) return;
        // ---------------------------------------------------------

        // ------ Calculate Target Date ----------------------------
        iVal = getNumeric(GetValueByID("hdPOTnAActivityDays_" + jIdx));
        if (iVal < 0) iVal = 0;
        sDtVal = jsDateAdd(sDtVal, iVal, 0, 0);
        // ---------------------------------------------------------

        // ------ Set Target Date ----------------------------------
        SetValueByID("txtEstimated_" + jIdx, '', sDtVal); 
            
        hdRow = GetValueObj("hdEstimated");
        if(hdRow != null && hdRow[jIdx] != null) hdRow = hdRow[jIdx];
        if(hdRow != null) hdRow.value = sDtVal;
        
        checkFedDate(jIdx, 'Estimated', 'hdEndDt', 0);
        // ---------------------------------------------------------
    }

    function CalculateDateLimit(jIdx, jType) {
        var sObj, sDtVal, sSetValue, sCompareDt, iTnAMin, iTnAMax, iVal;
    
        if (jType!= 10 && jType != 11) return;
        iTnAMin = <%=IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))%>;
        iTnAMax = <%=IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))%>;
        if (iTnAMax < 0 && iTnAMax < 0) return;

        // --- Initialize Variables -------------------------------------------------
        sObj = ((jType == 11 ) ? "StartActual" : "Actual");
        sDtVal = GetValueByID("txt"+ sObj +"_" + jIdx);
        if (IsBlank(sDtVal)) return;
        sSetValue = "";
        // ---------------------------------------------------------

        // ------ Calculate Min Limit ------------------------------
        if(iTnAMin > -1) {
            sCompareDt = jsDateAdd("", 0-iTnAMin, 0, 0);
            if(compareDateV5(sDtVal, sCompareDt, 0) < 0){sSetValue = sCompareDt;}
        }
        // ---------------------------------------------------------

        // ------ Calculate Max Limit ------------------------------
        if(IsBlank(sSetValue) && iTnAMax > -1){
            sCompareDt = jsDateAdd("", iTnAMax, 0, 0);
            if(compareDateV5(sDtVal, sCompareDt, 0) > 0){sSetValue = sCompareDt;}
        }
        // ---------------------------------------------------------

        // ------ Set Value To Date --------------------------------
        if (!IsBlank(sSetValue)){
            SetValueByID("txt"+ sObj +"_" + jIdx, '', sSetValue);
            hdRow = GetValueObj("hd" + sObj);
            if(hdRow != null && hdRow[jIdx] != null) hdRow = hdRow[jIdx];
            if(hdRow != null) hdRow.value = sSetValue;
            SetAttributeByID("txt"+ sObj +"_" + jIdx, "", "fontWeight", "Bold");
         }
         // ---------------------------------------------------------
    }

	function PromptForRevisionReason(jIdx)
	    {   
            var IsChanged, hdRow;
            var IsChanged = IsTargetRevised(jIdx);

            hdRow = GetValueObj("txtRevisionReason_" + jIdx);
            if(hdRow != null) {
                hdRow.style.visibility = (IsChanged ? "visible" : "hidden");
            }

            hdRow = GetValueObj("txtRevisionAsRejected_" + jIdx);
            if(hdRow != null) {
                hdRow.style.visibility = (IsChanged ? "visible" : "hidden");
            }
	    }

	function IsTargetRevised(jIdx)
	    {        
            var IsChanged = false, hdRow, hdRow2;
            
            hdRow = GetValueObj("hdEstimated");
            hdRow2 = GetValueObj("hdEstimated2");
            if(hdRow != null && hdRow[jIdx] != null) hdRow = hdRow[jIdx];
            if(hdRow2 != null && hdRow2[jIdx] != null) hdRow2 = hdRow2[jIdx];

            IsChanged = (hdRow != null && hdRow2 != null && allTrim(hdRow.value) != allTrim(hdRow2.value));
            if(IsChanged) return IsChanged;

            hdRow = GetValueObj("hdStartEstimated");
            hdRow2 = GetValueObj("hdStartEstimated2");
            if(hdRow != null && hdRow[jIdx] != null) hdRow = hdRow[jIdx];
            if(hdRow2 != null && hdRow2[jIdx] != null) hdRow2 = hdRow2[jIdx];
            IsChanged = (hdRow != null && hdRow2 != null && allTrim(hdRow.value) != allTrim(hdRow2.value));

            return IsChanged;
	    }
  	//===========================================================//
		
	//================ Upload File =============================//
    function UploadFile() {
        var i, oChk, str = '';
        oChk = GetValueObj("chkUpdate");
        if (oChk == null) return;
        
        for(i = 0; i < ((oChk.length == null) ? 1 : oChk.length); i++) {
		    if (GetValueCheckbox("chkUpdate",i))
                str += (IsBlank(str) ? "" : "|") + GetValue("hdPOTnAID",i);
        }

        if(IsBlank(str)) {
	        alert('Select Item first for which the File is to be Uploaded.');
	        return;
	    }
        jsCallMasterForm( 'UPLOADFILE', str, '41', 'PO TnA', '1', '0', '<%=Trim(strOptionID)%>');    
    }
	//===========================================================//
	
	//===================Saving=================================//
	function SaveActivity()
		{
            var i, jItemDtlStr='', jFldSep='|', hdRow, IsChanged=false, IsReasonRequired=false, IsReasonSpecified=false, hdActual;
            hdActual = GetValueObj("hdActual");
            if(hdActual == null) return true;
		  
            for(i=0; i < ((hdActual.length == null) ? 1 : hdActual.length);i++)
			{
                IsChanged = IsTargetRevised(i);
                IsReasonRequired = false; IsReasonSpecified = false;
                if(IsChanged && <%=Iif(blnMaintainTargetRevisionLog,1,0)%> > 0) 
                    IsReasonRequired = GetValueCheckbox("chkUpdate",i);

                if(IsReasonRequired) 
                    IsReasonSpecified = GetValueCheckbox("txtRevisionAsRejected_"+i) || !IsBlank(GetValue("txtRevisionReason_"+i));

                if(IsReasonRequired && !IsReasonSpecified)
                {
                    alert('Please specify the reason of Target Revision');
                    hdRow = GetValueObj("txtRevisionReason_"+i);
                    if(hdRow != null) hdRow.focus();
                    return false;
                }

				jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
			        + GetValue("chkUpdate",i) + jFldSep + ((GetValueCheckbox("chkUpdate",i)) ? 1 : 0);

			    jItemDtlStr += jFldSep + GetValue("hdEstimated",i);
			    jItemDtlStr += jFldSep + GetValue("hdStartEstimated",i);
			    jItemDtlStr += jFldSep + GetValue("hdActual",i);
			    jItemDtlStr += jFldSep + GetValue("hdStartActual",i);
                jItemDtlStr += jFldSep + GetValue("hdPlanDt",i);
			    jItemDtlStr += jFldSep + GetValue("txtActivityRemarks_" + i);

			    jItemDtlStr += jFldSep + GetValue("txtSubTeamMemberDs_" + i);
			    jItemDtlStr += jFldSep + GetValue("hdSubTeamMemberID_" + i);

                
                jItemDtlStr += jFldSep + ((IsReasonSpecified) ? 1 : 0);
                jItemDtlStr += jFldSep + (GetValueCheckbox("txtRevisionAsRejected_" + i) ? 1 : 0);
			    jItemDtlStr += jFldSep + GetValue("txtRevisionReason_" + i);


                jItemDtlStr += jFldSep + GetValue("hdEstimated2",i);
				jItemDtlStr += jFldSep + GetValue("hdStartEstimated2",i);

				jItemDtlStr += jFldSep + GetValueByID("txtResubmitStartActualDt_" + i, 'nchk');

			} // for

            SetValue("hdSave",jItemDtlStr);
            SetAttributeByID('<%=btnUpdate.ClientID%>', '', 'click', '');
            return true;
		}

        function OnChkNotApplicableAll()
		    {
                if(document.Form1.chkNA == null) return;
                
                if(document.Form1.chkNA.length == null)
                        {
                            if(!document.Form1.chkNA.disabled)
                                {
                                    document.Form1.chkNA.checked = document.Form1.chkNAAll.checked;
                                }
                        }
                    else
                        {
	                        for(i=0;i<document.Form1.chkNA.length;i++)
	                            {
                                    if(!document.Form1.chkNA[i].disabled)
                                        {
                                            document.Form1.chkNA[i].checked = document.Form1.chkNAAll.checked;
	                                    }
	                            }
                        }
		    }
	//===========================================================//

	//===================Delete=================================//
 	   function OnChkRemoveAll()
		    {
                if(document.Form1.chkRem == null) return;
                
                if(document.Form1.chkRem.length == null)
                        {
                            if(!document.Form1.chkRem.disabled)
                                {
                                    document.Form1.chkRem.checked = document.Form1.chkRemAll.checked;
                                }
                        }
                    else
                        {
	                        for(i=0;i<document.Form1.chkRem.length;i++)
	                            {
                                    if(!document.Form1.chkRem[i].disabled)
                                        {
                                            document.Form1.chkRem[i].checked = document.Form1.chkRemAll.checked;
	                                    }
	                            }
                        }
		    }
    function DeleteActivites() {
        var i, chkCount=0;
        if (document.Form1.chkRem == null) return false;
        if (document.Form1.chkRem.length == null) {
			        if (document.Form1.chkRem.checked) chkCount += 1;
		        }
	        else {
			        for (i=0;i<document.Form1.chkRem.length;i++) {				
					    if (document.Form1.chkRem[i].checked) chkCount += 1;
				    }	
        }
        if(chkCount < 1) {
	        alert('Select Item first from where the Activity should be removed');
	        return false;
	    }
	            
        if(!confirm('This shall DELETE the Activity from selected SKUs.\n\nPlease confirm?')) return;
        SetAttributeByID('<%=btnDelete.ClientID%>', '', 'click', '');
    }
    function NotApplicableActivites() {
        var i, chkCount=0;
        if (document.Form1.chkNA == null) return false;
        if (document.Form1.hdARemarks2.value=='')
        {
           alert('Please Enter Remarks for Not Applicable..!');
            return false;
        }
        if (document.Form1.chkNA.length == null) {
			        if (document.Form1.chkNA.checked) chkCount += 1;
		        }
	        else {
			        for (i=0;i<document.Form1.chkNA.length;i++) {				
					    if (document.Form1.chkNA[i].checked) chkCount += 1;
				    }	
        }
        if(chkCount < 1) {
	        alert('Select Item first from where the Activity should be Not Applicable');
	        return false;
	    }
	            
        if(!confirm('This shall Not Applicable the Activity from selected SKUs.\n\nPlease confirm?')) return;
        SetAttributeByID('<%=btnNotApplicable.ClientID%>', '', 'click', '');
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
            		case 'EXDLY':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemDlyExtn.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&POSetRowID="+jRowID+"");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }	
        function MyShowCalendar(txtFld,jIdx)
		    {
	            if(txtFld == null)  return ;
	            
	            if(txtFld.length== null) 
	                        txtFld = txtFld ;
	                else txtFld = txtFld + ( (jIdx>=1) ? '['+(jIdx)+']' : '['+(0)+']');

                ShowCalendar('D',txtFld,'../Helps/');  
		    }
    //==========================================================//

	//============== Check Boxes Functionality =================//
        function LoadTnA()
		    {
		        var i, str = '', chkObj;
		        for(i=1; i<=22; i++)
		            {
                        chkObj = eval('document.Form1.chkAny' + i);
                        if(chkObj != null && !chkObj.checked) str += '1';
                            else str += '0';
		            }
		        document.Form1.hdUserPref.value = str;
                document.Form1.btnLoadTnA.click();
    	    }	
        function SetCheckBox(jIdx, CalledFrom)
            {
                var chkObj = eval('document.Form1.chkAny' + jIdx);
                if(chkObj == null) return;
                // if(chkObj.style.visibility == 'hidden') return;

                if(CalledFrom > 0) chkObj.checked = !chkObj.checked;
                
                var supObj = eval('document.all.ancAny' + jIdx);
                // if(supObj != null) supObj.style.textDecoration = ( (chkObj.checked) ? 'none' : 'line-through' );
                if(supObj != null) supObj.style.color = ( (chkObj.checked) ? '' : 'silver' );

                var spnObj = eval('document.all.spnAny' + jIdx);
                if(spnObj != null) spnObj.innerHTML = ( (chkObj.checked) ? '' : 'ANY' );
                
                SetLinkedCheckBox(jIdx, chkObj.checked, CalledFrom);
            }

        function SetLinkedCheckBox(jIdx, IsChecked, CalledFrom)
            {
                var hdObj = eval('document.Form1.hdLinked' + jIdx);
                if(hdObj == null) return;
                if(IsBlank(hdObj.value) == null) return;
                
                var i, j, arr = hdObj.value.split('|');

                 for(i=0;i<arr.length;i++)
                    {
                        j = getInteger(arr[i]);
                        var chkObj = eval('document.Form1.chkAny' + j);
                        if(chkObj != null) 
                            {
                                if(CalledFrom > 0)
                                        {
                                            // if(jIdx == 17) 
                                            if(jIdx == 17 || (jIdx == 16 && j > 2)) 
                                                    {
                                                        chkObj.checked = IsChecked;
                                                    }
                                                else 
                                                    {
                                                        if(IsChecked) chkObj.checked = IsChecked;
                                                    }
                                        }
                                    else 
                                        {
                                            if(IsChecked) chkObj.checked = IsChecked;
                                        }
                                chkObj.style.visibility = (IsChecked ? "hidden" : "");
                                SetCheckBox(j, 0);
                            }
                    }
            }
            
	    function SetFormCheckBoxes()
			{
			    <%
			        Dim intChk as integer
					For intChk = 1 To strUserPref.Length
						Response.Write("if (document.Form1.chkAny" & (intChk) & " != null) {" & vbNewLine)
						Response.Write("document.Form1.chkAny" & (intChk) & ".checked = " & Iif(Val(Mid(strUserPref,intChk,1)) = 0, "true","false") & ";" & vbNewLine)
						Response.Write("SetCheckBox(" & intChk & ", 0);" & vbNewLine)
						Response.Write("}" & vbNewLine)
					Next	
			    %>
		    }
    //==========================================================//

	//=============== Form Load ================================//
		 function ProductionLog(jPOTnARowID)
		    {
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/ProductionFeedback.aspx?OptionID=301015000&POTnARowID="+jPOTnARowID+"");
		    }

		 function Close()
		    {
			    window.close(); 
		    }
         
	    function pload()
			{
                InitJS('POTNAWIZARD', POTnAWizard, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
			    if(<%=intRefreshParent%> == 1 && window.opener.document.Form1 != null) window.opener.document.Form1.submit();
			    if(<%=intCloseMe%> == 1) Close();

			    SetFormCheckBoxes();
               
		    }
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
            <%
                If intCloseMe = 0 Then 
                    DisplayContextHeader()
                    DisplayTnADetails()
                End If
            %>
            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                <tr>
                    <td colspan='6'>
		                <asp:label id='lblErrorMsg' Runat='server' Font-Bold='False' Font-Size='XX-Small' ForeColor='Red'></asp:label>
                    </td>
                    <td align="right">
                        <input type="hidden" name="hdSave" id="hdSave" />
                        <input type="hidden" name="hdUserPref" id="hdUserPref" value='<%=strUserPref%>' />
                        <input type="hidden" name="hdPOTnARowID" id="hdPOTnARowID" value='<%=strPOTnARowID%>' />
                        <input type="hidden" name="hdActivityType" id="hdActivityType" value='' />
                        
                        <input type="button" name="btnLoadTnA" id="btnLoadTnA" value="Load TnA..." runat="server" class="InputButtonBorder XXSmall" style="visibility:hidden; width:10px" tabindex='77' />
                        <input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" class="InputButtonBorder XXSmall" style="visibility:hidden; width:10px" tabindex='77' />
                        <input type="button" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="visibility:hidden; width:10px" tabindex='77' />
                        <input type="button" name="btnNotApplicable" id="btnNotApplicable" value="NotApplicable" runat="server" class="InputButtonBorder XXSmall" style="visibility:hidden; width:10px" tabindex='78' />
                   </td>
                </tr>
	        </table> 
            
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
