//*********** Form Function *********************************************************************

//----------- Initialize JavaScript -----------------------------------
var jFormID = '', jRootPath = '', AjaxObj = null;
function InitJS(FormID, objAjax, HttpRootPath) {
    jFormID = FormID;
    AjaxObj = objAjax;
    jRootPath = HttpRootPath;
}
//---------------------------------------------------------------------

//---------- Form Config ----------------------------------------------
    function ChangeDashboardView(jDashboardView)
    {
        if(AjaxObj == null) return;
        var jIsChanged = AjaxObj.ChangeDashboardView(jDashboardView).value;
        /// if(jIsChanged > 0) 
            window.location.reload();
    }			
//---------------------------------------------------------------------


// --------- Check ALL ------------------------------------------------
  	function checkAll(objCheck, Value2Set, EnabledOnly)
		{
            alert(objCheck);
		    if(objCheck==null)return;
			var I ;		
			if (objCheck.length == undefined)
				    {
				        if(!EnabledOnly || !objCheck.disabled)
					        objCheck.checked = Value2Set;
					}
			else					
				for (I=0; I < objCheck.length; I++)
				    {
				        if(!EnabledOnly || !objCheck(I).disabled)
					        objCheck(I).checked = Value2Set;
					}
		}
//---------------------------------------------------------------------

// --------- Call Forms -----------------------------------------------

function getLinkClicked(rowLoop, rowNumber) {
    var objRowLoop = GetValueObj(rowLoop);
    var objRowLoopIndex = GetValueIndexObj(rowLoop,rowNumber);
    var jLinkClicked = 0;
	    if( objRowLoop != null) {
		    if( objRowLoop.length == null) {
			    jLinkClicked = getInteger(objRowLoop.value);
			    objRowLoop.value = jLinkClicked + 1;
            }
			else {
                jLinkClicked = getInteger(objRowLoopIndex.value);
			    objRowLoopIndex.value = jLinkClicked + 1;
            }
         }
    return jLinkClicked;
}
// --------------------------------------------------------------------

function jsCallCompliance(sCustID, sVenID, sOptionID, sParam) {
    window.open(jRootPath + '/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=' + sOptionID + '&CustomerID=' + sCustID + '&VendorID=' + sVenID + '', '_blank', 'toolbar=no, status=yes, scrollbars');
}

function jsCallMoreDetails(sContextType, sContextID, sOptionID, iMode, sContextStr, sParam){
    window.open(jRootPath + '/UDPs/UDPEntry.aspx?OptionID=' + sOptionID + '&ContextID=' + sContextID + '&ContextType=' + sContextType + '&ContextString=' + sContextStr + '&Mode=' + iMode + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars, width=700, height=450');
}

function jsCallComments(sContextType, sContextID, sOptionID, iMode, sContextStr, sParam){
    window.open(jRootPath + '/Comment/CommentNav.aspx?OptionID=' + sOptionID + '&ContextID=' + sContextID + '&ContextType=' + sContextType + '&ContextString=' + sContextStr + '&Mode=' + iMode + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars, width=700, height=450');
}

function jsCallMandEnclosures(sContextType, sContextID, sOptionID, iMode, sContextStr, iMandatory, sParam){
    window.open(jRootPath + '/Enclosures/MandatoryEnclNav.aspx?OptionID=' + sOptionID + '&ContextID=' + sContextID + '&ContextType=' + sContextType + '&ContextString=' + sContextStr + '&Mode=' + iMode + '&IsMandatory=' + iMandatory + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars, width=700, height=450');
}

function jsCallEnclosures(sContextType, sContextID, sOptionID, iMode, sContextStr, sParam){
    window.open(jRootPath + '/Enclosures/EnclNav.aspx?OptionID=' + sOptionID + '&ContextID=' + sContextID + '&ContextType=' + sContextType + '&ContextString=' + sContextStr + '&Mode=' + iMode + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars, width=700, height=450');
}

function jsCallHistory(AssoType, sAssoID, sOptionID, sType, sParam){
    window.open(jRootPath + '/Helps/ColorHistory.aspx?OptionID=' + sOptionID + '&AssoID=' + sAssoID + '&AssoType=' + AssoType + '&Type=' + sType + '', '_blank', 'toolbar=no, status=yes, scrollbars, width=700, height=450');
}
//***********************************************************************************************


//************ Collapse And Expand Tree *********************************************************
function OpenTree(jTreeID) {
    var jShow, objHd, objEx, jHiddenCount = 0;
    objHd = eval('document.all.exHdr' + jTreeID + '');
    if (objHd == null) return;
    SetDisplayStyle(objHd, true);

    objEx = eval('document.all.ex' + jTreeID + '');
    jShow = GetDisplayStyle(objEx);
    if (AjaxObj != null)
        jHiddenCount = AjaxObj.SaveFormConfig(jFormID, jTreeID, (jShow ? 2 : 1)).value;
    if (jHiddenCount == null) return 0;
    document.all.ancRestoreFormContent.style.visibility = ((jHiddenCount > 0) ? '' : 'hidden');
    return jHiddenCount;
}

function CloseTree(jTreeID) {
    var objHd;
    objHd = eval('document.all.exHdr' + jTreeID + '');
    if (objHd == null) return;

    SetDisplayStyle(objHd, false);
    if (AjaxObj != null)
        AjaxObj.SaveFormConfig(jFormID, jTreeID, 0);
    document.all.ancRestoreFormContent.style.visibility = '';
}

function ShowTree(jTreeID, jReverse) {
    var objEx, objImg, objMM, objImg2, objAddOn;
    objEx = eval('document.all.ex' + jTreeID + '');
    if (objEx == null) return;

    var jShow = GetDisplayStyle(objEx);
    SetDisplayStyle(objEx, !jShow);
    if (jReverse) {
        var objExNot = eval('document.all.ex' + jTreeID + 'Not');
        SetDisplayStyle(objExNot, jShow);
    }

    objImg = eval('document.all.exImg' + jTreeID + '');
    if (objImg != null) {
        objImg.src = jRootPath + '/sysImages/' + (jShow ? 'plus.gif' : 'minus.gif');
        objImg.title = (jShow ? 'Expand' : 'Collapse');
    }

    objMM = eval('document.all.exMM' + jTreeID + '');
    if (objMM != null) {
        objMM.innerHTML = (jShow ? '&#9633;' : '_');
        objMM.style.fontFamily = 'Arial';//(jShow ? 'Wingdings' : 'Arial');
        objMM.title = (jShow ? 'Maximize' : 'Minimize');
    }

    objImg2 = eval('document.all.exImgMM' + jTreeID + '');
    if (objImg2 != null) {
        objImg2.src = jRootPath + '/sysImages/' + (jShow ? 'maximize.gif' : 'minimize.gif');
        objImg2.title = (jShow ? 'Maximize' : 'Minimize');
    }

    if (AjaxObj != null && AjaxObj.SaveFormConfig != null)
        AjaxObj.SaveFormConfig(jFormID, jTreeID, (jShow ? 1 : 2));
}

function SetVisibilityStyle(obj, Show) {
    if (obj == null) return;
    var iDisp;
    if (obj.length == null) {
        obj.style.visibility = (Show ? '' : 'hidden');
    }
    else {
        for (iDisp = 0; iDisp < obj.length; iDisp++) {
            obj[iDisp].style.visibility = (Show ? '' : 'hidden');
        }

    }
}

function SetDisplayStyle(obj, Show) {
    if (obj == null) return;
    var iDisp;
    if (obj.length == null) {
        obj.style.display = (Show ? '' : 'none');
    }
    else {
        for (iDisp = 0; iDisp < obj.length; iDisp++) {
            obj[iDisp].style.display = (Show ? '' : 'none');
        }

    }
}
function GetDisplayStyle(obj) // True - if Expanded; False - if Collapsed
{
    if (obj == null) return true;
    if (obj.length != null) obj = obj[0];
    return (obj.style.display == '');
}

function SetRadioValue(rdVal, hdObj)
        {
            hdObj.value = rdVal;
        }

    function SetRadioLabel(rdObj, hdObj)
        {
            rdObj.checked = true;
            if(hdObj != null) hdObj.value = rdObj.value;
        }

    function SetRadioLabelX(strRD, strHD, iIndex)
        {
            var rdObj = GetValueObj(strRD);
            var hdObj = GetValueObj(strHD);
            rdObj[iIndex].checked = true;
            if(hdObj != null) hdObj.value = rdObj[iIndex].value;
           
        }

    function SetRadioValue(rdObj, hdObj, jIdx)
        {
            if(rdObj != null) rdObj.checked = true;
	        if(hdObj != null) {
	                if(hdObj.length != null) hdObj[jIdx].value = rdObj.value;
	                    else hdObj.value = rdObj.value;
	            }
        }

    function SetRadioValueEx(rdObj, hdObj, jIdx)
        {
            if(rdObj == null) return;
            if(rdObj.length != null) rdObj = rdObj[jIdx];
            SetRadioValue(rdObj, hdObj);
        }

//***********************************************************************************************

//********** Working with Objects ***************************************************************
function ConfirmMessage(jOpt){
    if(IsBlank(jOpt)) return false;
    return confirm(jOpt);
}

function ClickServerSideButton(sObj) {
    var oObj = document.getElementById(sObj);
    if (oObj != null) oObj.click();
}

function GetParentObj(strObj, jIdx) {
    var objField, arrStr, jIndex;
    if (jIdx > -1) {
        objField = eval('parent.window.opener.document.all.' + strObj + '');
        if (objField == null || objField[jIdx] == null) return;
        return objField[jIdx];
    }
    else {
       arrStr = strObj.split('[');  
       if(arrStr.length > 1 ) { 
       objField = eval('parent.window.opener.document.all.'+ arrStr[0] +'');
       jIndex = arrStr[1].split(']')[0]; 
       return objField[jIndex]; } 
       else { objField = parent.window.opener.document.getElementById(strObj);
        return objField; }
    }
}

// -----------Get Object -------------------------------------
function GetValueObj(sObj) {
    if (IsBlank(sObj)) return null;
    var oObj = eval('document.all.' + sObj + ''); //document.getElementById(sObj);
    return oObj;
}

function GetValueIndexObj(sObj, jIdx) {
    var oObj = GetValueObj(sObj);
    if (oObj != null && oObj.length != null && oObj[jIdx] != null) oObj = oObj[jIdx];
    return oObj;
}
// -----------------------------------------------------------

// ----------- Get Value -------------------------------------
function GetValue(sObj, jIdx) {
    var oObj = GetValueIndexObj(sObj, jIdx);
    if (oObj == null) return '';
    return oObj.value;
}

function GetValueCheckbox(sObj, jIdx) {
    var oObj = GetValueIndexObj(sObj, jIdx);
    if (oObj == null) return false;
    return oObj.checked;
}
// -----------------------------------------------------------

// ----------- Set Value -------------------------------------
function SetValueIndex(sObj, jIdx, sVal) {
    var oObj = GetValueIndexObj(sObj, jIdx);
    if (oObj == null) return;
    oObj.value = sVal;
}

function SetValue(sObj, sVal) {
    var oObj = GetValueObj(sObj);
    if (oObj == null) return;
    oObj.value = sVal;
}

function SetValueCheckbox(sObj, jIdx, sChecked) {
    var oObj = GetValueIndexObj(sObj, jIdx);
    if (oObj == null) return;
    oObj.checked = sChecked;
}

// -----------------------------------------------------------
//************************************************************************************************

//************************************************************************************************
function getNumeric(textValue) {
    var numValue;
    if(textValue == null) return 0;
    var str = textValue.toString();
    while(str.substring(0,1) == '0') str = str.substring(1);
    numValue = parseFloat(str);
    if (isNaN(numValue)) numValue = 0;
    return numValue;
}

function getInteger(textValue) {
    var numValue;
    if(textValue == null) return 0;
    var str = textValue.toString();
    while(str.substring(0,1) == '0') str = str.substring(1);
    numValue = parseInt(str);
    if (isNaN(numValue)) numValue = 0;
    return numValue;
}
//************************************************************************************************

////*********** Date Time Functions ***************************************************************
//var mth = new Array(' ', 'January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December');

//// -------- Get Date -----------------------------------------
//function getCMonthFull(intMonth) {
//    return mth[intMonth]
//}

//function getCMonth(intMonth) {
//    return getCMonthFull(intMonth).substring(0, 3);
//}


function GetSystemDate() {
    var SysDate = new Date();
    return ConvertDate2String(SysDate);
}

//function GetSystemTime() {
//    var SysDate = new Date();
//    return SysDate.getHours() + ':' + ((SysDate.getMinutes() < 10) ? '0' : '') + SysDate.getMinutes();
//}
//// -----------------------------------------------------------

//// -----------Check Date--------------------------------------
	function checkDateV2( obj, format, response, sHD, iHDIdx)
		{
            checkDateV1( obj, format, response);
            var oHD = GetValueObj(sHD);
            if(obj != null && oHD != null) {
                if(oHD[iHDIdx] != null) oHD = oHD[iHDIdx];
                oHD.value = obj.value;
            }
        }
	function checkDateV1( obj, format, response)
		{
			var datesring, mSep;
			var anarray;
			var mDate, mMonth, mYear, somedate;
			var nDate, nMonth, nYear, somedate;

			if (obj.readOnly) return;
			datestring = obj.value;

			if ( datestring.indexOf("/") > 0 ) mSep = "/";
				else if ( datestring.indexOf("-") > 0 ) mSep = "-";
					else if ( datestring.indexOf(".") > 0 ) mSep = ".";
						else {  
								datecheckResponseV1( obj, format, response, 1 );
								return;
							}
									
			anarray = datestring.split(mSep);
			if ( (anarray.length  < 3 && format < 3) || (anarray.length < 2) )
				{
					datecheckResponseV1( obj, format, response, 1 );
					return;
				}

			switch (format) {
				case 5:				// mm/dd
							mMonth = anarray[0];
							mDate = anarray[1];
							mYear = "2003";
							break;
				case 4:				// dd/mm
							mDate = anarray[0];
							mMonth = anarray[1];
							mYear = "2003";
							break;
				case 3:				// mm/yyyy
							mDate = "01";
							mMonth = anarray[0];
							mYear = anarray[1];
							break;
				case 2:				// mm/dd/yyyy
							mMonth = anarray[0];
							mDate = anarray[1];
							mYear = anarray[2];
							break;
				default:			// dd/mm/yyyy
							mDate = anarray[0];
							mMonth = anarray[1];
							mYear = anarray[2];
				}
			nDate = Math.max(1,Math.min(31,mDate));
			nMonth = Math.max(1,Math.min(12,mMonth));
			nYear  = Math.max(1,Math.min(2999,mYear));
			somedate = new Date( nYear, nMonth-1, nDate);
			if( (mDate != nDate) || (mMonth != nMonth) || (mYear != nYear) || (mDate != somedate.getDate() ) || ( mMonth != somedate.getMonth()+1 ) || ( mYear != somedate.getFullYear()) )
					datecheckResponseV1( obj, format, response, 1 );
				else datecheckResponseV1( obj, format, response, 0 );
	}

    function datecheckResponseV1( textFld, format, response, error  )
	{
		if (error == 1) {
					switch (response) {
					case 3:	
							{
							alert("Invalid Date entered");
							textFld.focus;
							break;
							}
					case 2:	
							{
							textFld.style.color = "Red";
							break;
							}
					case 1:
							{
							textFld.value = GetSystemDateV1(format);
							break;
							}
					default:
							{
							textFld.value = "";
							}
					}  // select
			}
		else {
				if (response==2)textFld.style.color = "Black";
			}
	}

     		
	function GetSystemDateV1(format)
		{
			var SysDate = new Date();
			var strDate;

			Sep = "/";
			switch (format) {
				case 6:				// yyyy
						strDate = SysDate.getFullYear();
						break;
				case 5:				// mm/dd
						strDate = (SysDate.getMonth()+1) + Sep + SysDate.getDate();
						break;
				case 4:				// dd/mm
						strDate = SysDate.getDate() + Sep + (SysDate.getMonth()+1);
						break;
				case 3:				// mm/yyyy
						strDate = (SysDate.getMonth()+1) + Sep + SysDate.getFullYear();
						break;
				case 2:				// mm/dd/yyyy
						strDate = (SysDate.getMonth()+1) + Sep + SysDate.getDate() + Sep + SysDate.getFullYear();
						break;
				default:			// dd/mm/yyyy
						strDate = SysDate.getDate() + Sep + (SysDate.getMonth()+1) + Sep + SysDate.getFullYear();
				}
			return strDate;
		}
	function ShowCalendar(jSelectionType, jDateObjName,strHttpPath, iDtFormat)
		{
			if(iDtFormat==null) iDtFormat=0;
			window.open(strHttpPath + "CalenderHelp.aspx?SelectionType=" + jSelectionType +"&DateObject="+jDateObjName+"&DtFormat="+iDtFormat,"_blank","Toolbar=no, scrollbars=no, width=410, height=250");
		}

//function checkDateEx(obj, response, Sep) {
//    var datesring, mSep;
//    var anarray;
//    var mDate, mMonth, mYear, somedate;
//    var nDate, nMonth, nYear, somedate;

//    if (obj.readOnly) return;
//    datestring = obj.value;

//    if (datestring.indexOf("/") > 0) mSep = "/";
//    else if (datestring.indexOf("-") > 0) mSep = "-";
//    else if (datestring.indexOf(".") > 0) mSep = ".";
//    else {
//        datecheckResponse(obj, response, 1);
//        return;
//    }
//    obj.value = strTrans(obj.value, mSep, Sep);
//    anarray = datestring.split(mSep);
//    if (anarray.length < 3) {
//        datecheckResponse(obj, response, 1);
//        return;
//    }

//    mDate = anarray[0];
//    mMonth = getMonth(anarray[1]);
//    mYear = anarray[2];
//        
//    nDate = Math.max(1, Math.min(31, mDate));
//    nMonth = Math.max(1, Math.min(12, mMonth));
//    nYear = Math.max(1, Math.min(2999, mYear));
//    somedate = new Date(nYear, nMonth - 1, nDate);
//    if ((mDate != nDate) || (mMonth != nMonth) || (mYear != nYear) || (mDate != somedate.getDate()) || (mMonth != somedate.getMonth() + 1) || (mYear != somedate.getFullYear()))
//        datecheckResponse(obj, response, 1);
//    else datecheckResponse(obj, response, 0);
//}

function checkDate(obj, response) {
    var datesring, mSep;
    var anarray;
    var mDate, mMonth, mYear, somedate;
    var nDate, nMonth, nYear, somedate;

    if (obj.readOnly) return;
    datestring = obj.value;

    if (datestring.indexOf("/") > 0) mSep = "/";
    else if (datestring.indexOf("-") > 0) mSep = "-";
    else if (datestring.indexOf(".") > 0) mSep = ".";
    else {
        datecheckResponse(obj, response, 1);
        return;
    }

    anarray = datestring.split(mSep);
    if (anarray.length < 3) {
        datecheckResponse(obj, response, 1);
        return;
    }

    mDate = anarray[0];
    mMonth = getMonth(anarray[1]);
    mYear = anarray[2];
    
    nDate = Math.max(1, Math.min(31, mDate));
    nMonth = Math.max(1, Math.min(12, mMonth));
    nYear = Math.max(1, Math.min(2999, mYear));
    somedate = new Date(nYear, nMonth - 1, nDate);
    if ((mDate != nDate) || (mMonth != nMonth) || (mYear != nYear) || (mDate != somedate.getDate()) || (mMonth != somedate.getMonth() + 1) || (mYear != somedate.getFullYear()))
        datecheckResponse(obj, response, 1);
    else datecheckResponse(obj,  response, 0);
}

function datecheckResponse(textFld, response, error) {
    if (error == 1) {
        switch (response) {
            case 3:
                {
                    alert("Invalid Date entered");
                    textFld.focus;
                    break;
                }
            case 2:
                {
                    textFld.style.color = "Red";
                    break;
                }
            case 1:
                {
                    textFld.value = GetSystemDate();
                    break;
                }
            default:
                {
                    textFld.value = "";
                }
        }  // select
    }
    else {
        if (response == 2) textFld.style.color = "Black";
    }
}


function FillCombo(xObj, xArray, xhd, xAddText) {
    var i;
    if (xObj == null) return;


    for (i = xObj.options.length; i >= 0; i--)
        xObj.options[i] = null;

    for (i = 0; i < xArray.length; i++) {
        xObj.options[i] = new Option(xArray[i].ds);
        xObj.options[i].value = xArray[i].id;
    }
	if(xAddText!=null) {
       xObj.options[xObj.options.length] = new Option('Other');       
    }
    if(xhd != null) {
        if(IsBlank(xhd.value) && xAddText!=null && getInteger(xAddText.value) > 0 ) {
                xObj.options[xObj.options.length-1].selected = true;
        }
        else {            
                if(IsBlank(xhd.value)) xhd.value = xArray[0].id;
                xObj.value = allTrim(xhd.value);
        }
    }
}

    function FillComboString(xobj, jValue, xhd)
    {
        if(xobj == null || xobj == undefined) return;
        var i=0, j=0, temp='', temp1='';

        for (i = xobj.options.length; i >= 0; i--) 
            xobj.options[i] = null; 

        temp = jValue.split('|');
        for (i=0;i<temp.length;i++)
            {
                temp1= temp[i].split('~')
                if(IsBlank(temp1[0])) continue;
                xobj.options[j] = new Option(temp1[0]);	
                xobj.options[j].value = allTrim(temp1[1]);
                xobj.selected = true;
                j++;
            }
		if(xhd != null) xobj.value = allTrim(xhd);
        if(xobj.length > 0 && xobj.selectedIndex < 0)
            xobj.selectedIndex = 0;
    }
// -----------------------------------------------------------

// ---------- Canvert Dates-----------------------------------
function StringToDate(datestring, format)
	{
		return StringToDateV5(datestring, format);
	}

// ----------- Compare Dates ---------------------------------
function compareDate(dt1,dt2,format)
	{
		return compareDateV5(dt1,dt2,format);
	}
// -----------------------------------------------------------

//************ Compare Functions *****************************************************************
// ------------Compare Values --------------------------------
 function compareValues(sTxt1, sTxt2) { 
    var oTxt1, oTxt2; 
    oTxt1 = GetValueObj(sTxt1); 
    oTxt2 = GetValueObj(sTxt2); 
    if(oTxt1 == null || IsBlank(oTxt1.value) || oTxt2 == null) return;
    oTxt2.style.borderColor = (IsBlank(oTxt2.value) || allTrim(oTxt2.value) != allTrim(oTxt1.value)) ? 'red' : 'silver'; 
 } 
 // -----------------------------------------------------------

 // ----------- Compare Numeric Values ------------------------
 function compareNumValues(sTxt1, sTxt2) { 
    var oTxt1, oTxt2; 
    oTxt1 = GetValueObj(sTxt1); 
    oTxt2 = GetValueObj(sTxt2);
    if(oTxt2 != null) oTxt2.value = getNumeric(oTxt2.value);
    if(oTxt1 == null || getNumeric(oTxt1.value) == 0 || oTxt2 == null) return;
    oTxt2.style.borderColor = (getNumeric(oTxt2.value) == 0 || getNumeric(oTxt2.value) != getNumeric(oTxt1.value)) ? 'red' : 'silver'; 
 } 
 // -----------------------------------------------------------
 
 // ----------- Compute %age ----------------------------------
 function computePage(sTxt1, sTxt2, sPage2) { 
    var oTxt2, oPage2, iVal1 = 0, iVal2 = 0, iPage = 0; 
    iVal1 = GetValue(sTxt1); 
    oTxt2 = GetValueObj(sTxt2); 
    oPage2 = GetValueObj(sPage2); 

    if(oTxt2 != null) {
        iVal2 = getNumeric(oTxt2.value);
        oTxt2.value = iVal2;
    }

    if(iVal1 > 0 && iVal2 > 0) iPage = (iVal2 * 100) / iVal1;
    iPage = Math.round(iPage*100) / 100;

    SetValue(sPage2, iPage);
 } 
 // -----------------------------------------------------------
//=================================================================================
//***********************************************************************************************


//***********************************************************************************************
//--------- Validate Blank value -----------------------------
function IsBlank(str) {
    var str;
    var regexp = / /g;
    str = str.replace(regexp, "");
    if (str != "") return false;
    else return true;
}
function SetComboValueByStr(StrCboVal, StrHDObj, jIdx) {
    var hdObj, cboVal;
    cboVal = GetValue(StrCboVal,jIdx);
    hdObj = GetValueObj(StrHDObj);
    if (hdObj == null) return;
    if (hdObj.length != null && hdObj[jIdx] != null) hdObj = hdObj[jIdx];
    hdObj.value = cboVal;
}

function SetComboValueX(cboVal, hdObj)
{
	if(hdObj != null) hdObj.value = cboVal;   
}


function SetComboValueXIndex(cboVal, hdObj, jIdx)
	{  
		if(hdObj == null) return;
		        
		if(hdObj.length != null) 
		    {
		        hdObj[jIdx].value = cboVal;
		    }
		    else hdObj.value = cboVal;            
   }

function SetComboValue(cboVal, hdObj)
{
	if(hdObj != null) hdObj.value = cboVal;

}

function SetComboValue(cboVal, hdObj, jIdx)
	{  
		if(hdObj == null) return;
		        
		if(hdObj.length != null) 
		    {
		        hdObj[jIdx].value = cboVal;
		    }
		    else hdObj.value = cboVal;            
   }

//function checkBlank(obj) {

//    if (IsBlank(obj.value))
//        obj.style.backgroundColor = "lightyellow";
//    else
//        obj.style.backgroundColor = "white";
//}

//function checkBlank(obj, dfault) {
//    if (IsBlank(obj.value))
//        obj.value = dfault;
//}
//------------------------------------------------------------

//--------- Trim Value ---------------------------------------
function allTrim(strVal) {
    return lTrim(rTrim(strVal));
}

function lTrim(strVal) {
    var i;
    for (i = 0; i < strVal.length && strVal.substr(i, 1) == ' '; i++);
    strVal = strVal.substr(i);
    return strVal;
}

function rTrim(strVal) {
    var i;
    for (i = strVal.length - 1; i >= 0 && strVal.substr(i, 1) == ' '; i--);
    if (i < 0) strVal = '';
    else strVal = strVal.substr(0, i + 1);
    return strVal;
}

function CheckTextAreaLength(txtArea, jLen) {
    var RemLen;
    Remlen = txtArea.value;
    if (Remlen.length > jLen) {
        alert("It contains " + Remlen.length + " characters.\n\nMaximum " + jLen + " characters are allowed!");
        txtArea.focus();
        return false;
    }
    return true;
}

 function SetCheckBoxValue(chkObj)
        {
            var obj = GetValueObj(chkObj);
            obj.checked = !obj.checked;
        }
function SetCheckBoxValue(chkObj, hdObj, jIdx, jCalledFrom)
	{
		var jVal=0;
		if(hdObj == null) return;
		if(jCalledFrom) chkObj.checked = !chkObj.checked;
		jVal = (chkObj.checked ? 1 : 0);
		if(hdObj.length != null) hdObj[jIdx].value = jVal;
		    else hdObj.value = jVal;
	}


 function SetRadioValue(rdVal, hdObj)
        {
            hdObj.value = rdVal;
        }

    function SetRadioValue(rdObj, hdObj, jIdx)
    {
        if(rdObj != null) rdObj.checked = true;
	    if(hdObj != null) {
	            if(hdObj.length != null) hdObj[jIdx].value = rdObj.value;
	                else hdObj.value = rdObj.value;
	        }
    }


    function SetCheckBox(chkObj, jIdx)
        {
            if(chkObj == null) return;
            if(chkObj.length == null)  chkObj.checked = !chkObj.checked;
            else chkObj[jIdx].checked = !chkObj[jIdx].checked;
        }

        function SetComboValueNText(cboObj, hdValObj, hdTextObj, jIdx)
		    {
		        if(cboObj == null && hdValObj == null) return;
		        
		        if(hdValObj.length != null) {
		                hdValObj[jIdx].value = cboObj.value;
		                if(hdTextObj != null && hdTextObj[jIdx] != null)
		                    hdTextObj[jIdx].value = cboObj.children(cboObj.selectedIndex).text;
		            }
		            else {
		                hdValObj.value = cboObj.value;
		                if(hdTextObj != null)
		                    hdTextObj.value = cboObj.children(cboObj.selectedIndex).text;
		                }
		    }

function checkWebURL(obj,format) 
	{
		var s, emailRegEx, IsOkay = false;
		if(obj == null) return;
		if(obj.type != 'text' && obj.type != 'textarea') return;
		if(format==1 && IsBlank(obj.value) ) return;

	    emailRegEx = /^(((ht|f){1}(tp:[/][/]){1})|((www.){1}))[-a-zA-Z0-9@:%_\+.~#?&/=]+$/;
	    // emailRegEx = /"^[A-Za-z]+://[A-Za-z0-9-_]+\\.[A-Za-z0-9-_%&\?\/.=]+$/;
	    s = obj.value;
        IsOkay = s.match(emailRegEx);
        
		switch (format) {
		        case 3:                 // Mandatory - Show Message
		                if(IsOkay) return;
		                alert("Invalid Web Address");
			            object.focus();
		        case 1:                 // Optional - Show Warning
			            obj.style.color = ( IsOkay ? '' : 'red' );
		    }
       return;
	}

    function checkEmail(obj,format) 
	{
		var s, emailRegEx, IsOkay = false;
		if(obj == null) return;
		if(obj.type != 'text' && obj.type != 'textarea') return;
		if(format==1 && IsBlank(obj.value) ) return;

	    // emailRegEx = /^([a-zA-Z0-9_\.\-])+\@(([a-zA-Z0-9\-])+\.)+([a-zA-Z0-9]{2,4})+$/;
	    emailRegEx = /^([a-zA-Z0-9_\.\-\+])+\@(([a-zA-Z0-9\-])+\.)+([a-zA-Z0-9]{2,4})+$/;

	    s = obj.value;
        IsOkay = s.match(emailRegEx);
        
		switch (format) {
		        case 3:                 // Mandatory - Show Message
		                if(IsOkay) return;
		                alert("Invalid Email Address");
			            object.focus();
		        case 1:                 // Optional - Show Warning
			            obj.style.color = ( IsOkay ? '' : 'red' );
		    }
       return;
	}

    function checkPhone(obj,format) 
	{
		if(obj == null) return;
	    return;
	}

    function checkInteger( textFld, response )
	{
		if (textFld.readOnly) return;
		if (textFld.value != getInteger(textFld.value) )
			{
				switch (response) {
					case 2:	
							alert("Invalid number entered");
							break;
					case 1:
							textFld.style.fontStyle.fontColor = "Red";
							break;
					default:
							if(getNumeric(textFld.value) > 0) alert("decimals not permitted");
							textFld.value = 0;
					}  // select
			}
		else 
			{
				if (response==1) textFld.style.fontStyle.fontColor = "Black";
			}
	}
    
function checkSmallMoney( textFld, response )
	{
		if (textFld.readOnly) return;
        if (response == 3 && getNumeric(textFld.value) < 1) { textFld.value = 1; }
		if (textFld.value == "" || isNaN(textFld.value) || getNumeric(textFld.value) > 200000)
			{
				switch (response) {
					case 2:	
							alert("Invalid number entered");
							break;
					case 1:
							textFld.style.fontStyle.fontColor = "Red";
							break;
                    case 3:
							if(getNumeric(textFld.value) < 1) 
							textFld.value = 1;
                            break;
					default:
							if(getNumeric(textFld.value) > 200000) alert("Maximum of 200,000 is permitted");
							textFld.value = 0;
					}  // select
			}
		else {
				if (response==1) textFld.style.fontStyle.fontColor = "Black";
			}
	}

function checkNumeric( textFld, response )
	{
    
		checkSmallMoney( textFld, response );
	}
	
function checkMoney( textFld, response )
	{
		if (textFld.readOnly) return;
		textFld.value=getNumeric(textFld.value) 
		if (textFld.value == "" || isNaN(textFld.value) )
			{
				switch (response) {
					case 2:	
							alert("Invalid number entered");
							break;
					case 1:
							textFld.style.fontStyle.fontColor = "Red";
							break;
					default:
							textFld.value = 0;
					}  // select
			}
		else {
				if (response==1) textFld.style.fontStyle.fontColor = "Black";
			}
	}

     function SetDatePickerValue(dateObj, hdObj, jIdx, jCalledFrom)
		    {
		        var jVal=0;
                if(dateObj != null) return;

                var dateObject = GetValueObj(dateObj);

                var hdObject = GetValueObj(hdObj);
                
                jVal = dateObject.value;

		        if(hdObj.length != null) hdObj[jIdx].value = jVal;
		            else hdObj.value = jVal;

		    }


function CalcArrayTotal(obj)
        {
            var i, jTotal=0;
            if(obj == null) return 0;
            if(obj.length == null)
                    jTotal = getNumeric(obj.value);
                else
                    {
                        for(i=0;i<obj.length;i++)
                            jTotal += getNumeric(obj[i].value);
                    }
             return jTotal;
        }
//------------------------------------------------------------

////--------- Replace Value ------------------------------------
//function strTrans(strFull, searchFor, replaceWith) {
//    var srchexp = new RegExp(searchFor, "g")
//    return strFull.replace(srchexp, replaceWith)
//}
////------------------------------------------------------------

////--------- Round Value --------------------------------------
//function roundfloat(dblValue, intDecimal) {
//    var divideBy;
//    divideBy = 1;
//    var RVal;
//    RVal = dblValue;
//    var i;
//    for (i = 0; i < intDecimal; i++) {
//        RVal = RVal * 10
//        divideBy = divideBy * 10;
//    }
//    RVal = getInteger(RVal);
//    return RVal / divideBy;
//}
////------------------------------------------------------------

////-------- Make Value To Upper -------------------------------
//function MakeMeCaps(obj) {
//    if (obj.readOnly == false)
//        obj.value = obj.value.toUpperCase();
//}
////------------------------------------------------------------

////-------- Make Value To Upper -------------------------------
//function MakeMeTitle(obj) {
//    if (obj.readOnly || obj.disabled) return;
//    var strTitle = '', strVal = allTrim(obj.value);
//    var i, ch, wordStart = true;
//    for (i = 0; i < strVal.length; i++) {
//        ch = strVal.substr(i, 1);
//        if (wordStart) {
//            if (ch >= 'a' && ch <= 'z') ch = ch.toUpperCase();
//            wordStart = false;
//        }
//        else {
//            if (ch >= 'A' && ch <= 'Z') ch = ch.toLowerCase();
//        }
//        strTitle = strTitle + ch;
//        if (ch == ' ' || ch == '.' || ch == '-' || ch == '\t' || ch == '\n')
//            wordStart = true;
//    }
//    obj.value = strTitle;
//}
////------------------------------------------------------------

function OpenHelpJS(HelpID, TextID, TextDS, jIdx, SearchOn)
    {
	    var objID = eval('document.all.'+TextID);
	    if(objID != null && objID.length != null) {
	            TextID += '['+jIdx+']';
	            TextDS += '['+jIdx+']';
	        }
	    window.open(jRootPath+"/helps/helpform.aspx?HelpNo="+ HelpID +"&IdField="+TextID+"&TextField="+TextDS+"&TextAlso=T&SearchOn="+SearchOn+"","_blank","toolbars=no, scrollbars, status=yes, width=450, height=360");
    }




//---------------Stop Enter Key Event ------------------------------

    function stopRKey(evt) {
        var evt = (evt) ? evt : ((event) ? event : null);
        var node = (evt.target) ? evt.target : ((evt.srcElement) ? evt.srcElement : null);
        if ((evt.keyCode == 13) && (node.type == "text")) { if (node.onblur != null) node.onblur(); return false; }
    }

  document.onkeypress = stopRKey;

//--------------------------------------------------------------------
