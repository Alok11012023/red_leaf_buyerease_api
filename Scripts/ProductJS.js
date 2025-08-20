var _gsC1Win = '';

function Navigate2URL(jURL, jOpenMode) {

    switch (jOpenMode) {
        case 0:
            window.location = jURL;
            break;
        case 2:
            //window.openModalDialog(jURL); 
            break;
        default:        // case 1
            var obj = window.open(jURL);
            obj.focus();
            break;
    }
}
String.prototype.trim = function () {

    return this.replace(/^\s+|\s+$/g, "");
}
String.prototype.ltrim = function () {
    return this.replace(/^\s+/, "");
}
String.prototype.rtrim = function () {
    return this.replace(/\s+$/, "");
}
function strTrans(strFull, searchFor, replaceWith) {
    var srchexp = new RegExp(searchFor, "g")
    return strFull.replace(srchexp, replaceWith)
}

// ============= Detect Browser ===================================================================
var BrowserDetect = {
    init: function () {
        this.browser = this.searchString(this.dataBrowser) || "An unknown browser";
        this.version = this.searchVersion(navigator.userAgent)
			|| this.searchVersion(navigator.appVersion)
			|| "an unknown version";
        this.OS = this.searchString(this.dataOS) || "an unknown OS";
    },
    searchString: function (data) {
        for (var i = 0; i < data.length; i++) {
            var dataString = data[i].string;
            var dataProp = data[i].prop;
            this.versionSearchString = data[i].versionSearch || data[i].identity;
            if (dataString) {
                if (dataString.indexOf(data[i].subString) != -1)
                    return data[i].identity;
            }
            else if (dataProp)
                return data[i].identity;
        }
    },
    searchVersion: function (dataString) {
        var index = dataString.indexOf(this.versionSearchString);
        if (index == -1) return;
        return parseFloat(dataString.substring(index + this.versionSearchString.length + 1));
    },
    dataBrowser: [
		{
		    string: navigator.userAgent,
		    subString: "Chrome",
		    identity: "Chrome"
		},
		{ string: navigator.userAgent,
		    subString: "OmniWeb",
		    versionSearch: "OmniWeb/",
		    identity: "OmniWeb"
		},
		{
		    string: navigator.vendor,
		    subString: "Apple",
		    identity: "Safari",
		    versionSearch: "Version"
		},
		{
		    prop: window.opera,
		    identity: "Opera",
		    versionSearch: "Version"
		},
		{
		    string: navigator.vendor,
		    subString: "iCab",
		    identity: "iCab"
		},
		{
		    string: navigator.vendor,
		    subString: "KDE",
		    identity: "Konqueror"
		},
		{
		    string: navigator.userAgent,
		    subString: "Firefox",
		    identity: "Firefox"
		},
		{
		    string: navigator.vendor,
		    subString: "Camino",
		    identity: "Camino"
		},
		{		// for newer Netscapes (6+)
		    string: navigator.userAgent,
		    subString: "Netscape",
		    identity: "Netscape"
		},
		{
		    string: navigator.userAgent,
		    subString: "MSIE",
		    identity: "Explorer",
		    versionSearch: "MSIE"
		},
		{
		    string: navigator.userAgent,
		    subString: "Gecko",
		    identity: "Mozilla",
		    versionSearch: "rv"
		},
		{ 		// for older Netscapes (4-)
		    string: navigator.userAgent,
		    subString: "Mozilla",
		    identity: "Netscape",
		    versionSearch: "Mozilla"
		}
	],
    dataOS: [
		{
		    string: navigator.platform,
		    subString: "Win",
		    identity: "Windows"
		},
		{
		    string: navigator.platform,
		    subString: "Mac",
		    identity: "Mac"
		},
		{
		    string: navigator.userAgent,
		    subString: "iPhone",
		    identity: "iPhone|iPod"
		},
		{
		    string: navigator.platform,
		    subString: "Linux",
		    identity: "Linux"
		}
	]

};
BrowserDetect.init();
// ================================================================================================

function ConvertLongDate2Date(sLongDate) {
    var arrDate, sDate;
    var my_date = new Date(sLongDate);
    //        alert(my_date.getDate());
    //        alert(my_date.getMonth());
    //        alert(my_date.getFullYear());
    sDate = ((getNumeric(my_date.getDate()) < 10) ? '0' : '') + my_date.getDate() + '-' + mth[my_date.getMonth() + 1].substring(0, 3) + '-' + my_date.getFullYear();
    //   alert(sDate);
    //    alert(my_date);
    //    arrDate = sLongDate.split(' ');
    //    alert(sLongDate);
    //   if(arrDate.length < 6) return ''; 

    //   sDate = ((getNumeric(arrDate[2]) < 10) ? '0' : '') + arrDate[2] + '-' + arrDate[1]+ '-' + arrDate[5] ;
    return sDate;
}
function ConvertDate2String(dDate) {
    var SomeDate = '';
    try {
        SomeDate = '' + ((dDate.getDate() < 10) ? '0' : '') + dDate.getDate() + '-' + mth[dDate.getMonth() + 1].substring(0, 3) + '-' + dDate.getFullYear();
    }
    catch (e1) {
        SomeDate = '';
    }
    return SomeDate;
}
var iParsed;

function Date_GetToken(sVal, sCharBag, bFetch) {
    var sRtn = '';
    for (iParsed; iParsed < sVal.length && sCharBag.indexOf(sVal.charAt(iParsed)) < 0; iParsed++);
    if (!bFetch) return;
    for (iParsed; iParsed < sVal.length && sCharBag.indexOf(sVal.charAt(iParsed)) >= 0; iParsed++)
        sRtn += sVal.charAt(iParsed);
    return sRtn;
}

var mth = new Array(' ', 'January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December');

function getMonth(sMonth) {
    var i;

    for (i = 0; i < mth.length; i++) {
        //alert('|' + mth[i].toLowerCase().substring(0, sMonth.length - 1) + '|');
        if (mth[i].toLowerCase().substring(0, sMonth.length) == sMonth.toLowerCase()) return i;
    }

    return 0;
}

function getDateEx(sDate) {
    var sDD, sMM, sYY, d, m, y;
    if (sDate == null || sDate == '') return null;
    iParsed = 0;

    // ------- Parse Token - Date --------------------------------
    sDD = Date_GetToken(sDate, '0123456789', true);
    d = getInteger(sDD);
    // -----------------------------------------------------------

    // ------- Parse Token - Month -------------------------------
    Date_GetToken(sDate, '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz', false);
    if ('0123456789'.indexOf(sDate.charAt(iParsed)) >= 0) {
        sMM = Date_GetToken(sDate, '0123456789', true);
        m = getInteger(sMM);
    }
    else {
        sMM = Date_GetToken(sDate, 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz', true);
        m = getMonth(sMM);
    }
    // -----------------------------------------------------------

    // ------- Parse Token - Year --------------------------------
    sYY = Date_GetToken(sDate, '0123456789', true);
    y = getInteger(sYY);
    if (y < 1) y = (new Date).getFullYear();
    else if (y < 70) y += 2000;
    else if (y < 100) y += 1900;
    if (y < 1780) y = (new Date).getFullYear();
    // -----------------------------------------------------------

    //    alert(sDD + '\n' + sMM + '\n' + sYY + '\n' + d + '\n' + m + '\n' + y);

    // ------- Build Date ----------------------------------------
    var dDate = new Date(y, m - 1, d);

    // alert(dDate.getDay() + '\n' + dDate.getDate() + '\n' + dDate.getMonth() + '\n' + dDate.getFullYear() + '\n' + dDate.toLocaleString());
    if (dDate.getDate() != d || dDate.getMonth() + 1 != m || dDate.getFullYear() != y) return null;
    // -----------------------------------------------------------
    return dDate;
}


function getDate(sDate) {
    var dDate = getDateEx(sDate);
    if (dDate == null) return '';

    var SomeDate = '' + ((dDate.getDate() < 10) ? '0' : '') + dDate.getDate() + '-' + mth[dDate.getMonth() + 1].substring(0, 3) + '-' + dDate.getFullYear();
    return SomeDate;
}

function Date_Validating(oText) {
    var CurDate = new Date();
    var Temp;
    if (oText == null) return true;
    if (!IsBlank(oText.value)) {
        Temp = getDate(oText.value);
        if (IsBlank(Temp)) Temp = ConvertDate2String(CurDate);
        oText.value = Temp;
    }
    return true;
}

function Validating_DateField_Id(oText, oHd, IdxHD, iMust) {

    if (oHd != null && oHd[IdxHD] != null) oHd = oHd[IdxHD];

    return Validating_DateField(oText, oHd, iMust);
}

function Validating_DateField(oText, oHd, iMust) {

    if (oText == null) return true;
    var sEarlierValue = '', sVal = '';

    if (oHd != null) sEarlierValue = oHd.value;

    if (!IsBlank(oText.value)) {
        sVal = getDate(oText.value);

        if (IsBlank(sVal)) oText.value = sEarlierValue;
        else oText.value = sVal;
    }


    if (iMust > 0 && IsBlank(oText.value)) { //Mandatory
        oText.value = ConvertDate2String(new Date());
    }

    if (oHd != null) oHd.value = oText.value;

    return true;
}
// ---------- Final Date Check Function -----------------------------------------------
function ValidatingDateField(oText, format, sHd, iHDIdx, iMust) {
    if (oText == null) return true;
    var sEarlierValue = '', sVal = '', oHD = null;
    var oHD = GetValueObj(sHd);

    if (!IsBlank(sHd)) {
        oHD = eval('document.all.' + sHd + ''); //document.getElementById(sObj);
        if (oHD != null && oHD[iHDIdx] != null) oHD = oHD[iHDIdx];
    }

    if (oHD != null) sEarlierValue = oHD.value;

    sVal = oText.value;

    if (!IsBlank(oText.value)) {
        if (format < 1)
            oText.value = getDate(oText.value);
        else checkDateV5(oText, format, 0);

        if (IsBlank(oText.value)) oText.value = sEarlierValue;
    }


    if (iMust > 0 && IsBlank(oText.value)) { //Mandatory
        oText.value = (!IsBlank(sEarlierValue) ? sEarlierValue : GetSystemDateV5(format));
    }

    if (oHD != null) oHD.value = oText.value;

    return true;

}
// ------------------------------------------------------------------------------------


/* ---- Date Validation V5 ----------------------------------------------*/
function GetSystemDateV5(format) {
    var SysDate = new Date();
    var strDate;

    if (format < 1)
        return ConvertDate2String(SysDate);

    Sep = "/";
    switch (format) {
        case 6: 			// yyyy
            strDate = SysDate.getFullYear();
            break;
        case 5: 			// mm/dd
            strDate = (SysDate.getMonth() + 1) + Sep + SysDate.getDate();
            break;
        case 4: 			// dd/mm
            strDate = SysDate.getDate() + Sep + (SysDate.getMonth() + 1);
            break;
        case 3: 			// mm/yyyy
            strDate = (SysDate.getMonth() + 1) + Sep + SysDate.getFullYear();
            break;
        case 2: 			// mm/dd/yyyy
            strDate = (SysDate.getMonth() + 1) + Sep + SysDate.getDate() + Sep + SysDate.getFullYear();
            break;
        default: 		// dd/mm/yyyy
            strDate = SysDate.getDate() + Sep + (SysDate.getMonth() + 1) + Sep + SysDate.getFullYear();
    }
    return strDate;
}

function checkDateV5(obj, format, response) {
    var datesring, mSep;
    var anarray;
    var mDate, mMonth, mYear, somedate;
    var nDate, nMonth, nYear;

    if (obj.readOnly) return;
    datestring = obj.value;

    if (datestring.indexOf("/") > 0) mSep = "/";
    else if (datestring.indexOf("-") > 0) mSep = "-";
    else if (datestring.indexOf(".") > 0) mSep = ".";
    else {
        datecheckResponseV5(obj, format, response, 1);
        return;
    }

    anarray = datestring.split(mSep);
    if ((anarray.length < 3 && format < 3) || (anarray.length < 2)) {
        datecheckResponseV5(obj, format, response, 1);
        return;
    }

    switch (format) {
        case 5: 			// mm/dd
            mMonth = anarray[0];
            mDate = anarray[1];
            mYear = "2003";
            break;
        case 4: 			// dd/mm
            mDate = anarray[0];
            mMonth = anarray[1];
            mYear = "2003";
            break;
        case 3: 			// mm/yyyy
            mDate = "01";
            mMonth = anarray[0];
            mYear = anarray[1];
            break;
        case 2: 			// mm/dd/yyyy
            mMonth = anarray[0];
            mDate = anarray[1];
            mYear = anarray[2];
            break;
        default: 		// dd/mm/yyyy
            mDate = anarray[0];
            mMonth = anarray[1];
            mYear = anarray[2];
    }
    nDate = Math.max(1, Math.min(31, mDate));
    nMonth = Math.max(1, Math.min(12, mMonth));
    nYear = Math.max(1, Math.min(2999, mYear));
    somedate = new Date(nYear, nMonth - 1, nDate);
    if ((mDate != nDate) || (mMonth != nMonth) || (mYear != nYear) || (mDate != somedate.getDate()) || (mMonth != somedate.getMonth() + 1) || (mYear != somedate.getFullYear()))
        datecheckResponseV5(obj, format, response, 1);
    else datecheckResponseV5(obj, format, response, 0);
}

function datecheckResponseV5(textFld, format, response, error) {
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
                    textFld.value = GetSystemDate(format);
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
function CompareInteger(num1, num2) {
    return (getNumeric(num1) - getNumeric(num2));
}

function jsDateAdd(sDtVal, iVal, iDatePart, format) {
    var dDtVal;

    if (IsBlank(sDtVal)) sDtVal = GetSystemDateV5(format);

    dDtVal = StringToDateV5(sDtVal, format);
    if (iDatePart == 2)      // Year
        dDtVal = new Date(dDtVal.getFullYear() + iVal, dDtVal.getMonth(), getInteger(dDtVal.getDate()));
    else if (iDatePart == 1)      // month
        dDtVal = new Date(dDtVal.getFullYear(), dDtVal.getMonth() + iVal, getInteger(dDtVal.getDate()));
    else if (iDatePart == 0)      // day
        dDtVal = new Date(dDtVal.getFullYear(), dDtVal.getMonth(), getInteger(dDtVal.getDate()) + iVal);
    sDtVal = DateToStringV5(dDtVal, format);
    return sDtVal;
}

function DateDifferenceV5(dt1, dt2, format) {
    var millSeconds, days;

    jDate1 = StringToDateV5(dt1, format);
    jDate2 = StringToDateV5(dt2, format);

    millSeconds = jDate1.valueOf(jDate1) - jDate2.valueOf(jDate2);
    days = millSeconds / (1000 * 60 * 60 * 24);
    return days;
}

function PreviousDayOfWeek(dt1, iDOW, format) {
    var jDate1, iDay, jDateDOW;

    jDate1 = StringToDateV5(dt1, format);
    jDateDOW = getInteger(jDate1.getDay()) + 1;
    if (iDOW <= jDateDOW) iDay = jDateDOW - iDOW;
    else iDay = jDateDOW - iDOW + 7;
    return jsDateAdd(dt1, 0 - iDay, 0, format); //AddDaysToDate(dt1, 0 - iDay, format);
}

function compareDateByID(sDt1, sDt2, format) {
    var dt1, dt2;
    dt1 = GetValueByID(sDt1);
    dt2 = GetValueByID(sDt2);
    return compareDateV5(dt1, dt2, format)
}

function compareDateV5(dt1, dt2, format) {
    var actdate, nowdate;

    jDate1 = StringToDateV5(dt1, format);
    jDate2 = StringToDateV5(dt2, format);
    if (jDate1 < jDate2) return -1;
    else if (jDate1 > jDate2) return 1;
    else return 0
}

function StringToDateV5(datestring, format) {
    var datestring, mSep = "\\";
    var anarray;
    var somedate = new Date(2007, 1, 1);

    if (datestring.indexOf("/") > 0) mSep = "/";
    else if (datestring.indexOf("-") > 0) mSep = "-";
    else if (datestring.indexOf(".") > 0) mSep = ".";

    anarray = datestring.split(mSep);

    if (format < 1) {
        if (anarray.length > 2) somedate.setFullYear(getNumeric(anarray[2]));
        if (anarray.length > 1) somedate.setMonth(getNumeric(getMonth(anarray[1])) - 1);
        if (anarray.length > 0) somedate.setDate(getNumeric(anarray[0]));
        return somedate;
    }

    switch (format) {
        case 5: 			// mm/dd
            if (anarray.length > 0) somedate.setMonth(getNumeric(anarray[0]) - 1);
            if (anarray.length > 1) somedate.setDate(getNumeric(anarray[1]));
            break;
        case 4: 			// dd/mm
            if (anarray.length > 1) somedate.setMonth(getNumeric(anarray[1]) - 1);
            if (anarray.length > 0) somedate.setDate(getNumeric(anarray[0]));
            break;
        case 3: 			// mm/yyyy
            somedate.setDate(1);
            if (anarray.length > 1) somedate.setFullYear(getNumeric(anarray[1]));
            if (anarray.length > 0) somedate.setMonth(getNumeric(anarray[0]) - 1);
            break;
        case 2: 			// mm/dd/yyyy
            if (anarray.length > 2) somedate.setFullYear(getNumeric(anarray[2]));
            if (anarray.length > 0) somedate.setMonth(getNumeric(anarray[0]) - 1);
            if (anarray.length > 1) somedate.setDate(getNumeric(anarray[1]));
            break;
        default: 		// dd/mm/yyyy
            if (anarray.length > 2) somedate.setFullYear(getNumeric(anarray[2]));
            if (anarray.length > 1) somedate.setMonth(getNumeric(anarray[1]) - 1);
            if (anarray.length > 0) somedate.setDate(getNumeric(anarray[0]));
    }
    return somedate;
}

function DateToStringV5(dateObj, format) {
    var datestring;
    if (format == 0) {
        datestring = dateObj.getDate() + '-' + getCMonth(dateObj.getMonth() + 1) + '-' + dateObj.getFullYear();
    }
    else if (format == 2) {
        datestring = (dateObj.getMonth() + 1) + '-' + dateObj.getDate() + '-' + dateObj.getFullYear();
    }
    else {
        datestring = dateObj.getDate() + '-' + (dateObj.getMonth() + 1) + '-' + dateObj.getFullYear();
    }
    return datestring;

}
// ------------------------------------------------------------------------------------


/* ---- Show Object -----------------------------------------------------*/
function ShowC1DatePickerObject(objTD, smBorder, smIcon, bEnabled, sImgID, bShow) {
    if (!bEnabled) return;

    if (smBorder.toLowerCase() == 'onmouseover') {
        if (objTD != null)
            objTD.style.border = (bShow ? '1pt solid silver' : '1pt solid transparent');
    }

    if (smIcon.toLowerCase() == 'onmouseover') {
        var obj = document.getElementById(sImgID);
        if (obj != null)
            obj.style.visibility = (bShow ? '' : 'hidden');
    }
}
/* ----------------------------------------------------------------------*/




function JSGetC1DateTextHTML(strDateFieldID, sHiddenFieldID, strDateValue, iDtFormat, IsEnabled, IsMandatory, iArrayIndex, IsHiddenRequired, sOnDateChangeJS, showBorder, showImage, sWidth, sClass) {

    var strHTML = '', sDateFormat = '', sImageSource = '', strValue = '';

    // ------- Initalize Variables ----------------------------------
    if (iDtFormat == null) iDtFormat = 0;
    sDateFormat = (iDtFormat == 2 ? 'MM-dd-yyyy' : (iDtFormat == 1 ? 'dd-MM-yyyy' : 'dd-MMM-yyyy'));
    if (IsEnabled == null) IsEnabled = true;
    if (IsMandatory == null) IsMandatory = false;
    if (iArrayIndex == null) iArrayIndex = 0;
    if (IsHiddenRequired == null) IsHiddenRequired = true;
    if (showBorder == null || IsBlank(showBorder)) showBorder = "Always";
    if (showImage == null || IsBlank(showImage)) showImage = "OnMouseOver";
    if (sWidth == null || IsBlank(sWidth)) sWidth = (iDtFormat < 1 ? "86px" : "80px");
    if (sClass == null || IsBlank(sClass)) sClass = "questext2";
    sImageSource = jRootPath + "/Images/CalendarIcon.gif";
    // --------------------------------------------------------------

    // ------- Build On Date Change JS ------------------------------
    if (sOnDateChangeJS == null || IsBlank(sOnDateChangeJS))
        sOnDateChangeJS = 'ValidatingDateField(this,' + iDtFormat + ',"' + sHiddenFieldID + '",' + iArrayIndex + ',' + (IsMandatory ? "1" : "0") + ')';

    if (!IsBlank(sOnDateChangeJS)) sOnDateChangeJS = "onblur='javascript:" + sOnDateChangeJS + "'"
    // --------------------------------------------------------------

    // ------- Build Date Text HTML ---------------------------------
    strHTML = "<input type='text' id='" + strDateFieldID + "' name='" + strDateFieldID + "' maxlength='11' "
        + " value='" + strDateValue + "' " + (IsEnabled ? sOnDateChangeJS : " readonly ") + " "
        + " class='InputNoBorder " + sClass + "' style='background-color: transparent; width:" + sWidth + "; margin-right: 2px;' />";
    // --------------------------------------------------------------

    // ------- Add Calendar Icon ------------------------------------
    if (IsEnabled) {
        strValue = 'ShowC1Calendar("img_' + strDateFieldID + '", "' + strDateFieldID + '", "' + sDateFormat + '")';
        strHTML += "<img id='img_" + strDateFieldID + "' width='15' height='15' src='" + sImageSource + "' "
            + " onclick='" + strValue + "' "
            + " style='cursor:pointer; visibility:" + (showImage.toLowerCase() == 'always' ? "visible" : "hidden") + ";' />";
    }
    // --------------------------------------------------------------

    // ------- Add Hidden Field -------------------------------------
    if (IsHiddenRequired) {
        strHTML += "<input id='" + sHiddenFieldID + "' name='" + sHiddenFieldID + "' type='hidden' value='" + strDateValue + "' />";
    }
    // --------------------------------------------------------------

    // ------- Put a Border Around ----------------------------------
    strValue = 'ShowC1DatePickerObject(this, "' + showBorder + '", "' + showImage + '", '
        + ' ' + (IsEnabled ? 'true' : 'false') + ', "img_' + strDateFieldID + '", ##SHOW##)';
    strHTML = "<table cellspacing='0' cellpadding='0' valign='middle' border='0'><tr>"
        + "<td nowrap style='border:" + (showBorder.toLowerCase() == 'always' ? "1pt solid silver" : "1pt solid transparent") + ";' "
        + " onmouseover='" + strTrans(strValue, "##SHOW##", "true") + "' onmouseout='" + strTrans(strValue, "##SHOW##", "false") + "'>"
        + strHTML + "</td></tr></table>";
    // --------------------------------------------------------------

    return strHTML;
}

function ShowHelpObject(objTD, smBorder, smIcon, bEnabled, sImgID, sUndoImg, bShow) {
    //if (!bEnabled) return;

    if (smBorder.toLowerCase() == 'onmouseover') {
        if (objTD != null)
            objTD.style.border = (bShow ? '1pt solid silver' : '0pt none transparent');
    }

    if (smIcon.toLowerCase() == 'onmouseover') {
        var obj = document.getElementById(sImgID);
        if (obj != null)
            obj.style.visibility = (bShow ? '' : 'hidden');
        var obj = document.getElementById(sUndoImg);
        if (obj != null)
            obj.style.visibility = (bShow ? '' : 'hidden');
    }
}

function ShowMultipleHelpObject(objTD, smBorder, smIcon, bEnabled, sImgIDs, sUndoImg, bShow) {
    var i, arr;
    if(sImgIDs == null || IsBlank(sImgIDs)) return;
    arr = sImgIDs.split(")IMG(");
    for(i=0;i<arr.length;i++)
    {
        if(IsBlank(arr[i])) continue;
        ShowHelpObject(objTD, smBorder, smIcon, bEnabled, arr[i], sUndoImg, bShow);
    }
  
}
//-------------------------------------------------------------------

//------------- Validate Help Function ------------------------------
function ValidatingHelpControl(oText, sHd, iHDIdx, iMust, response) {
    if (oText == null) return true;
    var sEarlierValue = '', sVal = '', oHD = null;
    var oHD = GetValueObj(sHd);

    if (!IsBlank(sHd)) {
        oHD = eval('document.all.' + sHd + ''); //document.getElementById(sObj);
        if (oHD != null && oHD[iHDIdx] != null) oHD = oHD[iHDIdx];
    }

    if (oHD != null) sEarlierValue = oHD.value;

    sVal = oText.value;

    if (iMust > 0 && IsBlank(oText.value)) {
        //Mandatory
    }

    if (oHD != null) oHD.value = oText.value;

    return true;
}
//-------------------------------------------------------------------
//------------- Validate Text Box -----------------------------------
function ValidateTextType(oText, txtType, sHd, iHDIdx, iMust, response) {
    if (oText == null) return true;
    var sEarlierValue = '', sVal = '', oHD = null, isValid;
    var oHD = GetValueObj(sHd);

    if (!IsBlank(sHd)) {
        oHD = eval('document.all.' + sHd + ''); //document.getElementById(sObj);
        if (oHD != null && oHD[iHDIdx] != null) oHD = oHD[iHDIdx];
    }

    if (oHD != null) sEarlierValue = oHD.value;

    sVal = oText.value;

    if (!IsBlank(oText.value)) {
        isValid = (txtType.toLowerCase() == 'int' ? checkIntegerV5(oText, response) : (txtType.toLowerCase() == 'numeric' ? checkNumericV5(oText, response) : true))
        if (!isValid) oText.value = sEarlierValue;
    }

    if (iMust > 0 && IsBlank(oText.value)) {
        //Mandatory
    }

    if (oHD != null) oHD.value = oText.value;

    return true;
}
//-------------------------------------------------------------------
//------------- Check Integer ---------------------------------------
function checkIntegerV5(textFld, response) {
    if (textFld.readOnly) return;
    if (textFld.value != getInteger(textFld.value)) {
        switch (response) {
            case 2:
                alert("Invalid number entered");
                return false;
                break;
            case 1:
                textFld.style.fontStyle.fontColor = "Red";
                return false;
                break;
            default:
                if (getNumeric(textFld.value) > 0) alert("decimals not permitted");
                textFld.value = 0;
                return false;
        }  // select
    }
    else {
        if (response == 1) textFld.style.fontStyle.fontColor = "Black";
        return true;
    }
}
//-------------------------------------------------------------------
//------------- Check Numeric ---------------------------------------
function checkNumericV5(textFld, response) {
    if (textFld.readOnly) return;
    if (textFld.value == "" || isNaN(textFld.value) || getNumeric(textFld.value) > 200000) {
        switch (response) {
            case 2:
                alert("Invalid number entered");
                return false;
                break;
            case 1:
                textFld.style.fontStyle.fontColor = "Red";
                return false;
                break;
            default:
                if (getNumeric(textFld.value) > 200000) alert("Maximum of 200,000 is permitted");
                return false;
                textFld.value = 0;
        }  // select
    }
    else {
        if (response == 1) textFld.style.fontStyle.fontColor = "Black";
        return true;
    }
}
//--------------------------------------------------------------------

// ============= Open Forms =======================================================================
function jsFixURL(sVal, bRetreive) {
    if(sVal == null || IsBlank(sVal)) return "" ;
    var iLoop, sList, aRow, aVal;

    sList = "'" + ")COL(" + ")Q("
        + ")ROW(" + "\"" + ")COL(" + ")DQ("
        + ")ROW(" + "`" + ")COL(" + ")RQ("
        + ")ROW(" + "/" + ")COL(" + ")FS("
        + ")ROW(" + "&" + ")COL(" + ")A("
        + ")ROW(" + "#" + ")COL(" + ")H(";
        // + ")ROW(" + "\\" + ")COL(" + ")BS("
        //+ ")ROW(" + "?)COL()QS("
        //+ ")ROW(" + " )COL(%20"
    aRow = sList.split(")ROW(");

    for(iLoop = 0; iLoop < aRow.length; iLoop++) {
        aVal = aRow[iLoop].split(")COL(");

        if(aVal.length < 2 || aVal[0] == "" || aVal[1] == "") continue;
        if(bRetreive)
            sVal = strTrans(sVal, aVal[1], aVal[0]);
        else sVal = strTrans(sVal, aVal[0], aVal[1]);
    }

    return sVal;
}

function RestoreFormContent() {
    jsC1Window_Show(jRootPath + '/Helps/RestoreContent.aspx?FormID='+jFormID+'&ReturnField=hdRestoreFormContentPostAction&PostActionButton=btnRestoreFormContentPostAction', 'Restore Hidden Components...', 1, false, false, 500, 240);
}
function RestoreFormContentPostAction(isTabViewApplicable) {
    var jContentID = GetValueByID('hdRestoreFormContentPostAction');
	if(IsBlank(jContentID)) return;
    SetValueByID('hdRestoreFormContentPostAction','','');
	var jHid = OpenTree(jContentID,isTabViewApplicable);
    
	if(jHid > 0) setTimeout('RestoreFormContent()',500);
}

function ShuffleFormContent(jContentID) {
    SetValueByID('hdReLoadCSParam','',jContentID+'|0');
    jsC1Window_Show(jRootPath + '/Helps/FormConfigShuffle.aspx?FormID='+jFormID+'&ContentID='+jContentID+'&PostActionButton=btnReLoadCS', 'Manage Dashboard...', 1, false, false, 500, 400);
}			

function jsShowErrorMessage(sMsg, sElement1, sElement2) {
    SetValueByID(sElement1, 'html', sMsg);
    SetAttributeByID(sElement1, 'html', 'visibility', (IsBlank(sMsg) ? 'hidden' : ''));
    if(!IsBlank(sElement2)) 
        SetAttributeByID(sElement2, 'html', 'visibility', (IsBlank(sMsg) ? 'hidden' : ''));
}

function jsOpenHelp(sHelpID, txtText, txtID, btnID, sSearchOn, iFieldIndex, iSelectionType, sMoreCriteria, iShowCheckBox, sAddONReturnValue, strOrderType, strVal1, strVal2, iForceOnChange) {
    var sURL, sParam = '';
    if (sHelpID == undefined || sHelpID == null || IsBlank(sHelpID)) return;
    if (txtText == undefined || txtText == null) txtText = '';
    if (txtID == undefined || txtID == null) txtID = '';
    if (btnID == undefined || btnID == null) btnID = '';
    if (sSearchOn == undefined || sSearchOn == null) sSearchOn = '';
    if (iFieldIndex == undefined || iFieldIndex == null || getInteger(iFieldIndex) < 0) iFieldIndex = -1;
    if (iSelectionType == undefined || iSelectionType == null || getInteger(iSelectionType) < 1) iSelectionType = 1;
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
    if (iShowCheckBox == undefined || iShowCheckBox == null) iShowCheckBox = 0;
    if (sAddONReturnValue == undefined || sAddONReturnValue == null) sAddONReturnValue = '';
    if (iForceOnChange == undefined || iForceOnChange == null) iForceOnChange = 0;

    sSearchOn = jsFixURL(sSearchOn, false);

    sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
        + "&TextAlso=T&HelpType=&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + "&SelectionType=" + iSelectionType + ""
        + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + getInteger(iShowCheckBox) + "&AddONReturnValue=" + sAddONReturnValue + "" + "&strOrderType=" + strOrderType + "&strVal1=" + strVal1 + "&strVal2=" + strVal2 + ""
        + "&ForceOnChange=" + iForceOnChange;
    OpenFormParamEx(jRootPath + '/Helps/HelpForm.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes", 0);
    
}

function jsOpenReport(sRepID, sOptionID, iReportType, iReportMode, iReportAction, iOpenMode, 
        sDefValue, sDefText, sFullText, sSearchID, sSearchText, sSearchGo, 
        sMoreCriteria, sURepName, sURepID, iSkipSelSetting, iDONOTLoadSelSetting, iDisplayCol, sStatisticsID, iLevelID, iCellData, iViewType, iDownloadGraph) {
       
    var sURL = '', sParam = '', sSetting = '';

    // ------ Validate Parameters -------------------------------------
    if (sRepID == undefined || sRepID == null || IsBlank(sRepID)) return;
    if (sOptionID == undefined || sOptionID == null || IsBlank(sOptionID)) return;

    if (iReportType == undefined || iReportType == null) iReportType = 0;   /* -1 - Advance Search; 0 - Selection; 1 - Dt2Html; 2 - SpecialDt2Html; 3 - ReportViewer; 4 -Statistics*/
    if (iReportMode == undefined || iReportMode == null) iReportMode = 0;   /* 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Word Doc; 10 - XML */
    if (iReportAction == undefined || iReportAction == null) iReportAction = 0;   /* 0 - Display on Screen; 8 - Email */

    if (iOpenMode == undefined || iOpenMode == null) iOpenMode = 0;     /* 0 - window.open; 1 - window.locatin; 2 - parent.locatin */
    if (sDefValue == undefined || sDefValue == null) sDefValue = '';
    if (sDefText == undefined || sDefText == null) sDefText = '';
    if (sFullText == undefined || sFullText == null) sFullText = '';
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';

    if (sSearchID == undefined || sSearchID == null) sSearchID = '';
    if (sSearchText == undefined || sSearchText == null) sSearchText = '';
    if (sSearchGo == undefined || sSearchGo == null) sSearchGo = '';

    if (sURepName == undefined || sURepName == null) sURepName = '';
    if (sURepID == undefined || sURepID == null) sURepID = '';

    if (iSkipSelSetting == undefined || iSkipSelSetting == null) iSkipSelSetting = 0;
    if (iDONOTLoadSelSetting == undefined || iDONOTLoadSelSetting == null) iDONOTLoadSelSetting = 0;
    if (iDisplayCol == undefined || iDisplayCol == null) iDisplayCol = 0;
    if (sStatisticsID == undefined || sStatisticsID == null) sStatisticsID = '';
    if (iLevelID == undefined || iLevelID == null) iLevelID = 0;
    if (iCellData == undefined || iCellData == null) iCellData = 0;
    if (iViewType == undefined || iViewType == null) iViewType = 0;
    if (iDownloadGraph == undefined || iDownloadGraph == null) iDownloadGraph = 0;
    // ----------------------------------------------------------------
   
    // ------ Initialize Parameters -----------------------------------
    if(iReportType < 1) { iReportMode = 0; iReportAction = 0; }

    sDefValue = jsFixURL(sDefValue, false);
    sDefText = jsFixURL(sDefText, false);
    sFullText = jsFixURL(sFullText, false);
    sURepName = jsFixURL(sURepName, false);
    // ----------------------------------------------------------------

    // ------ Identify URL --------------------------------------------
    switch(iReportType) {
        case -1: sURL = "Helps/SelectionCriteria.aspx"; sSetting = "toolbar=no, status=yes, scrollbars=yes, size=yes"; break;
        case 0: sURL = "Helps/SelectionCriteria.aspx"; break;
        case 1: sURL = "Reports/DtToHTML.aspx"; break;
        case 2: sURL = "Reports/SpecialDtToHTML.aspx"; break;
        case 3: sURL = "Reports/ReportViewer.aspx"; break;
        case 4: sURL = "Reports/Statistics.aspx"; break;
        default: return;
    }
    // ----------------------------------------------------------------

    // ------ Build Param ---------------------------------------------
    sParam = "ParamInfo=" + sRepID + "&OptionID=" + sOptionID + "&CommunityID="
        + "&setDefValue=" + sDefValue + "&SetText=" + sDefText +"&FullSetText=" + sFullText +""
        + "&SearchID=" + sSearchID + "&SearchText=" + sSearchText + "&SearchGo=" + sSearchGo + ""
        + "&MoreCriteria=" + sMoreCriteria + ""
        + "&URepName=" + sURepName + "&URepID=" + sURepID + ""
        + "&SkipSelSetting=" + iSkipSelSetting + "&DONOTLoadSelSetting=" + iDONOTLoadSelSetting + "&intDisplayCol=" + iDisplayCol + ""
        + "&ReportMode=" + iReportMode + "&ReportAction=" + iReportAction + "&ViewType=" + iViewType + "" + "&DownloadGraph=" + iDownloadGraph + "";

    if(iReportType == 4) { sParam += "StatisticsID=" + sStatisticsID + "&LevelID=" + iLevelID + "&CellData=" + iCellData + "";}
    // ----------------------------------------------------------------

    // ------ Open Form -----------------------------------------------
    OpenFormParamEx(jRootPath + "/" + sURL, sParam, "_blank", sSetting, iOpenMode);
    // ----------------------------------------------------------------
}

//-------------------------Skip Selection Criteria----------------------------------------------------------By Deepak
////////////////////////////////////////////////////////////////////////////////////////////////////////////
function jsOpenCrystalReport_Skip(AppPath,sRepID, sOptionID, iOpenMode, sParamInfo, sModule, sMoreCriteria) {
    var sURL = '', sParam = '';

    // ------ Validate Parameters -------------------------------------
    if (sRepID == undefined || sRepID == null || IsBlank(sRepID)) return;
    if (sOptionID == undefined || sOptionID == null || IsBlank(sOptionID)) return;

    if (iOpenMode == undefined || iOpenMode == null) iOpenMode = 0;
    if (sParamInfo == undefined || sParamInfo == null) sParamInfo = '';
    if (sModule == undefined || sModule == null) sModule = '';
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
    // ----------------------------------------------------------------

    // ------ Initialize Parameters -----------------------------------
    sParamInfo = jsFixURL(sParamInfo, false);
    // ----------------------------------------------------------------

    // ------ Build Param ---------------------------------------------
    sURL = "Reports/ReportViewer.aspx";
    sParam = "rptType=" + sRepID + "&OptionID=" + sOptionID + "&OpenMode=1&CommunityID="
        + "&ParamInfo=" + sParamInfo + "&module=" + sModule + "&MoreCriteria=" + sMoreCriteria + "";
    // ----------------------------------------------------------------
   
    // ------ Open Form -----------------------------------------------
    OpenFormParamEx(AppPath + "/" + sURL, sParam, "_blank", '', iOpenMode);
    // ----------------------------------------------------------------
}
function jsOpenReport_Skip(AppPath,sRepID, sOptionID, iReportType, iReportMode, iReportAction, iOpenMode, 
        sDefValue, sDefText, sFullText, sSearchID, sSearchText, sSearchGo, 
        sMoreCriteria, sURepName, sURepID, iSkipSelSetting, iDONOTLoadSelSetting, iDisplayCol, sStatisticsID, iLevelID, iCellData, iViewType) {
       
    var sURL = '', sParam = '', sSetting = '';
  
    // ------ Validate Parameters -------------------------------------
    if (sRepID == undefined || sRepID == null || IsBlank(sRepID)) return;

     
    if (sOptionID == undefined || sOptionID == null || IsBlank(sOptionID)) return;

    if (iReportType == undefined || iReportType == null) iReportType = 0;   /* -1 - Advance Search; 0 - Selection; 1 - Dt2Html; 2 - SpecialDt2Html; 3 - ReportViewer; 4 -Statistics*/
    if (iReportMode == undefined || iReportMode == null) iReportMode = 0;   /* 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Word Doc; 10 - XML */
    if (iReportAction == undefined || iReportAction == null) iReportAction = 0;   /* 0 - Display on Screen; 8 - Email */
    
    if (iOpenMode == undefined || iOpenMode == null) iOpenMode = 0;     /* 0 - window.open; 1 - window.locatin; 2 - parent.locatin */
    if (sDefValue == undefined || sDefValue == null) sDefValue = '';
    if (sDefText == undefined || sDefText == null) sDefText = '';
    if (sFullText == undefined || sFullText == null) sFullText = '';
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';

    if (sSearchID == undefined || sSearchID == null) sSearchID = '';
    if (sSearchText == undefined || sSearchText == null) sSearchText = '';
    if (sSearchGo == undefined || sSearchGo == null) sSearchGo = '';

    if (sURepName == undefined || sURepName == null) sURepName = '';
    if (sURepID == undefined || sURepID == null) sURepID = '';

    if (iSkipSelSetting == undefined || iSkipSelSetting == null) iSkipSelSetting = 0;
    if (iDONOTLoadSelSetting == undefined || iDONOTLoadSelSetting == null) iDONOTLoadSelSetting = 0;
    if (iDisplayCol == undefined || iDisplayCol == null) iDisplayCol = 0;
    if (sStatisticsID == undefined || sStatisticsID == null) sStatisticsID = '';
    if (iLevelID == undefined || iLevelID == null) iLevelID = 0;
    if (iCellData == undefined || iCellData == null) iCellData = 0;
    if (iViewType == undefined || iViewType == null) iViewType = 0;
    // ----------------------------------------------------------------
    
    // ------ Initialize Parameters -----------------------------------
    if(iReportType < 1) { iReportMode = 0; iReportAction = 0; }
     
    sDefValue = jsFixURL(sDefValue, false);
   
    sDefText = jsFixURL(sDefText, false);
    sFullText = jsFixURL(sFullText, false);
    sURepName = jsFixURL(sURepName, false);
    // ----------------------------------------------------------------
   
    // ------ Identify URL --------------------------------------------
    switch(iReportType) {
        case -1: sURL = "Helps/SelectionCriteria.aspx"; sSetting = "toolbar=no, status=yes, scrollbars=yes, size=yes"; break;
        case 0: sURL = "Helps/SelectionCriteria.aspx"; break;
        case 1: sURL = "Reports/DtToHTML.aspx"; break;
        case 2: sURL = "Reports/SpecialDtToHTML.aspx"; break;
        case 3: sURL = "Reports/ReportViewer.aspx"; break;
        case 4: sURL = "Reports/Statistics.aspx"; break;
        default: return;
    }
    // ----------------------------------------------------------------

    // ------ Build Param ---------------------------------------------
    sParam = "ParamInfo=" + sRepID + "&OptionID=" + sOptionID + "&CommunityID="
        + "&setDefValue=" + sDefValue + "&SetText=" + sDefText +"&FullSetText=" + sFullText +""
        + "&SearchID=" + sSearchID + "&SearchText=" + sSearchText + "&SearchGo=" + sSearchGo + ""
        + "&MoreCriteria=" + sMoreCriteria + ""
        + "&URepName=" + sURepName + "&URepID=" + sURepID + ""
        + "&SkipSelSetting=" + iSkipSelSetting + "&DONOTLoadSelSetting=" + iDONOTLoadSelSetting + "&intDisplayCol=" + iDisplayCol + ""
        + "&ReportMode=" + iReportMode + "&ReportAction=" + iReportAction + "&ViewType=" + iViewType + "";

    if(iReportType == 4) { sParam += "StatisticsID=" + sStatisticsID + "&LevelID=" + iLevelID + "&CellData=" + iCellData + "";}
    // ----------------------------------------------------------------

    // ------ Open Form -----------------------------------------------
    OpenFormParamEx(AppPath + "/" + sURL, sParam, "_blank", sSetting, iOpenMode);
    // ----------------------------------------------------------------
}
////////////////////////////////////////////////////////////////////////////////////////////////////////////
//-------------------------Skip Selection Criteria----------------------------------------------------------By Deepak



function jsOpenCrystalReport(sRepID, sOptionID, iOpenMode, sParamInfo, sModule, sMoreCriteria) {
    var sURL = '', sParam = '';

    // ------ Validate Parameters -------------------------------------
    if (sRepID == undefined || sRepID == null || IsBlank(sRepID)) return;
    if (sOptionID == undefined || sOptionID == null || IsBlank(sOptionID)) return;

    if (iOpenMode == undefined || iOpenMode == null) iOpenMode = 0;
    if (sParamInfo == undefined || sParamInfo == null) sParamInfo = '';
    if (sModule == undefined || sModule == null) sModule = '';
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
    // ----------------------------------------------------------------

    // ------ Initialize Parameters -----------------------------------
    sParamInfo = jsFixURL(sParamInfo, false);
    // ----------------------------------------------------------------

    // ------ Build Param ---------------------------------------------
    sURL = "Reports/ReportViewer.aspx";
    sParam = "rptType=" + sRepID + "&OptionID=" + sOptionID + "&OpenMode=1&CommunityID="
        + "&ParamInfo=" + sParamInfo + "&module=" + sModule + "&MoreCriteria=" + sMoreCriteria + "";
    // ----------------------------------------------------------------
   
    // ------ Open Form -----------------------------------------------
    OpenFormParamEx(jRootPath + "/" + sURL, sParam, "_blank", '', iOpenMode);
    // ----------------------------------------------------------------
}

function jsOpenExcelReport(sRepID, sOptionID, iOpenMode, sParamInfo, sModule, sMoreCriteria) {
    var sURL = '', sParam = '';

    // ------ Validate Parameters -------------------------------------
    if (sRepID == undefined || sRepID == null || IsBlank(sRepID)) return;
    if (sOptionID == undefined || sOptionID == null || IsBlank(sOptionID)) return;

    if (iOpenMode == undefined || iOpenMode == null) iOpenMode = 0;
    if (sParamInfo == undefined || sParamInfo == null) sParamInfo = '';
    if (sModule == undefined || sModule == null) sModule = '';
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
    // ----------------------------------------------------------------

    // ------ Initialize Parameters -----------------------------------
    sParamInfo = jsFixURL(sParamInfo, false);
    // ----------------------------------------------------------------

    // ------ Build Param ---------------------------------------------
    sURL = "Reports/ExcelReport.aspx";
    sParam = "rptType=" + sRepID + "&OptionID=" + sOptionID + "&OpenMode=1&CommunityID="
        + "&ParamInfo=" + sParamInfo + "&module=" + sModule + "&MoreCriteria=" + sMoreCriteria + "";
    // ----------------------------------------------------------------
   
    // ------ Open Form -----------------------------------------------
    OpenFormParamEx(jRootPath + "/" + sURL, sParam, "_blank", '', iOpenMode);
    // ----------------------------------------------------------------
}

function jsShowRemoveList(sRemoveStatus) {
    if (sRemoveStatus == undefined || sRemoveStatus == null | IsBlank(sRemoveStatus)) return;
    var sParam = "strRemoveStatus=" + jsFixURL(sRemoveStatus, false) + "";
    jsC1Window_Show(jRootPath+'/Master/General/GenRemove.aspx?' + sParam, 'Summary', 1, false, false, 550, 400) ;
}

function jsShowUploadExpress( sParam1, sParam2, sParam3, sParam4, sParam5, sParam6, sParam7, sParam8, sParam9, sParam10) {
    if (sParam1 == undefined || sParam1 == null) sParam1 = '';
    if (sParam2 == undefined || sParam2 == null) sParam2 = '';
    if (sParam3 == undefined || sParam3 == null) sParam3 = '';
    if (sParam4 == undefined || sParam4 == null) sParam4 = '';
    if (sParam5 == undefined || sParam5 == null) sParam5 = '';
    if (sParam6 == undefined || sParam6 == null) sParam6 = '';
    if (sParam7 == undefined || sParam7 == null) sParam7 = '';
    if (sParam8 == undefined || sParam8 == null) sParam8 = '';
    if (sParam9 == undefined || sParam9 == null) sParam9 = '';
    if (sParam10 == undefined || sParam10 == null) sParam10 = '';
    var sUrl = jRootPath + "/Helps/UploadMultipleFile.aspx?OptionID=" + sParam4 + "&ContextType=" + sParam1 + "&ParamInfo=" + jsFixURL(sParam2, false) + "&SetText=" + jsFixURL(sParam3, false) + "&btnPostBack=" + jsFixURL(sParam5, false) + "&Position=" + jsFixURL(sParam6, false) + "&ContextGroup="  + sParam7 + "&EnclType="  + sParam8 + "&ShowInTran=" + sParam9 + "&IsImportant=" + sParam10 + "";
    jsC1Window_Show(sUrl, 'Upload Express...', 1, false, true, 480, 240, true);
}

function jsCallMasterForm(sMasterType, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6) {
    if (sMasterType == undefined || sMasterType == null || IsBlank(sMasterType)) return;

    if (sParam1 == undefined || sParam1 == null) sParam1 = '';
    if (sParam2 == undefined || sParam2 == null) sParam2 = '';
    if (sParam3 == undefined || sParam3 == null) sParam3 = '';
    if (sParam4 == undefined || sParam4 == null) sParam4 = '';
    if (sParam5 == undefined || sParam5 == null) sParam5 = '';
    if (sParam6 == undefined || sParam6 == null) sParam6 = '';

    switch (sMasterType) {
        case 'PDF_VIA_CR':         // Crystal Report
            switch (getInteger(sParam1)) {
                case 1:
                    window.open(jRootPath + '/Reports/ReportEntry.aspx?OptionID=' + sParam2 + '&pRowID=' + sParam3 + '&module=' + sParam4 + '&rptType=' + sParam5 + '');
                    break;
                case 2:
                    window.open(jRootPath + '/Reports/ExcelReport.aspx?OptionID=' + sParam2 + '&pRowID=' + sParam3 + '&module=' + sParam4 + '&rptType=' + sParam5 + '');
                    break;
                case 3:
                    window.open(jRootPath + '/Reports/ReportViewer.aspx?OpenMode=1&OptionID=' + sParam2 + '&ParamInfo=' + sParam3 + '&module=' + sParam4 + '&rptType=' + sParam5 + '');
                    break;
                case 4:
                    window.open(jRootPath + '/Reports/ReportViewer.aspx?OpenMode=1&OptionID=' + sParam2 + '&pRowID=' + sParam3 + '&module=' + sParam4 + '&rptType=' + sParam5 + '');
                    break;
                default:        // case 0:
                    window.open(jRootPath + '/Reports/ReportViewer.aspx?OptionID=' + sParam2 + '&ParamInfo=' + sParam3 + '&module=' + sParam4 + '&rptType=' + sParam5 + '');
                    break;
            }
            break;

        case 'ASS':         // Associate Nav
            window.open(jRootPath + '/Master/AssociateMaster/AssoRight.aspx?GenTypeID=' + ((sParam1 == "91") ? "90" : "10") + '&OptionId=' + ((sParam1 == "91") ? "301087000" : "301052000") + '&AssociateTypeID=' + sParam1 + '&AssoType=04&AssoID=&Mode=1&Param=1', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'ASSR':         // Associate Right
            window.open(jRootPath + '/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=' + sParam1 + '&AssoType=04&AssoID=&Mode=1&Param=1|');
            break;

        case 'AADD':         // Associate Address
            window.open(jRootPath + '/Master/AssociateMaster/AddressDetail.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=' + sParam1 + '&AssoType=04&AssoID=' + sParam2 + '&AddrType=' + sParam3 + '&Mode=0&pRowID=' + sParam4 + '&Mode=0&NumVal=|');
            break;

        case 'ACON':         // Associate Contact
            window.open(jRootPath + '/Master/AssociateMaster/ContactDetail.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=' + sParam1 + '&AssoType=04&AssoID=' + sParam2 + '&AddrType=' + sParam3 + '&Mode=0&pRowID=' + sParam4 + '&Mode=0&NumVal=|');
            break;

        case 'CUS':     // Customer
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=' + sParam1 + '&Mode=1&Param=1|' + sParam2 + '&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'VEN':     // Vendor
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=' + sParam1 + '&Mode=1&Param=1|' + sParam2 + '&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'SUPP':     // Supplier----------Added By Vinay Kr Rai
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=16&AssoType=04&AssoID=' + sParam1 + '&Mode=1&Param=1|' + sParam2 + '&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'PROCESS':     // Processor----------Added By Vinay Kr Rai
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=17&AssoType=04&AssoID=' + sParam1 + '&Mode=1&Param=1|' + sParam2 + '&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
         case 'JOBWO':     // Jobworker----------Added By Vinay Kr Rai
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=18&AssoType=04&AssoID=' + sParam1 + '&Mode=1&Param=1|' + sParam2 + '&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'COENTRY':     // Company
            window.open(jRootPath + '/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID=' + sParam1 + '&Mode=1&Param=1|&FiscalYearID=' + sParam4 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'TEAM':        // Team Nav
            window.open(jRootPath + '/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=' + sParam1 + '&pRowID=&Mode=1&Param=');
            break;

        case 'TEAME':        // Team Entry
            window.open(jRootPath + '/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=' + sParam2 + '&pRowID=' + sParam1 + '&Mode=1&Param=', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'QR':     // QR
            window.open(jRootPath + '/Master/Team/SubTeamEntry.aspx?OptionId=301081000&TeamType=03&pRowID=' + sParam1 + '&Mode=2&Param=', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'SUBT':          // Sub Team Entry
            window.open(jRootPath + '/Master/Team/SubTeamEntry.aspx?OptionId=301081000&TeamType=' + sParam2 + '&pRowID=' + sParam1 + '&Mode=2&Param=', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'ILN':         //Inspection Level Nav
            window.open(jRootPath + '/QRInspection/InspectionLevelNav.aspx?OptionID=' + sParam1 + '&intmode=2');
            break;

       case 'ILE':         //Inspection Level Entry
            window.open(jRootPath + '/QRInspection/InspectionLevel.aspx?OptionID=' + sParam3 + '&intmode=' + sParam2 + '&pRowID=' + sParam1 + '', '_blank', 'toolbar=no, scrollbars=yes, status');
            break;

        case 'QLN':         //Quality Level Nav
            window.open(jRootPath + '/QRInspection/QualityLevelNav.aspx?OptionID=301065000&intmode=2', '_blank', 'toolbar=no, scrollbars=yes, status');
            break;

        case 'QLE':         //Quality Level Entry
            window.open(jRootPath + '/QRInspection/QualityLevel.aspx?OptionID=' + sParam3 + '&intmode=' + sParam2 + '&pRowID=' + sParam1 + '', '_blank', 'toolbar=no, scrollbars=yes, status');
            break; 
                
        case 'VPOENT' :      //VPO Entry
            window.open(jRootPath + '/Inventory/Vendor PO/VPOEntry.aspx?OptionID=' + sParam1 + '&VPOMode=2&VPOID=' + sParam2 + '&pRowID=' + sParam3 + '&VPOMainID=' + sParam4 + '');
            break; 
                           
        case 'VPOIENT' :      //VPO Item Entry
            window.open(jRootPath + '/Inventory/Vendor PO/VPOItemEntry.aspx?OptionID=' + sParam1 + '&Mode=2&VPOID=' + sParam2 + '&pRowDtlID=' + sParam3 + '&VPORowID=' + sParam4 + '&VPOCapID=' + sParam5 + '');
            break;
        case 'MRP' :      //MRP
            window.open(jRootPath + '/MRP/MRPTranx.aspx?OptionID=' + sParam1 + '&POItemRowID=' + sParam2 + '&Mode='+ sParam3 + '&POMRPHdrID='+ sParam4 +'');
            break;
       case 'MRP_JWO':
           window.open(jRootPath + '/Inventory/Vendor PO/VendorPoNav.aspx?OptionID=' + sParam1 + '&POTypeID=' + sParam2 + '&MRPID='+ sParam3 + '');
            break;

        case 'GOT' :      //MRP General Order Tracking
            window.open(jRootPath + '/MRP/GeneralOrderTracking.aspx?OptionID=302031046&MRPID=' + sParam1 + '');
            break;

        case 'PONAV' :      //PO Nav
            window.open(jRootPath + '/PO/PONav.aspx?OptionID=' + sParam1 + '&POTypes=' + sParam2 + '&POMode=' + sParam3 + '&Mode=1&ParamInfo=' + sParam4 + '&ParamText=' + sParam5 + '&QuickSearchValue=' + sParam6 + '');
            break;

       case 'POPROCESSING' :      //PO Processing
            window.open(jRootPath + '/PO/POProcessing.aspx?OptionID=' + sParam2 + '&ItemIDs='+ sParam1 +'&POTypes=' + sParam3 + '&Mode=1&ParamInfo=' + sParam4 + '&ParamText=' + sParam5 + '');
            break;

        case 'BPO':
            window.open(jRootPath + '/PO/poentry.aspx?OptionId=' + sParam2 + '&Mode=&pRowID=' + sParam1 + '&Param=', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'POI':
            window.open(jRootPath + '/PO/POItemEntry.aspx?OptionID=' + sParam3 + '&mode=&POID=' + sParam1 + '&DtlID=' + sParam2 + '&ItemID=');
            break;

        case 'POADDENTRY':
            window.open(jRootPath + '/PO/POItemAddEntry.aspx?OptionID=' + sParam5 + '&mode=' + sParam4 + '&POID=' + sParam1 + '&CustID=' + sParam2 + '&VRID=' + sParam3 + '');
            break;

        case 'SRADDENTRY':
            //window.open(jRootPath + '/PO/SampleRequestItemHelp.aspx?OptionID=<%=strOptionID%>&CustID=<%=Trim(dtHdr.Rows(0).Item("CustomerID"))%>&VRID=<%=Trim(dtHdr.Rows(0).Item("VendorID"))%>&POID=<%=Trim(strpRowID)%>&IdField=hdSetSampleIDs&TextField=hdSetSample&TextAlso=T&FieldIndex=-1');
            window.open(jRootPath + '/PO/SampleRequestItemHelp.aspx?OptionID=' + sParam5 + '&mode=' + sParam4 + '&POID=' + sParam1 + '&CustID=' + sParam2 + '&VRID=' + sParam3 + '&' + sParam6 + '');
            break;

        case 'VPO_ENT': //Add & Edit Vendor Purchase Order By Deepak
                window.open(jRootPath+'/Inventory/Vendor PO/VPOEntry.aspx?OptionID=' + sParam1 + '&VPOID=' + sParam2 + '&VPOMode=' + sParam3 + '&VPOMainID=' + sParam4 + '&pRowID=' + sParam5 + '');  
        break;

        case 'PO_MATAllocation': //PO Material Allocation --By Deepak-16 March 2015
                window.open(jRootPath+'/Inventory/POMaterialAllocation/POMaterialAllocationEntry.aspx?OptionID=' + sParam1 + '&intMode=' + sParam2 + '&pRowID=' + sParam3 + '');  
        break;

        case 'VPOPaymentEntry': //Add & Edit Vendor Purchase Order Payment Details By Amit On 24-Feb-2015
                window.open(jRootPath+'/Inventory/Accounts/VPOPaymentEntry.aspx?OptionID=' + sParam1 + '&pRowID=' + sParam2 + '&Mode=' + sParam3 + '');  
        break;

        case 'NewInvoiceEntry': //Add & Edit Invoice Entry For Production Module By Amit On 17-Mar-2015
                window.open(jRootPath+'/Shipping/VPOInvoiceAddEntry.aspx?OptionID=' + sParam1 + '&VPOItemHdrID=' + sParam2 + '&pRowID=' + sParam3 + '');  
        break;

        case 'GeneralInvoiceEntry':
                window.open(jRootPath + "/Shipping/GeneralInvoiceEntry.aspx?OptionID=" + sParam1 + "&intmode=" + sParam2 + "&pRowID=" + sParam3 + "");
        break;

       case 'TTD_CALENDAR': // Task to-do
            window.open(jRootPath + '/Master/UserMaster/UserTask.aspx?OptionID='+ sParam1 +'&CatgID=&Mode=2&UserID=' + sParam2 + '&pRowID=' + sParam3, '_blank');
          break;

       case 'PO_CALENDAR':
         window.open(jRootPath + '/PO/poentry.aspx?OptionId=' + sParam2 + '&Mode=&pRowID=' + sParam1 + '&Param=', '_blank');
        break;

       case 'POI_CALENDAR':
            window.open(jRootPath + '/PO/POItemEntry.aspx?OptionID=' + sParam3 + '&mode=' + sParam4 + '&POID=' + sParam1 + '&DtlID=' + sParam2 + '&ItemID=');
         break;

        case 'VPO_ItemENT'://VPO MRP Help  By Deepak
        window.open(jRootPath+'/Inventory/Vendor PO/VPOItemEntry.aspx?OptionID=' + sParam1 + '&mode='+ sParam2 +'&VPOID=' + sParam2 + '&VPOCapID=' + sParam3 + '&VPORowID=' + sParam4 + '&pRowDtlID=' + sParam5 + '');  
        break;

        case 'VPO_Feed': //Vendor Purchase Order FeedBack Entry  By Deepak
                window.open(jRootPath+'/Inventory/Vendor PO/VPOFeedBack.aspx?OptionID=' + sParam1 + '&imode=' + sParam2 + '&POItemRowID=' + sParam3 + '&PActivityID=' + sParam4 + '&MRPCostSheetID=' + sParam5 + '&VPOpRowID=' + sParam6 + '');  
        break; 

        case 'VPO_MRPHelp'://VPO MRP Help  By Deepak
        window.open(jRootPath+'/Inventory/Vendor PO/MadeupHelpMRPRef.aspx?OptionID=' + sParam1 + '&HelpType='+ sParam2 +'&IdField=' + sParam3 + '&TextField=' + sParam4 + '&ButtonOnSelction=' + sParam5 + '&Search=' + sParam6 + '');  
        break;
        case 'VPO_MRPHelp1'://VPO MRP Help  By Deepak
        OpenFormParamEx(jRootPath+'/Inventory/Vendor PO/MadeupHelpMRPRef.aspx', sParam1, "_blank", "toolbar=no, status=yes, scrollbars=yes", 0);
        break;
        case 'VPO_MRPHelpPopUp'://VPO MRP PopUp Help  By Deepak
        window.open(jRootPath+'/Inventory/Vendor PO/MadeupHelpMRPRef.aspx?OptionID=' + sParam1 + '&HelpType='+ sParam2 +'&IdField=' + sParam3 + '&TextField=' + sParam4 + '&ButtonOnSelction=' + sParam5 + '&Search=' + sParam6 + '', '_blank', 'toolbar=no, scrollbars=yes, status');  
        break;

        case 'UNIT_CONVER'://Unit Conversion Help  By Deepak
            window.open(jRootPath+'/Helps/HelpFormUnitConversion.aspx?OptionID=' + sParam1 + '&GenID='+ sParam2+'');  
        break;

        case 'ADDSELECTPOTYPE':
            window.open(jRootPath + '/PO/POAddSelectPOType.aspx?OptionID=' + sParam2 + '&POTypes=' + sParam1 + '');
            break;

        case 'EXDLY':
            window.open(jRootPath + '/PO/POItemDlyExtn.aspx?OptionID=' + sParam2 + '&POSetRowID=' + sParam1 + '');
            break;

        case 'TNA_NAV':
            window.open(jRootPath + '/TnA/TnaNav.aspx?OptionID=301064000&ActivityCalendarType=' + sParam1 + '');
            break;
        case 'TNA':
            window.open(jRootPath + '/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=' + sParam1 + '', '_blank', 'toolbar=no, status=yes, scrollbars');
            break

        case 'TNA_ENTRY':
            window.open(jRootPath + '/TnA/TnAMaster.aspx?OptionID=' + sParam4 + '&pRowID=' + sParam1 + '&ActivityCalendarType=' + sParam2 + '&intmode=' + sParam3 + '');
            break;

        case 'NEW_CAL':
            window.open(jRootPath + '/TnA/TnATranx.aspx?OptionID=' + sParam2 + '&POItemRowID=' + sParam1 + '');
            break;
        case 'PTNA':         //PO Item Entry
        case 'CAL':
            window.open(jRootPath + '/TnA/TnACalendar.aspx?OptionID=' + sParam2 + '&POItemRowID=' + sParam1 + '&TnATypeID=' + sParam3 + '&POTnARowID=' + sParam4 + '&TnAForMaterialID=' + sParam5 + '&ActivityID=' + sParam6 + '');
            break;

        case 'TNA_PROD_FEED':
            window.open(jRootPath + '/TnA/ProductionFeedback.aspx?OptionID=' + sParam2 + '&POTnARowID=' + sParam1 + '', "_blank", "toolbar=no, status=yes, scrollbars");
            break;

        case 'TNA_CHECK_LIST':
            window.open(jRootPath + '/TnA/TnACheckList.aspx?OptionID=' + sParam2 + '&POTnARowID=' + sParam1 + '&ActivityID=' + sParam3 + '', "_blank", "toolbar=no, status=yes, scrollbars");
            break;

        case 'TNA_PROD_DETAIL':
            window.open(jRootPath + '/TnA/TnAProductionDetails.aspx?OptionID=' + sParam2 + '&POTnARowID=' + sParam1 + '', "_blank", "toolbar=no, status=yes, scrollbars");
            break;
     
        case 'POTNAWIZ':         //PO Item Wizard
            window.open(jRootPath + '/PO/POTnAWizard.aspx?OptionID=' + sParam2 + '&POItemDtlRowID=' + sParam1 + '&POTnARowID=' + sParam3 + '&ActualDt=' + sParam4 + '&UserPref=' + sParam5 + '');
            break;

        case 'POWIZ':         //PO Wizard
            window.open(jRootPath + '/PO/POWizard.aspx?OptionID=' + sParam2 + '&POItemHdrRowID=' + sParam1 + '');
            break;
        
        case 'EDIENTRY':         //PO EDI entry
            window.open(jRootPath + '/EDI/POEDIEntry.aspx?OptionId=301069000&Mode=&pRowID=' + sParam1 + '&Param=', '_blank');
            break;
        case 'ITEMNAV':     // Item Master NAV
            window.open(jRootPath + '/Master/ItemMaster/ItemMasterNav.aspx?OptionID=301061000&Mode=1&Param=');
            break;
        case 'ITEM':     // Item Master Entry
        case 'SET':
            window.open(jRootPath + '/Master/ItemMaster/StyleEntry.aspx?OptionID=301061000&pRowID=' + sParam1 + '&Mode=1&Param=', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;

        case 'ITEM_PROD_HELP':     // Item Master Entry
            window.open(jRootPath + '/Master/Itemmaster/StyleEntry.aspx?OptionID=' + sParam4 + '&pRowID=' + sParam1 + '&ProdID=' + sParam2 + '&intmode=' + sParam3 + '&Param=');
            break;
        
        case 'PRESALES_ITEM_DETAIL':    // Product Catalog Detail
            window.open(jRootPath + '/PreSales/Catalog/ProductCatalogDetail.aspx?pRowID=' + sParam1 + '');
            break;
  
        case 'PRESALES_ProdOfferEntry':    // Product Offer Entry
                window.open(jRootPath + '/PreSales/ProductOffer/ProductOfferEntry.aspx?OptionID=' + sParam3 + '&pRowID=' + sParam1 + '&intMode=' + sParam2 + '');
                break;
        case 'New_Offer':    // Product Offer Entry
                window.open(jRootPath + '/PO/POAddSelectPOType.aspx?OptionID=' + sParam3 + '&POTypes=' + sParam1 + '&intMode=' + sParam2 + '&EnquryID=' + sParam4 + '');
                break;  
        case 'PIENTRY':    // Performa Invoice Entry
                window.open(jRootPath + '/PO/PI/PIEntry.aspx?OptionID=' + sParam3 + '&pRowID=' + sParam4 + '&PIHdrID=' + sParam1 + '&intMode=' + sParam2 + '');
                break;
  
        case 'PRESALES_SMS_Invoice':    // Sample Invoice Entry
                window.open(jRootPath + '/PreSales/SampleInvoice/SampleInvoiceEntry.aspx?OptionID=' + sParam3 + '&pRowID=' + sParam1 + '&intMode=' + sParam2 + '');
                break;

        case 'MATERIALNAV':     // Material Master NAV
            window.open(jRootPath + '/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&ItemTypeID='+sParam1+'&Mode=1&Param=');
            break;
        case 'MATERIALENT':     // Material Master Entry
            window.open(jRootPath + '/Master/MaterialMaster/MaterialEntry.aspx?OptionID=301068000&ItemTypeID=' + sParam1 + '&CatgID=' + sParam2 + '&pRowID=' + sParam3 + '&intMode=2&Param=', "_blank", "toolbar=no, status=yes, scrollbars");
            break;

        case 'HIS':
            window.open(jRootPath + '/QR/FeedbackList.aspx?OptionID=' + sParam3 + '&POItemDtlRowID=' + sParam1 + '&ActivityID=' + sParam2 + '&ParamInfo=' + (IsBlank(sParam4)?1:sParam4) + '&MaterialID=' + sParam5 + '&ItemTypeID=' + sParam6 + '');
            break;

        case 'COLOR_HIS':
            window.open(jRootPath + '/Helps/ColorHistory.aspx?OptionID=' + sParam2 + '&AssoID=' + sParam1 + '&AssoType=21&Type=ST');
            break;

        case 'QRN': // Inspection Report NAV
            window.open(jRootPath + '/QR/FeedbackList.aspx?OptionID=301021000&POItemDtlRowID=' + sParam1 + '&ActivityID=' + sParam2 + '');
            break;

        case 'QRE': // Inspection Report Entry
            if ((getNumeric(sParam2) > 0 || getNumeric(sParam3) > 1) && sParam4 != "SYS0000010")            // Advanced Mode
                window.open(jRootPath + '/QR/InspectionReportEntry.aspx?OptionID=301021000&pRowID=' + sParam1 + '');
            else if (getNumeric(sParam3) == 1 && sParam4 != "SYS0000010")                                   // Inspection Mode = PO wise
                window.open(jRootPath + '/QR/InspectionEntryX.aspx?OptionID=301021000&pRowID=' + sParam1 + '');
            else if ((getNumeric(sParam2) > 0 || getNumeric(sParam3) > 1) && sParam4 == "SYS0000010")       // Inspection Mode = Fabric Inspection
                window.open(jRootPath + '/QR/InspectionReportEntrySBMS.aspx?OptionID=301021000&pRowID=' + sParam1 + '');
            else                                                                                            // Original Inspection Module
                window.open(jRootPath + '/QR/InspectionEntry.aspx?OptionID=301021000&pRowID=' + sParam1 + '');
            break;
        
        case 'MATINSP': // Material Inspection
            window.open(jRootPath + '/Inventory/MaterialInspection.aspx?OptionID=302027000&ChallanDtlID=' + sParam1 + '&MatInspID=' + sParam2 + '');
            break;

        case 'QRADD': // Inspection Report Entry - Add Mode
            if (getLinkClicked(sParam2, sParam5) > 0)
                alert('Inspection is just being planned\n\nYou are requested to kindly refresh the page.')
            else
                window.open(jRootPath + '/QR/QRPOItemListHelp.aspx?OptionID=301021000&intmode=1&POItemDtlRowID=&POItemDtlActID=&QRHdrID=&AddQRPOString=' + sParam1 + '');
            break;

        case 'USER':  // User Entry 
            window.open(jRootPath + '/Master/UserMaster/UserEntry.aspx?OptionID=301083000&UserID=' + sParam1 + '&HdrID=' + sParam2 + '&Mode=1&Param=', '_blank', 'toolbars=no; status=yes');
            break;

        case 'USERNAV':  // User Entry 
            window.open(jRootPath + '/Master/UserMaster/UserMaster.aspx?OptionID=301083000&Mode=1&Param=', '_blank', 'toolbars=no; status=yes');
            break;

        case 'TTD': // Task to-do
            window.open(jRootPath + '/Master/UserMaster/UserTask.aspx?OptionID=&CatgID=&Mode=2&UserID=' + sParam3 + '&pRowID=' + sParam1, '_blank', 'toolbars=no, scrollbars, status');
            break;

        case 'TTD_N': // Task to-do New
            window.open(jRootPath + '/Master/UserMaster/UserTaskNew.aspx?OptionID=301090000&Mode=2&pRowID=' + sParam1, '_blank', 'toolbars=no, scrollbars, status');
            break;

        case 'GTEnt': // Group Testing Entry
            window.open(jRootPath + '/PO/GroupTesting.aspx?OptionID=301019000&pRowID=' + sParam1 + ' ');
            break;

        case 'SRE': // SR Entry
            window.open(jRootPath + '/Sampling/SmplEntry.aspx?OptionId=301006000&Mode=&pRowID=' + sParam1 + '&Param=');
            break;
        case 'STNA': // SR TnA
            window.open(jRootPath + '/Sampling/SamplingTnA.aspx?OptionID=301006000&pRowID=' + sParam1 + '&ActivityID=' + sParam2 + '');
            break;

        case 'TESTRA':
            window.open(jRootPath + '/TestReport/TestReportList.aspx?OptionID=' + sParam2 + '&POTnARowID=' + sParam1 + '&POType=' + sParam3 + '&OpenMode=0');
            break;

        case 'TESTRE': // Test Report Activity Entry
            window.open(jRootPath + '/TestReport/TestReportEntry.aspx?OptionID=' + sParam3 + '&Mode=&TRID=' + sParam1 + '&POTnARowID=' + sParam2 + '&Param=');
            break;

        case 'TTNA': // Test Report Activity Entry
            window.open(jRootPath + '/Master/UserMaster/UserTask.aspx?OptionID=301083000&CatgID=&UserID=' + sParam2 + '&pRowID=' + sParam1 + '', '_blank', 'toolbars=no, scrollbars, status');
            break;

        case 'INVNAV' :   // Invoice Nav
            window.open(jRootPath + '/Shipping/InvoiceNav.aspx?OptionId=' + sParam1 + '&Mode=1&Param=');
            break;

        case 'INVE':  // Invoice Entry 
            window.open(jRootPath + '/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID=' + sParam1 + '&Mode=1&Param=');
            break;

        case 'INVENTRY':  // Invoice Entry 
            window.open(jRootPath + '/Shipping/InvoiceEntry.aspx?OptionId=' + sParam3 + '&pRowID=' + sParam1 + '&Mode=' + sParam2 + '&Param=');
            break;
        case 'ASSOINVENTRY':  // Invoice Entry 
            window.open(jRootPath + '/Shipping/AssoInvoice/AssoInvEntry.aspx?OptionId=' + sParam3 + '&pRowID=' + sParam1 + '&Mode=' + sParam2 + '&Param=');
            break;
        case 'INVPACKE':  // Invoice Packing Entry 
            window.open(jRootPath + '/Shipping/InvoicePackEntry.aspx?OptionId=301031000&InvPackHdrID=' + sParam1 + '&Mode=1&Param=');
            break;
        case 'GMXINVPACKE':  // Invoice Packing Entry 
            window.open(jRootPath + '/Shipping/GMXInvoicePackEntry.aspx?OptionId=301031000&InvPackHdrID=' + sParam1 + '&Mode=1&Param=');
            break;
        case 'ASSOINVPACKE':  // Invoice Packing Entry 
            window.open(jRootPath + '/Shipping/AssoInvoice/AssoInvPackEntry.aspx?OptionId=301031000&InvPackHdrID=' + sParam1 + '&Mode=1&Param=');
            break;
        case 'FINYRLIST': // Fiscal Year List
            window.open(jRootPath + '/Master/FiscalYear/FiscalMaster.aspx?OptionId=301072000&Mode=2&Param=');
        	break;
        
        case 'FINYRENTRY': // Fiscal Year Details
            window.open(jRootPath + '/Master/FiscalYear/FiscalDetail.aspx?OptionId=301072000&Mode=2&pRowID='+ sParam1 + '&Param=');
        	break;

        case 'VESS':  // Vessel Entry
            window.open(jRootPath + '/Shipping/VesselEntry.aspx?OptionId=301034000&pRowID=' + sParam1 + '&HdrID=' + sParam2 + '&Mode=1&EntryMode=' + sParam3 + '&Param=');
            break;

        case 'VESS_AWB':  // Vessel AWB Entry
            window.open(jRootPath + '/Shipping/VesselAWBEntry.aspx?OptionID=' + sParam3 + '&HdrID=' + sParam2 + '&pRowID=' + sParam1 + '');
            break;

        case 'CLAIM':   // Claim Entry
            window.open(jRootPath + '/Claims/ClaimEntry.aspx?OptionId=301042000&pRowID=' + sParam1 + '&Mode=2&Param=');
            break;

        case 'QualityIssue':   // Quality Issue
        window.open(jRootPath + '/QualityIssue/QualityIssueEntry.aspx?OptionId=301044000&QIHdrID=' + sParam1 + '&Mode=2&Param=');
        break;

        case 'DNNAV':   // Debit Note Nav
            window.open(jRootPath + '/DebitNote/DebitNoteNav.aspx?OptionId=' + sParam1 + '&Mode=1&Param=');
            break;

        case 'DEBITNOTE':   // Debit Note Entry
            window.open(jRootPath + '/DebitNote/DebitNoteEntry.aspx?OptionId=301043000&pRowID=' + sParam1 + '&Mode=2&Param=');
            break;
        
        case 'DEBITNOTE_ENTRY':   // Debit Note Entry
            window.open(jRootPath + '/DebitNote/DebitNoteEntry.aspx?OptionId=' + sParam5 + '&pRowID=' + sParam1 + '&AssoType=' + sParam2 + '&AssoID=' + sParam3 + '&CompanyID=' + sParam4 + '&Mode=&Param=');
            break;
       case 'DEBITNOTE_ENTRY_S1':   // Debit Note Entry
            window.open(jRootPath + '/DebitNote/DebitNoteEntrySONE.aspx?OptionId=' + sParam5 + '&pRowID=' + sParam1 + '&AssoType=' + sParam2 + '&AssoID=' + sParam3 + '&CompanyID=' + sParam4 + '&Mode=&Param=');
            break;
       case 'VENDORDEBITNOTE_ENTRY':   // Vendor Debit Note Entry
            window.open(jRootPath + '/Inventory/DebitNote/VendorDebitNoteEntry.aspx?OptionId=' + sParam3 + '&InvHdrID=' + sParam2 + '&pRowID=' + sParam1 + '&Mode=&Param=');
            break; 
       case 'AGENTPAYMENT_ENTRY':   // AGENT COMMISSION-PAYMENT-ENTRY
            window.open(jRootPath + '/CreditNote/CreditNotePaymentEntry.aspx?OptionId=' + sParam3 + '&AssoID=' + sParam2 + '&pRowID=' + sParam1 + '&Mode=' + sParam4 + '&CompanyID=' + sParam5 + '&Param=');
            break;       
       case 'AGENTNOTE_ENTRY':   // AGENT COMMISSION-NOT-ENTRY
            window.open(jRootPath + '/CreditNote/CreditNoteEntry.aspx?OptionId=' + sParam3 + '&CompanyID=' + sParam2 + '&pRowID=' + sParam1 + '&Mode=' + sParam4 + '&AssoID=' + sParam5 + '&Param=');
            break;       
       case 'CommissionReceiptEntry':   // Commission Receipt Entry
            window.open(jRootPath + '/DebitNote/CommissionReceiptEntry.aspx?OptionID=' + sParam1 + '&pRowID=' + sParam4 + '&AssoType=' + sParam2 + '&AssoID=' + sParam3 + '');
            break;
       case 'LCPayment':   // Commission Receipt Entry
            window.open(jRootPath + '/Shipping/LCPaymentNav.aspx?OptionID=' + sParam1 + '&pRowID=' + sParam4 + '&AssoType=' + sParam2 + '&AssoID=' + sParam3 + '');
            break;

        case 'CHLNENT':   // Challan Entry For Item
            window.open(jRootPath + '/Inventory/StockTranxEntry.aspx?OptionId=302021000&ChallanHdrID=' + sParam1 + '&Mode=1&Param=1|');
            break;
        case 'CHLNENTMAT':   // Challan Entry For Material
            window.open(jRootPath + '/Inventory/StockTranxEntry.aspx?OptionId=302022000&ChallanHdrID=' + sParam1 + '&Mode=1&Param=1|');
            break;
        case 'STOCKNAV':   // STOCK Navigation
          window.open(jRootPath + '/Inventory/StockTranxNAV.aspx?OptionID=' + sParam1 + '&VPOItemDtlID=' + sParam2 + '&VPOInputDtlID=' + sParam3 + '&MaterialType=' + sParam4 + '&STTrxType=' + sParam5 + '&RefMode=' + sParam6 + '');
            break;
        case 'STOCKTRANX':   // Challan Entry
            window.open(jRootPath + '/Inventory/StockTranxEntry.aspx?OptionID=' + sParam2 + '&mode=&ChallanHdrID=' + sParam1 + '&TrxTypeID=' + sParam3 + '&StoreID=' + sParam4+'&FeedbackParam='+sParam5);
            break;
        case 'VPOINV':   // VPO Invoice
            window.open(jRootPath + '/Shipping/VPOInvoiceEntry.aspx?OptionID=' + sParam3 + '&mode=&AssoType=' + sParam2 + '&pRowID=' + sParam1);
            break;
        case 'GDTL':   // General Master Entry
            window.open(jRootPath + '/Master/General/GenDetail.aspx?OptionId=301085000&GenTypeID=05&GenID=' + sParam1 + '&MainID=' + sParam2 + '&pRowID=' + sParam3 + ' ');
            break;

        case 'AUDIT':   // Compliance Audit Entry
            window.open(jRootPath + '/Master/Compliance/ComplianceTransEntry.aspx?OptionId=301054000&AssoMainID=02&VendorID=' + sParam1 + '&pRowID=' + sParam2 + '');
            break;

        case 'CMPL_CUST_VEN':   // Compliance Customer Vendor
            window.open(jRootPath + '/Master/Compliance/ComplianceCustomerVendor.aspx?OptionId=' + sParam3 + '&CustomerID=' + sParam1 + '&VendorID=' + sParam2 + '');
            break;

        case 'ORDER':   // Order Analysis Summary (Total)
            window.open(jRootPath + '/Helps/SelectionCriteria.aspx?ParamInfo=MIS082&OptionID=401082000&setDefValue=<%=strSelectionCriteria%>&SetText=<%=strSetText%>&SearchID=<%=strSearchID%>&SearchText=<%=strSearchText%>&SearchGo=&MoreCriteria=<%=strMoreCriteria%>&intDisplayCol=' + sParam5 + '&FromDate=' + sParam1 + '&ToDate=' + sParam2 + '');
            break;

        case 'ORDERDT':   // Order Analysis Summary
            window.open(jRootPath + '/Reports/Specialdttohtml.aspx?ParamInfo=MIS088&OptionID=401071000&CommunityID=&setDefValue=' + sParam2 + '&SetText=' + sParam3 + '&FullSetText=' + sParam4 + '&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1');
            break;

        case 'ORDERDrill':   // Order Analysis Summary Drill Down
            window.open(jRootPath + '/Reports/dttohtml.aspx?ParamInfo=MIS083&OptionID=401082000&setDefValue=<%=strSelectionCriteria%>&SetText=<%=strSetText%>&FullSetText=<%=Replace(Replace(strFullSetText, "#", "%23"), "&", "%26")%>&SearchID=<%=strSearchID%>&SearchText=<%=strSearchText%>&MoreCriteria=<%=strMoreCriteria%>&SummaryOn=<%=Summary%>&ShipStatus=<%=Ship%>&XValue1=' + sParam1 + '&XValue2=' + sParam2 + '&XValue3=' + sParam3 + '&intDisplayCol=' + sParam5 + '');
            break;

        case 'REPORT_LEGENDS':   // Report Legends & Formulae
            window.open(jRootPath + '/Reports/ReportLegendsAndFormula.aspx?OptionID=' + sParam2 + '&ContextID=' + sParam1 + '');
            break;

        case 'REPCONFIG':   // Report Configuration Listing
            var arrTemp;
            arrTemp = sParam1.split('|');
            window.open(jRootPath + '/Helps/ConfigureReport.aspx?ParamInfo=' + arrTemp[0] + '&OptionID=301071000&Mode=1&RepName=' + arrTemp[1] + '&setDefValue=' + arrTemp[3] + '&SetText=' + arrTemp[4] + '&SearchID=&SearchText=&MoreCriteria=' + arrTemp[5] + '&pRowId=' + arrTemp[2] + '');
            break;
        
        case 'REPCONFIGUSER':   // Report Configuration User Details
            window.open(jRootPath + '/Reports/ReportConfigureRights.aspx?OptionID=' + sParam1 + '&ParamInfo=' + sParam2 + '&ParamText=' + sParam3 + '');
            break;
        
        case 'COMLOG':   // Comments
            window.open(jRootPath + '/Comment/CommentNAV.aspx?&OptionID=301015000&' + sParam1 + '');
            break;
        case 'COMMENTS':
            sParam3 = jsFixURL(sParam3, false);
            window.open(jRootPath + '/Comment/CommentNav.aspx?OptionID=' + sParam4 + '&ContextID=' + sParam1 + '&ContextType=' + sParam2 + '&ContextString=' + sParam3 + '&MoreParam=' + sParam5 + '&Mode=2&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'UPLOAD_FILES':  // UPLOAD MULTIPLE FILE
            window.open(jRootPath + '/Helps/UploadMultipleFile.aspx?OptionID=' + sParam4 + '&ContextType=' + sParam1 + '&ParamInfo=' + sParam2 + '&SetText=' + sParam3 + '', '_blank', 'toolbar=no, status=yes, scrollbars, width=480, height=240');
            break;

        case 'UPLOADFILE':
            sParam1 = jsFixURL(sParam1, false); sParam3 = jsFixURL(sParam3, false);
            window.open(jRootPath + '/Helps/UploadFile.aspx?OptionID=' + sParam6 + '&ContextIDString=' + sParam1 + '&ContextType=' + sParam2 + '&ContextString=' + sParam3 + '&Mode=' + sParam4 + '&IsMandatory=' + sParam5 + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'ENCLOSURES':
            sParam3 = jsFixURL(sParam3, false);
            window.open(jRootPath + '/Enclosures/EnclNav.aspx?OptionID=' + sParam4 + '&ContextID=' + sParam1 + '&ContextType=' + sParam2 + '&ContextString=' + sParam3 + '&Mode=1&IsMandatory=&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'MAN_ENCLOSURES':
            sParam3 = jsFixURL(sParam3, false);
            window.open(jRootPath + '/Enclosures/MandatoryEnclNav.aspx?OptionID=' + sParam4 + '&ContextID=' + sParam1 + '&ContextType=' + sParam2 + '&ContextString=' + sParam3 + '&Mode=1&IsMandatory=1&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'UDP':
            sParam3 = jsFixURL(sParam3, false);
            window.open(jRootPath + '/UDPs/UDPEntry.aspx?OptionID=' + sParam4 + '&ContextID=' + sParam1 + '&ContextType=' + sParam2 + '&ContextString=' + sParam3 + '&Mode=' + sParam5 + '&ParentID=0', '_blank', 'toolbar=no, status=yes, scrollbars');
            break;
        case 'REPORTVIEWER':
            window.open(jRootPath + '/Reports/ReportViewer.aspx?OptionID=' + sParam3 + '&ParamInfo=' + sParam2 + '&rptType=' + sParam1 + '');
            break;

        case 'DEFMAST':  //Quality Level
            window.open(jRootPath + '/QRInspection/QualityDefTypeNav.aspx?OptionID=' + sParam1 + '&param=&OpenMode=0', '_blank', '');
            break;

        case 'GEN_ENTRY':       // General Definition Entry
            window.open(jRootPath + '/Master/General/GenDetail.aspx?GenID=' + sParam1 + '&GenTypeID=' + sParam2 + '&OptionID=' + sParam3 + '&MainID=&pRowID=' + sParam4 + '', 'listQLMaster', 'toolbar=no, status=yes, scrollbars, width=560, height=400');
            break;

        case 'GEN_NAV':       // General Definition Navigation
            window.open(jRootPath + '/Master/General/GenRight.aspx?GenID=' + sParam1 + '&GenTypeID=' + sParam2 + '&OptionID=' + sParam3 + '&MainID=&pRowID=' + sParam4 + '', 'listQLMaster', 'toolbar=no, status=yes, scrollbars, width=560, height=400');
            break;

        case 'GEN025':          // Quality Masters Navigation
            window.open(jRootPath + '/Master/General/GenRight.aspx?GenID=' + sParam1 + '&MainID=&pRowID=&GenTypeID=25&OptionID=301082000', 'listQLMaster', 'toolbar=no, status=yes, scrollbars, width=560, height=400');
            break;
        case 'Enqury':    // Sample Invoice Entry
             window.open(jRootPath + '/Buyer/EnquryFrm.aspx?OptionID=' + sParam3 + '&pRowID=' + sParam1 + '&intMode=' + sParam2 + '');
                break;
        case 'Enquiry':    // Enquiry Entry Page
             window.open(jRootPath + '/Buyer/Enquiry.aspx?OptionID=' + sParam1 + '&pRowID=' + sParam2);
                break;
        case '402032000':    // Vendor Enquiry Entry Page
             window.open(jRootPath + '/Vendor/EnquiryEntry.aspx?OptionID=' + sParam1 + '&pRowID=' + sParam2);
                break;
        case 'OfferNAV' :      //PO Nav
            window.open(jRootPath + '/PreSales/ProductOffer/ProductOfferNav.aspx?OptionID=301007000&param=&OpenMode=1&POTypes=900011&AlertSearch=' + sParam1 + '');
            break;
        case 'EnquiryNAV' :      //PO Nav
            window.open(jRootPath + '/Buyer/EnquryNav.aspx?OptionID=900060018');
            break;
       case 'ARTICLE_ENTRY': //ARTICLE ENRTY --By Deepak-06 OCT 2015
                window.open(jRootPath+'/Sampling/Article/ArticleEntry.aspx?OptionID=' + sParam1 + '&MainID='+sParam2+'&intMode=' + sParam3 + '&pRowID=' + sParam4 + '');  
        break;
        default:
            window.open(jRootPath + '/Master/General/GenRight.aspx?GenID=' + sMasterType + '&MainID=' + sParam1 + '&pRowID=&GenTypeID=05&OptionID=301085000', 'listCountry', 'toolbar=no, status=yes, scrollbars, width=560, height=400');
    }
    return;
}
function OpenFormParamEx(sURL, sParam, sWin, sSetting, sOpenMode) {
    if (IsBlank(sURL)) return;
    if (sOpenMode == null) sMode = 0;
    if (IsBlank(sWin)) sWin = '_blank';

    if (!IsBlank(sParam)) sURL += '?' + sParam;


    switch (sOpenMode) {
        case 1:
            window.location = sURL;
            break;
        case 2:
            parent.location = sURL;
            break;
        default:             // Open in New Window
            if (IsBlank(sSetting))
                window.open(sURL);
            else window.open(sURL, sWin, sSetting);
            break;
    }
}
function jsSetWindowPosition(iWidth, iHeight, bMove) {
    var iLeft, iTop, oC1WinID = null, oC1WinControl;

    if(iWidth > screen.availWidth) iWidth = screen.availWidth - 10; if(iWidth < 10) iWidth = 10;
    if(iHeight > screen.availHeight) iHeight = screen.availHeight - 10; if(iHeight < 10) iHeight = 10;
    iLeft = (screen.availWidth - iWidth) / 2; if(iLeft < 10) iLeft = 10;
    iTop = (screen.availHeight - iHeight - 60) / 2; if(iTop < 10) iTop = 10;

//    if(!IsBlank(_gsC1Win)) oC1WinID = GetObjectByID(_gsC1Win);

//    if(oC1WinID == null) 
//    {
//        window.open(sUrl, "_blank", "toolbar=no, status=no");     // ;dialogleft:200;dialogtop:200
//        return;
//    }

    window.resizeTo(getInteger(iWidth), getInteger(iHeight));
    if(bMove) window.moveTo(iLeft, iTop);
}
function CloseME() { window.close(); }
function FocusME() { window.focus(); }
// ================================================================================================

// ============= C1 Window ========================================================================
function jsC1Window_Show(sUrl, sTitle, iModal, bStatusBar, bSizeable, iWidth, iHeight, bCenter) { 
    var oC1WinID = null, oC1WinControl;

    if(!IsBlank(_gsC1Win)) oC1WinID = GetObjectByID(_gsC1Win);
     var width = iWidth, height = iHeight;

    if(oC1WinID == null || oC1WinID.control==null) 
    {
        window.open(sUrl, "_blank", "toolbar=no, status=no");     // ;dialogleft:200;dialogtop:200
        return;
    }
    sUrl += (sUrl.indexOf('?') > 0 ? '&' : '?') + '__gsC1Win=' + _gsC1Win;
    oC1WinControl = oC1WinID.control;
    oC1WinControl.setUrl(sUrl);

    if(iModal == 0) oC1WinControl.show();
    else oC1WinControl.showModal(oC1WinID);

    oC1WinControl.set_statusVisible(bStatusBar);
    oC1WinControl.set_text(sTitle);
    oC1WinControl.set_allowResize(bSizeable);

    // Size
    if(iWidth > window.innerWidth) iWidth = window.innerWidth; if(iWidth < 10) iWidth = 10;
    if(iHeight > window.innerHeight) iHeight = window.innerHeight; if(iHeight < 10) iHeight = 10;
    oC1WinControl.resize(getInteger(iWidth), getInteger(iHeight));

    // Center
    iWidth = (window.innerWidth - iWidth) / 2; if(iWidth > window.innerWidth) iWidth = 10; if(iWidth < 10) iWidth = 10;
    iHeight = (window.innerHeight - iHeight - 100) / 2; if(iHeight > window.innerHeight) iHeight = 10; if(iHeight < 10) iHeight = 10;
    oC1WinControl.move(getInteger(iWidth), getInteger(iHeight));

    if(bCenter != undefined && bCenter)        
        oC1WinControl.move(getInteger(window.pageXOffset + ((window.innerWidth - width) / 2)), getInteger(window.pageYOffset + ((window.innerHeight - height) / 4)));
}

function jsC1Window_SetAttribute(sC1Win, sAttribute, sValue) {
    var oC1WinID = null, oC1WinControl, arr, iVal1 = 0, iVal2 = 0, iVal3;
    if(sC1Win != null && !IsBlank(sC1Win)) oC1WinID = GetParentWindowObjectByID(sC1Win);
    if (oC1WinID == null) return;
    oC1WinControl = oC1WinID.control;
    if (oC1WinControl == null) return;

    arr = sValue.split('~');

    switch (sAttribute) {
        case 'size': 
                if(arr.length < 2) return; 
                iVal3 = getInteger(parent.window.innerWidth);
                iVal1 = getInteger(arr[0]); if(iVal1 > iVal3 && iVal3 > 0) iVal1 = iVal3; if(iVal1 < 10) iVal1 = 10;
                iVal3 = getInteger(parent.window.innerHeight);
                if(arr.length > 1) iVal2 = getInteger(arr[1]); if(iVal2 > iVal3 && iVal3 > 0) iVal2 = iVal3; if(iVal2 < 10) iVal2 = 10;
                oC1WinControl.resize(iVal1, iVal2); 
                break;
        case 'center': 
                iVal3 = getInteger(parent.window.innerWidth); iVal1 = window.innerWidth;
                iVal1 = (iVal3 - iVal1) / 2; if(iVal1 > iVal3 && iVal3 > 0) iVal1 = 10; if(iVal1 < 10) iVal1 = 10;
                iVal3 = getInteger(parent.window.innerHeight); iVal2 = window.innerHeight;
                iVal2 = (iVal3 - iVal2 - 100) / 2; if(iVal2 > iVal3 && iVal3 > 0) iVal2 = 10; if(iVal2 < 10) iVal2 = 10;
                oC1WinControl.move(getInteger(iVal1), getInteger(iVal2));
                break;

        case 'position': 
                if(arr.length < 2) return;
                iVal3 = getInteger(oC1WinID.offsetParent.scrollWidth); iVal1 = getInteger(oC1WinID.offsetWidth);
                if(iVal3<1) iVal3 = getInteger(parent.window.innerWidth);
                if(iVal1<1) iVal1 = getInteger(window.innerWidth);

                if(allTrim(arr[0])=='right'){
                    iVal1 = iVal3 - iVal1;  if(iVal1 < 10) iVal1 = 10;
                }
                else if(allTrim(arr[0])=='center'){
                    iVal1 = (iVal3 - iVal1) / 2; if(iVal1 > iVal3 && iVal3 > 0) iVal1 = 10; if(iVal1 < 10) iVal1 = 10;
                }
                else{
                   iVal1 = 10;
                }
                
                iVal3 = getInteger(oC1WinID.offsetParent.scrollHeight); iVal2 = getInteger(oC1WinID.offsetHeight);
                if(iVal3<1) iVal3 = getInteger(parent.window.innerHeight);
                if(iVal2<1) iVal2 = getInteger(window.innerHeight);
                if(allTrim(arr[1])=='bottom'){
                    iVal2 =  (iVal3 - iVal2 - 10); if(iVal2 < 10) iVal2 = 10;
                }
                else if(allTrim(arr[1])=='center'){
                    iVal2 = (iVal3 - iVal2 - 100) / 2; if(iVal2 > iVal3 && iVal3 > 0) iVal2 = 10; if(iVal2 < 10) iVal2 = 10;
                }
                else{
                    iVal2 = 10;
                }
                 oC1WinControl.move(getInteger(iVal1), getInteger(iVal2));
                break;
        case 'title': oC1WinControl.set_text(sValue); break;
        case 'url': oC1WinControl.setUrl(sValue); break;
        default: break;
    }

}

function jsC1Window_Hide(sC1Win) {
    var oC1WinID = null;

    if(sC1Win != null && !IsBlank(sC1Win)) oC1WinID = GetParentWindowObjectByID(sC1Win);
    if(oC1WinID != null) 
        oC1WinID.control.hide();
    else CloseME(); 
}
//---------------------------------------By Deepak 01 Dec 2014----------------------------------->
function jsC1Window_ShowWithOutUrl(C1_WinID,sHTML, sTitle, iModal, bStatusBar, bSizeable, iWidth, iHeight, bCenter) {
    var oC1WinID = null, oC1WinControl;
    if (!IsBlank(_gsC1Win)) oC1WinID = GetObjectByID(C1_WinID);
    var width = iWidth, height = iHeight;

    oC1WinControl = oC1WinID.control;
    if (iModal == 0) oC1WinControl.show();
    else oC1WinControl.showModal(oC1WinID);
    oC1WinControl.set_statusVisible(bStatusBar);
    oC1WinControl.set_text(sTitle);
    oC1WinControl.set_allowResize(bSizeable);
    if (iWidth > window.innerWidth) iWidth = window.innerWidth; if (iWidth < 10) iWidth = 10;
    if (iHeight > window.innerHeight) iHeight = window.innerHeight; if (iHeight < 10) iHeight = 10;
    oC1WinControl.resize(getInteger(iWidth), getInteger(iHeight));
    iWidth = (window.innerWidth - iWidth) / 2; if (iWidth > window.innerWidth) iWidth = 10; if (iWidth < 10) iWidth = 10;
    iHeight = (window.innerHeight - iHeight - 100) / 2; if (iHeight > window.innerHeight) iHeight = 10; if (iHeight < 10) iHeight = 10;
    oC1WinControl.move(getInteger(iWidth), getInteger(iHeight));
    if(bCenter)        
        oC1WinControl.move(getInteger(window.pageXOffset + ((window.innerWidth - width) / 2)), getInteger(window.pageYOffset + ((window.innerHeight - height) / 4)));
}
//---------------------------------------By Deepak 01 Dec 2014----------------------------------->
// ================================================================================================

//============ Compare Functions ==================================================================
// ------------Compare Values --------------------------------
 function CompareValuesByID(sTxt1, sTxt2) { 
    var oTxt1, oTxt2; 
    oTxt1 = GetValueObj(sTxt1); 
    oTxt2 = GetValueObj(sTxt2); 
    if(oTxt1 == null || IsBlank(oTxt1.value) || oTxt2 == null) return;
    oTxt2.style.borderColor = (IsBlank(oTxt2.value) || allTrim(oTxt2.value) != allTrim(oTxt1.value)) ? 'red' : 'silver'; 
 } 
 // -----------------------------------------------------------

 // ----------- Compare Numeric Values ------------------------
 function CompareNumValuesByID(sTxt1, sTxt2) { 
    var oTxt1, oTxt2; 
    oTxt1 = GetValueObj(sTxt1); 
    oTxt2 = GetValueObj(sTxt2);
    if(oTxt2 != null) oTxt2.value = getNumeric(oTxt2.value);
    if(oTxt1 == null || getNumeric(oTxt1.value) == 0 || oTxt2 == null) return;
    oTxt2.style.borderColor = (getNumeric(oTxt2.value) == 0 || getNumeric(oTxt2.value) != getNumeric(oTxt1.value)) ? 'red' : 'silver'; 
 } 
 // -----------------------------------------------------------
 
 // ----------- Compute %age ----------------------------------
 function ComputePageByID(sTxt1, sTxt2, sPage2) { 
    var iVal1 = 0, iVal2 = 0, iPage = 0; 

    iVal1 = getNumeric(GetValueByID(sTxt1)); 
    iVal2 = getNumeric(GetValueByID(sTxt2)); 
    SetValueByID(sTxt2, '', iVal2); 

    iPage = 0;
    if(iVal1 > 0 && iVal2 > 0) iPage = (iVal2 * 100) / iVal1;
    iPage = Math.round(iPage * 100) / 100;

    SetValueByID(sPage2, '', iPage); 

 } 
 // -----------------------------------------------------------
//=================================================================================================

// ============= Collapsible Panel ================================================================
function ShowTreeByID(jTreeID, jReverse) {
    var jShow, iLength;

    iLength = getInteger(GetValueByID('hd' + jTreeID + '_Length'));

    jShow = GetDisplayStyleByID('ex' + jTreeID + '');
    SetDisplayStyleByID('ex' + jTreeID + '', iLength, !jShow);
    if (jReverse) {
        SetDisplayStyleByID('ex' + jTreeID + 'Not', iLength, jShow);
    }

    // Expand / Collapse Image
    SetAttributeByID('exImg' + jTreeID, 'img', 'src', jRootPath + '/sysImages/' + (jShow ? 'plus.gif' : 'minus.gif'));
    SetAttributeByID('exImg' + jTreeID, 'img', 'title', (jShow ? 'Expand' : 'Collapse'));

    // Maximize / Minimize Icon
    SetValueByID('exMM' + jTreeID, 'html', (jShow ? '&#9633;' : '_'));
    SetAttributeByID('exMM' + jTreeID, '', 'fontFamily', 'Arial');
    SetAttributeByID('exMM' + jTreeID, '', 'title', (jShow ? 'Maximize' : 'Minimize'));

    // Maximize / Minimize Image
    SetAttributeByID('exImgMM' + jTreeID, 'img', 'src', jRootPath + '/sysImages/' + (jShow ? 'maximize.gif' : 'minimize.gif'));
    SetAttributeByID('exImgMM' + jTreeID, 'img', 'title', (jShow ? 'Maximize' : 'Minimize'));

    // Save User Preferences 
    if (AjaxObj != null && AjaxObj.SaveFormConfig != null)
        AjaxObj.SaveFormConfig(jFormID, jTreeID, (jShow ? 1 : 2));
}
function SetDisplayStyleByID(sElement, iLength, Show) {
    var oElement, iDisp;

    SetAttributeByID(sElement, '', 'display', (Show ? '' : 'none'));
    for (iDisp = 0; iDisp < iLength; iDisp++) {
        SetAttributeByID(sElement + "_" + iDisp, '', 'display', (Show ? '' : 'none'));
    }
}
function GetDisplayStyleByID(sElement) // True - if Expanded; False - if Collapsed
{
    var oElement = GetObjectByID(sElement);
    if (oElement == null) oElement = GetObjectByID(sElement + "_0");
    if (oElement == null) return true;
    return (oElement.style.display == '');
}
// ================================================================================================

// ======== Tab View Related - added by Mohit on 06 dec. 2014 to support Tab View on Entry Page ===

var exHdrList = [];
var exHdrString = '';

function SetTabViewConfig(jFormID, btn, isC1Menu)
{
    isTabView = (isTabView ? false : true);
    // Save User Preferences
    if (AjaxObj != null && AjaxObj.SaveTabConfig != null)
        AjaxObj.SaveTabConfig(jFormID, (isTabView ? 1:0));
    
    var tablistContainer = document.getElementsByClassName('tablistContainer');
    var tablist = document.getElementsByClassName('tablist');
    
    if(isTabView){
        //save classic view setting before going on Tab View
        SaveClassicViewSetting();   
             
        //display tabview
            ResetTabs();
    }
    else        
        RestoreClassicView();  

    // Show/Hide all tablist on a page
    for(var i = 0; i < tablist.length; i++)
        tablist[i].style.display = (isTabView?'':'none');

    // Show/Hide all tablist Container div on a page     
    for(var i = 0; i < tablistContainer.length; i++)
        tablistContainer[i].setAttribute('style',(isTabView?'':'border:0; margin:0; padding:0;'));
    
    //if btn is C1Menu
    if(isC1Menu != undefined && isC1Menu)
    {
        var nodes = document.getElementsByClassName('C1TextNode');
        for(var i=0; i<nodes.length; i++)
            if(nodes[i].innerHTML == 'Classic View' || nodes[i].innerHTML == 'Tab View')
            {
                nodes[i].innerHTML = (!isTabView ? 'Tab View':'Classic View');
                nodes[i].parentNode.className = 'C1Link';
            }        
    }
    else
        btn.value = (!isTabView ? 'Tab View':'Classic View');
}

function MakeMeSelected(anchId, tableId){
    if(anchId == undefined || anchId == null || anchId == '' || tableId == undefined || tableId == null || tableId == '') return false;                                       
     
    var tabList = document.getElementById(anchId).parentElement.parentElement.getElementsByClassName('selectedTab');

    //hide all tables
    for(var i = 0; i < document.getElementById(tableId).parentElement.children.length; i++)
       SetAttributeByID(document.getElementById(tableId).parentElement.children[i].id,'','display','none');    
        
    //remove previous tab selection
    for(var i = 0; i < tabList.length; i++)
        tabList[i].className = '';  
            
    document.getElementById(anchId).className = 'selectedTab'; //make tab selected        
    SetAttributeByID(tableId,'','display',''); //display selected table
    //SetValueByID('hdSelectedTab','',tableId);    
    var selectedTabs = document.getElementsByClassName('selectedTab');
    var temp = '';
    for(var i = 0; i < selectedTabs.length; i++)
    {
          temp += selectedTabs[i].id + '|';
    }
    SetValueByID('hdSelectedTab','',temp);
} 

//show tabs and make tab selected
function ResetTabs(jSelectedId){
    if(!isTabView) return;

    var tablist = document.getElementsByClassName('tablist');
    var tabSelected = false;

    var exHdrs = exHdrString.split('|');

    // make tabs visible if corresponding exHdr[table] is visible
    for(var i = 0; i < exHdrList.length; i++)
        SetAttributeByID(exHdrList[i].id + '_a','','display',exHdrs[i].split('~')[1]);           
    
    var tablistContainer = document.getElementsByClassName('tablistContainer');    

    // make tab selected if id given
    if(jSelectedId != undefined && jSelectedId != '' )
    {
        var ids = jSelectedId.split('|');
        for(var i = 0; i < ids.length - 1; i++)
        {
            MakeMeSelected(ids[i],ids[i].substring(0,ids[i].length - 2));
        }
    } 
    else   //make first tab selected of all tablist on page
        for(var k = 0; k < tablistContainer.length; k++)
        {
            tabSelected = false;
            var tables = getElementsStartsWithId('exHdr','table',tablistContainer[k]);
            for(var m = 0; m < tables.length; m++)
            {
                if(tabSelected == true)  break;
                for(var n = 0; n < exHdrList.length; n++)            
                    if (tables[m].id == exHdrList[n].id && exHdrs[n].split('~')[1] == '')
                    {                    
                         if(!tabSelected && exHdrs[n].split('~')[1] == '') {
                            MakeMeSelected(exHdrList[n].id + '_a', exHdrList[n].id);
                            tabSelected = true;
                            break;
                        }
                    }            
            }
        }
    
    SetDisplayStyle(document.getElementsByClassName('exHdrbtnSave'),true); //display all save button for each Tab if applicable
    SetDisplayStyle(document.getElementsByClassName('scrollBtnContainer'),true); //display border
    
    //show hide scroll buttons for all tablist
    for(var j = 0; j < tablist.length; j++)
        setTimeoutScrollBtn(tablist[j].firstElementChild.id);    
}
function ResetExHdrString(Id, Show){
    var i = exHdrString.substring(0,exHdrString.indexOf(Id) + Id.length).length + 1;
    exHdrString = exHdrString.substring(0,i) + (Show?'':'none') + exHdrString.substring(exHdrString.substring(i,exHdrString.length).indexOf('|') + i,exHdrString.length);
}
function HideAllTabs(){
    var tabs = getElementsStartsWithId('exHdr','a');
    for(var i = 0; i < tabs.length; i++)
        SetAttributeByID(tabs[i].id,'','display','none');
}
function RestoreClassicView() {
    var exHdrs = exHdrString.split('|');
    SetDisplayStyle(document.getElementsByClassName('exHdrbtnSave'),false);   // hide all save buttons
    SetDisplayStyle(document.getElementsByClassName('scrollBtnContainer'),false); // hide all scroll buttons
    
    for (var i = 0; i < exHdrList.length; i++) 
        SetAttributeByID(exHdrList[i].id,'','display', exHdrs[i].split('~')[1]);
}
function SaveClassicViewSetting(jExcludeTables){    
    var temp = [];
    if(exHdrList.length < 1)
        exHdrList = getElementsStartsWithId('exHdr','table'); // Get all collapsible tables on page

    //Remove jExcluedTables from exHdrList
    if(jExcludeTables != undefined && jExcludeTables != null && jExcludeTables != '')
    {
        var excludeList = [];
        var push = true;
        excludeList = jExcludeTables.split('|');    
        for(var i=0; i < exHdrList.length; i++)
        {
            push = true;
            for(var j=0; j < excludeList.length; j++)            
                if(exHdrList[i].id == excludeList[j])
                    push = false;
            if (push)
                temp.push(exHdrList[i]);
        }
        exHdrList = temp;
    }       

    exHdrString = '';
    for(var i = 0; i < exHdrList.length; i++)
        exHdrString += exHdrList[i].id + '~' + GetAttributeByID(exHdrList[i].id,'','display') + '|';    
}
//----- Tab Scrolling -----------------------------------------------
var mouseDown = 0;
document.body.onmousedown = function() { 
    mouseDown = 1;
}
document.body.onmouseup = function() {
    mouseDown = 0;
}
function scrollTab(ULid, scroll){
    var ul = document.getElementById(ULid);    
    if(scroll == 'left')
    {    
        if (ul.offsetLeft < 0)        
            ul.style.left = ul.offsetLeft + (ul.offsetLeft < -100?100:(ul.offsetLeft*-1)) + 'px';             
    }     
    else
    {
        var tdWidth = ul.parentElement.offsetWidth;
        var offsetRight = CalcTabOffSetWidth(ULid) + ul.offsetLeft ;
        offsetRight = offsetRight + 4;        
        if(offsetRight > tdWidth)        
            ul.style.left = (ul.offsetLeft - ((offsetRight - tdWidth) > 100 ? 100:(offsetRight - tdWidth))) + 'px';       
    }      
}
function setTimeoutScrollBtn(ULid) {
  setTimeout(function() { ShowHideScrollBtn(ULid); },10);
}
function ShowHideScrollBtn(ULid){
    var ul = document.getElementById(ULid);
    var tdWidth = ul.parentElement.offsetWidth;
    var show = (CalcTabOffSetWidth(ULid) > tdWidth?true:false);
    SetDisplayStyle(ul.parentElement.parentElement.nextElementSibling.getElementsByTagName('span'),show);         
}
function CalcTabOffSetWidth(Ulid)
{
    var offsetWidth = 0;
    var ul = document.getElementById(Ulid);
    var childs = ul.children;
    for(var i = 0 ; i < childs.length; i++)
    {
        offsetWidth += childs[i].offsetWidth;
    }
    return offsetWidth;
}

//-------------------------------------------------------------------
// ================================================================================================

// ============= HTC Related ======================================================================
//-----  Defaults  --------------------------------------------------
var TABLE_SELECTED_COLOR = "lightYellow";
var TABLE_SELECTED_FORECOLOR = "black";
var TABLE_UNSELECTED_COLOR = "white";
var TABLE_UNSELECTED_FORECOLOR = "black";
var TABLE_GRID_COLOR = "White";
var TABLE_HEADING_COLOR = "#e2e2e2";
var TABLE_HEADING_FORECOLOR = "black";
var TABLE_FOOTER_COLOR = "#f6f6f6";
var TABLE_FOOTER_FORECOLOR = "black";
var TABLE_CURSOR = "pointer";
var TABLE_BORDER = "solid 1px silver";
//--------------------------------------------------------------------

//----- Common FX ----------------------------------------------------
function SetDefault(sValue, sDefault) {
    if (sValue != undefined && sValue != null && !IsBlank(sValue)) return sValue;
    return sDefault;
}
//--------------------------------------------------------------------

//----- Format Cell --------------------------------------------------
function jsTableSetCellFormat(oCell, sFontWeight, sFontSize, sAlign, sVAlign, sWidth) {
    if (oCell == undefined || oCell == null) return;

    sFontWeight = SetDefault(sFontWeight, "normal");
    sFontSize = SetDefault(sFontSize, "xx-small");
    sAlign = SetDefault(sAlign, "left");
    sVAlign = SetDefault(sVAlign, "top");

    if (sFontWeight != undefined && sFontWeight != null && !IsBlank(sFontWeight))
        oCell.style.fontWeight = sFontWeight;

    if (sFontSize != undefined && sFontSize != null && !IsBlank(sFontSize))
        oCell.style.fontSize = sFontSize;

    if (sAlign != undefined && sAlign != null && !IsBlank(sAlign))
        oCell.align = sAlign;

    if (sVAlign != undefined && sVAlign != null && !IsBlank(sVAlign))
        oCell.vAlign = sVAlign;

    if (sWidth != undefined && sWidth != null && !IsBlank(sWidth))
        oCell.width = sWidth;

}
function jsTableSetCellBorder(oCell, iLeft, iRight, iTop, iBottom) {
    if (oCell == undefined || oCell == null) return;

    if (iLeft != undefined && iLeft != null && getNumeric(iLeft) > 0)
        oCell.style.borderLeft = TABLE_BORDER;

    if (iRight != undefined && iRight != null && getNumeric(iRight) > 0)
        oCell.style.borderRight = TABLE_BORDER;

    if (iTop != undefined && iTop != null && getNumeric(iTop) > 0)
        oCell.style.borderTop = "solid "+ getNumeric(iTop) +"px silver";

    if (iBottom != undefined && iBottom != null && getNumeric(iBottom) > 0)
        oCell.style.borderBottom = TABLE_BORDER;

}
//--------------------------------------------------------------------

//----- Clear Rows ---------------------------------------------------
function jsTableSelectRow(oTable, iIndex, iFirstDataRow, msSelectedColor, msSelectedForeColor, msUnselectedColor, msUnselectedForeColor) {
    if (oTable == undefined || oTable == null) return;

    var iRow, iCol, iRows, iCols;

    iRows = oTable.rows.length;
    iIndex = getNumeric(iIndex);

    msSelectedColor = SetDefault(msSelectedColor, TABLE_SELECTED_COLOR);
    msSelectedForeColor = SetDefault(msSelectedForeColor, TABLE_SELECTED_FORECOLOR);
    msUnselectedColor = SetDefault(msUnselectedColor, TABLE_UNSELECTED_COLOR);
    msUnselectedForeColor = SetDefault(msUnselectedForeColor, TABLE_UNSELECTED_FORECOLOR);

    // if (iIndex < getNumeric(iFirstDataRow) || iIndex >= iRows) return;

    for (iRow = getNumeric(iFirstDataRow); iRow < iRows; iRow++) {
        // try {
        oTable.rows[iRow].style.backgroundColor = ((iRow == iIndex) ? msSelectedColor : msUnselectedColor);
        oTable.rows[iRow].style.color = ((iRow == iIndex) ? msSelectedForeColor : msUnselectedForeColor);
        // }
        //        catch(e) { }
    }
}
//--------------------------------------------------------------------

//----- Clear Rows ---------------------------------------------------
function jsTableRemoveRows(oTable) {
    if (oTable == undefined || oTable == null) return;
    while (oTable.rows.length > 0)
    { oTable.deleteRow(0); }
}
function jsTableClearRows(oRow, iStart) {
    if (oRow == undefined || oRow == null) return;
    if (iStart == undefined || oTR == null) iStart = 1;
    var i;
    while (oRow.cells.length >= iStart)
    { oRow.deleteCell(0); }
}
//--------------------------------------------------------------------
// ================================================================================================

// ============= Object Related====================================================================
//-----  Get Object  -------------------------------------------------
function GetObjectByID(sObj) {
    if (IsBlank(sObj)) return null;
    return document.getElementById(sObj);
}
function GetParentObjectByID(sObj) {
    if (IsBlank(sObj) || parent == null || parent.window == null || parent.window.opener == null || parent.window.opener.document == null) return null;
    return parent.window.opener.document.getElementById(sObj);
}
function GetParentWindowObjectByID(sObj) {
    if (IsBlank(sObj) || parent == null || parent.document == null) return null;
    return parent.document.getElementById(sObj);
}
function GetObjectByClass(sObj) {
    if (IsBlank(sObj)) return null;
    return document.getElementsByClassName(sObj);
}
//--------------------------------------------------------------------

//-----  Get Object Value --------------------------------------------
function GetValueByID(sObj, sType) { return jsGetValueByID(GetObjectByID(sObj), sType); }
function GetParentValueByID(sObj, sType) { return jsGetValueByID(GetParentObjectByID(sObj), sType); }
function GetParentWindowValueByID(sObj, sType) { return jsGetValueByID(GetParentWindowObjectByID(sObj), sType); }
function jsGetValueByID(oObj, sType) {
    switch (sType) {
        case 'chk': return ((oObj == null) ? false : oObj.checked); break;
        case 'nchk': return ((oObj == null || !oObj.checked) ? 0 : 1); break;
        case 'cbo': return ((oObj == null || oObj.selectedIndex < 0) ? '' : oObj.options[oObj.selectedIndex].text); break;
        case 'vcbo': return ((oObj == null || oObj.selectedIndex < 0) ? '' : oObj.options[oObj.selectedIndex].value); break;
        case 'cboidx': return ((oObj == null) ? -1 : getInteger(oObj.selectedIndex)); break;
        case 'html': return ((oObj == null) ? false : oObj.innerHTML); break;
        default: return ((oObj == null) ? '' : oObj.value); break;
    }
    return '';
}
//--------------------------------------------------------------------

//-----  Set Object Value --------------------------------------------
function SetValueByID(sObj, sType, sValue) { jsSetValueByID(GetObjectByID(sObj), sType, sValue); }
function SetParentValueByID(sObj, sType, sValue) { jsSetValueByID(GetParentObjectByID(sObj), sType, sValue); }
function SetParentWindowValueByID(sObj, sType, sValue) { jsSetValueByID(GetParentWindowObjectByID(sObj), sType, sValue); }
function jsSetValueByID(oObj, sType, sValue) {
    if (oObj == null) return;
    switch (sType) {
        case 'chk': oObj.checked = sValue; break;
        case 'nchk': oObj.checked = ((getNumeric(sValue) > 0) ? true : false); break;
        case 'html': oObj.innerHTML = sValue; break;
        case 'cboidx': oObj.selectedIndex = getNumeric(sValue); break;
        default: oObj.value = sValue; break;
    }
}
//--------------------------------------------------------------------

//-----  Get Object Attribute ----------------------------------------
function GetAttributeByID(sObj, sType, sAttribute) { return jsGetAttributeByID(GetObjectByID(sObj), sType, sAttribute); }
function GetParentAttributeByID(sObj, sType, sAttribute) { return jsGetAttributeByID(GetParentObjectByID(sObj), sType, sAttribute); }
function GetParentWindowAttributeByID(sObj, sType, sAttribute) { return jsGetAttributeByID(GetParentWindowObjectByID(sObj), sType, sAttribute); }
function jsGetAttributeByID(oObj, sType, sAttribute) {
    if (oObj == null) return '';

    switch (sAttribute) {
        case 'disabled': return oObj.disabled; break;
        case 'readOnly': return oObj.readOnly; break;
        case 'visibility': return oObj.style.visibility; break;
        case 'display': return oObj.style.display; break;
        case 'backgroundColor': return oObj.style.backgroundColor; break;
        case 'borderColor': return oObj.style.borderColor; break;
        case 'innerWidth': return oObj.innerWidth; break;
        case 'fontWeight': return oObj.style.fontWeight; break;
        case 'innerHeight': return oObj.innerHeight; break;
        case 'onClick': return oObj.onclick; break;
        case 'onChange': return oObj.onchange; break;
        case 'onBlur': return oObj.onblur; break;
        case 'className': return oObj.className; break;
        case 'href': return oObj.href; break;
        case 'src': return oObj.src; break;
    }
    return null;
}
//--------------------------------------------------------------------

//-----  Set Object Attribute ----------------------------------------
function SetAttributeByID(sObj, sType, sAttribute, sValue) { jsSetAttributeByID(GetObjectByID(sObj), sType, sAttribute, sValue); }
function SetParentAttributeByID(sObj, sType, sAttribute, sValue) { jsSetAttributeByID(GetParentObjectByID(sObj), sType, sAttribute, sValue); }
function SetParentWindowAttributeByID(sObj, sType, sAttribute, sValue) { jsSetAttributeByID(GetParentWindowObjectByID(sObj), sType, sAttribute, sValue); }
function jsSetAttributeByID(oObj, sType, sAttribute, sValue) {
    if (oObj == null) return;

    switch (sAttribute) {
        case 'disabled': oObj.disabled = sValue; break;
        case 'readOnly': oObj.readOnly = sValue; break;
        case 'visibility': oObj.style.visibility = sValue; break;
        case 'display': oObj.style.display = sValue; break;
        case 'src': oObj.src = sValue; break;
        case 'href': oObj.href = sValue; break;
        case 'alt': oObj.alt = sValue; break;
        case 'title': oObj.title = sValue; break;
        case 'color': oObj.style.color = sValue; break;
        case 'backgroundColor': oObj.style.backgroundColor = sValue; break;
        case 'borderColor': oObj.style.borderColor = sValue; break;
        case 'fontFamily': oObj.style.fontFamily = sValue; break;
        case 'fontWeight': oObj.style.fontWeight = sValue; break;
        case 'click': oObj.click(); break;
        case 'focus': oObj.focus(); break;
        case 'select': oObj.select(); break;
        case 'textDecoration': oObj.style.textDecoration = sValue; break;
        case 'onClick': oObj.onclick = sValue; break;
        case 'onChange': oObj.onchange = sValue; break;
        case 'onBlur': oObj.onblur = sValue; break;
        case 'className': oObj.className = sValue; break;
        case 'cursor': oObj.style.cursor = sValue; break;
        case 'placeholder': oObj.placehoder = sValue; break;
        default: break;
    }
}
//--------------------------------------------------------------------

//------ Get Objects By Id Starts with - added by Mohit on 8 Dec. 2014
function getElementsStartsWithId(id, tagName, elementSearchInside ) {
    var tag = '*';
    if (tagName != null && allTrim(tagName) != '' )
        tag = tagName;
    var Container = (elementSearchInside != null && elementSearchInside != '') ? elementSearchInside:document.body;
    var children = Container.getElementsByTagName(tag);
    var elements = [], child;
    for (var i = 0, length = children.length; i < length; i++) {
        child = children[i];
        if (child.id.substr(0, id.length) == id)
            elements.push(child);
    }
    return elements;
}
//--------------------------------------------------------------------

//-----  Set Object Value --------------------------------------------
function CheckTextFieldByID(sObj, sLabel) {
	if(IsBlank(GetValueByID(sObj))) {
		alert("Please specify " + sLabel);
        SetAttributeByID(sObj, '', 'focus','');
		return false;
    }
    return true;
}
function SetComboBoxByID(sCombo, sHiddenID, sHiddenDs) {
    var sVal, oCbo;

    oCbo = GetObjectByID(sCombo);
    if (oCbo == null || oCbo.selectedIndex < 0) return;
    
    sHiddenID = SetDefault(sHiddenID, '');
    if(!IsBlank(sHiddenID)) SetValueByID(sHiddenID, '', oCbo.value);

    sHiddenDs = SetDefault(sHiddenDs, '');
    if(!IsBlank(sHiddenDs)) SetValueByID(sHiddenDs, '', oCbo.options[oCbo.selectedIndex].text);
}
function SetCheckBoxByID(sObj) {
    var oObj = GetObjectByID(sObj);
    if (oObj == null) return;
    oObj.checked = !oObj.checked;
}
function SetCheckBoxByID(sObj, sHiddenID, IsLabel) {
    var oObj = GetObjectByID(sObj);
    if (oObj == null) return;
    sHiddenID = SetDefault(sHiddenID, '');
    if(IsLabel) oObj.checked = !oObj.checked;
    SetValueByID(sHiddenID, '', (oObj.checked ? 1 : 0));
}
function SetCheckBoxByClass(sCheckbox, jIdx) {
    var oCheckbox = GetObjectByClass(sCheckbox);
    if (oCheckbox == null) return;
    if (oCheckbox[jIdx] != null) oCheckbox = oCheckbox[jIdx];
    oCheckbox.checked = true;
}
function SetRadioLabelByID(sRadio, sHidden, sSelectedValue) {
    SetValueByID(sRadio + '_' + sSelectedValue, 'chk', true);
    SetValueByID(sHidden, '', sSelectedValue);
}
function SetDateOnCheckByID(sDate, sChk, jDtFormat) {
    if(IsBlank(sDate) || IsBlank(sChk)) return;

    var IsChecked = GetValueByID(sChk,'chk');
    var sVal = (IsChecked ? GetSystemDateV5(jDtFormat) : "");
    SetValueByID(sDate,'', sVal);
    SetAttributeByID(sDate,'', 'focus', '');
}
function SetCheckbobOnDateChangeByID(sDate, sChk, jDtFormat) {
    if(IsBlank(sDate) || IsBlank(sChk)) return;
    
    var oTxt = GetObjectByID(sDate);
    if(oTxt == null) return;

    if(jDtFormat < 1){ Date_Validating(oTxt);}
    else{checkDate(oTxt, jDtFormat, 0);}

    SetValueByID(sChk,'chk', !IsBlank(oTxt.value));
}
//--------------------------------------------------------------------

//-----  Check Object Data -------------------------------------------
function CheckEmailByID(sObj, format) { return checkEmail(GetObjectByID(sObj),format); }
function checkEmail(obj,format) {
	var s, emailRegEx, IsOkay = false;
	if(obj == null) return false;
	if(obj.type != 'text' && obj.type != 'textarea') return false;
	if(format==1 && IsBlank(obj.value) ) return true; // Optional

	// emailRegEx = /^([a-zA-Z0-9_\.\-])+\@(([a-zA-Z0-9\-])+\.)+([a-zA-Z0-9]{2,4})+$/;
	emailRegEx = /^([a-zA-Z0-9_\.\-\+])+\@(([a-zA-Z0-9\-])+\.)+([a-zA-Z0-9]{2,4})+$/;

	s = obj.value;
    IsOkay = s.match(emailRegEx);
    
    if(IsOkay) return true;
	
    switch (format) {
		    case 3:                 // Mandatory - Show Message
		            alert("Invalid Email Address");
			        obj.focus();
                    return false;

		    case 1:                 // Optional - Show Warning
			        obj.style.color = ( IsOkay ? '' : 'red' );
                    return false;
		}
}

function CheckWebURLByID(sObj, format) { return checkWebURL(GetObjectByID(sObj),format); }
function checkWebURL(obj,format) {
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

function CheckURLByID(sObj) { return checkURL(GetObjectByID(sObj)); }
function checkURL(s) {
	a = s.match(/([-\w]+\.)+\w+/g);
	// a = s.match(/\w{2,}:\/{2}([-\w]+\.)+\w+\S*/g);
	return a != null && a.length;
}

function CheckPhoneByID(sObj, format) { return checkPhone(GetObjectByID(sObj),format); }
function checkPhone(obj,format) {
	return;
}
//--------------------------------------------------------------------

//-----  Swap Object Data --------------------------------------------
function SwapValueByID(sObj, sType, m, n) {
    var mVal, nVal;
    mVal = GetValueByID(sObj + "_" + m, sType);
    nVal = GetValueByID(sObj + "_" + n, sType);
    SetValueByID(sObj + "_" + m, sType, nVal);
    SetValueByID(sObj + "_" + n, sType, mVal);
}

function SwapAttributeByID(sObj, sType, sAttribute, m, n) {
    var mVal, nVal;
    mVal = GetAttributeByID(sObj + "_" + m, sType, sAttribute);
    nVal = GetAttributeByID(sObj + "_" + n, sType, sAttribute);

    SetAttributeByID(sObj + "_" + m, sType, sAttribute, nVal);
    SetAttributeByID(sObj + "_" + n, sType, sAttribute, mVal);
}

function SwapComboByID(sObj, m, n) {
    var mVal, nVal;
    mVal = GetValueByID('spn' + sObj + '_' + m, 'html');
    nVal = GetValueByID('spn' + sObj + '_' + n, 'html');
    mVal = strTrans(mVal, sObj + '_' + m, sObj + '_' + n);
    nVal = strTrans(nVal, sObj + '_' + n, sObj + '_' + m);
    SetValueByID('spn' + sObj + '_' + m, 'html', nVal);
    SetValueByID('spn' + sObj + '_' + n, 'html', mVal);

    SwapAttributeByID('spn' + sObj, 'html', 'visibility', m, n);
    SwapValueByID('hd' + sObj, '', m, n);
    SetValueByID('cbo' + sObj + '_' + m, '', GetValueByID('hd' + sObj + '_' + m));
    SetValueByID('cbo' + sObj + '_' + n, '', GetValueByID('hd' + sObj + '_' + n));
}
//--------------------------------------------------------------------

//-----  Get Object Array Value --------------------------------------
function CalcArrayTotalByID(sObj, iLength) {
    var i, sTotal = 0;
    if (IsBlank(sObj)) return sTotal;
    if (iLength == undefined || iLength < 0) return sTotal;

    for (i = 0; i < iLength; i++) {
        sTotal += getNumeric(GetValueByID(sObj + "_" + i));
    }
    return sTotal;
}

function CalcArrayTotalExByID(sObj, sChk, iLength, iChkType)         //iChkType=0~Remove|1~Include
    {
        var i, iTotal = 0;
        if (IsBlank(sObj) || IsBlank(sChk)) return iTotal;
        if (iLength == undefined || iLength < 0) return iTotal;
        if (iChkType == undefined || iChkType == null) iChkType = 1;
        
        for (i = 0; i < iLength; i++) {
            if(GetValueByID(sChk + "_" + i,'nchk') == iChkType)
                iTotal += getNumeric(GetValueByID(sObj + "_" + i));
        }
        return iTotal;
    }
//--------------------------------------------------------------------

//-----  Set Object Array Value --------------------------------------
function CheckedId(sObj, sType, sValue, EnabledOnly) {
        debugger;
            var i, oObj, sVal;
            if (IsBlank(sObj)) return;   
            if (EnabledOnly == undefined || EnabledOnly == null) EnabledOnly = false;
            var oObj = document.forms[0].chkRemove;
            var val = oObj.length;
            for (i = 0; i < ((oObj.length == undefined) ? 1 : oObj.length); i++) {
                sVal = sObj;       
                if (oObj == null) continue;
                if (EnabledOnly && oObj.disabled) continue;
                if (val == undefined){
                     oObj.checked =sValue;
                }
                else{
                    oObj[i].checked = sValue; 
                }
            }
        }
function SetArrayNValueByID(sObj, sType, sValue, sArrayLength, EnabledOnly) {
    var iLength = 0;
    iLength = getInteger(GetValueByID(sArrayLength));
    return SetArrayValueByID(sObj, sType, sValue, iLength, EnabledOnly);
}
function SetArrayValueByID(sObj, sType, sValue, iLength, EnabledOnly) {
    var i, oObj, sVal;
    if (IsBlank(sObj)) return;
    if (iLength == undefined || iLength < 0) iLength = 0;
    if (EnabledOnly == undefined || EnabledOnly == null) EnabledOnly = false;

    for (i = 0; i < ((iLength < 1) ? 1 : iLength); i++) {
        sVal = sObj; if (iLength > 0) sVal += "_" + i;
        oObj = GetObjectByID(sVal);
        if (oObj == null) continue;

        switch (sType) {
            case 'chk':
                if (EnabledOnly && oObj.disabled) continue;
                oObj.checked = sValue; break;
            case 'nchk':
                if (EnabledOnly && oObj.disabled) continue;
                oObj.checked = (getNumeric(sValue) > 0 ? true : false);
                break;
            case 'html': oObj.innerHTML = sValue; break;
            default:
                if (EnabledOnly && (oObj.disabled || oObj.readOnly)) continue;
                oObj.value = sValue; break;
        }
    }
}
//--------------------------------------------------------------------

//-----  Set Object Array Attribute ----------------------------------
function SetArrayAttributeByID(sObj, sType, sAttribute, sValue, iLength) {
    var i;
    if (IsBlank(sObj)) return;
    if (iLength == undefined || iLength < 0) return;

    for (i = 0; i < ((iLength < 1) ? 1 : iLength); i++) {
        SetAttributeByID(sObj + "_" + i, sType, sAttribute, sValue);
    }
}
//--------------------------------------------------------------------

//-----  Check Array of Object  --------------------------------------
function CheckArrayValueByID(sObj, sType, iLength, EnabledOnly) {
    var i, oObj, sVal;
    if (IsBlank(sObj)) return;
    if (iLength == undefined || iLength < 0) iLength = 0;

    for (i = 0; i < ((iLength < 1) ? 1 : iLength); i++) {
        sVal = sObj; if (iLength > 0) sChk += "_" + I;
        oObj = GetObjectByID(sVal);
        if (oObj == null) continue;

        switch (sType) {
            case 'chk':
            case 'nchk':
                if (oObj.checked) return true; break;
            case 'html': if (!IsBlank(oObj.innerHTML)) return true; break;
            default:
                if (!IsBlank(oObj.value)) return true; break;
        }
    }
}
//--------------------------------------------------------------------
// ================================================================================================

// ============= Object Related====================================================================
//-----  Fill Radio List Text ----------------------------------------
function jsBuildRadioListString(sRdlName, sRdlString, jSelectedID, jMode, jWidth, jShow, jClass, jOnChange, jOrientation, iSaveDsPos) {
    var i, sHTML = '', sVal;
    var aItemList, aElement;
    aItemList = sRdlString.split("|");

    jClass = SetDefault(jClass, "");
    if (jOrientation == undefined || jOrientation == null) jOrientation = false;
    if (iSaveDsPos == undefined || iSaveDsPos == null) iSaveDsPos = 0;
    iSaveDsPos = getInteger(iSaveDsPos);

    jOnChange = SetDefault(jOnChange, "");
    if (IsBlank(jOnChange)) jOnChange = "javascript:SetRadioLabelByID('rd" + sRdlName + "','hd" + sRdlName + "','##VALUE##')";
     
    sHTML += "<table name='rdl" + sRdlName + "' id='rdl" + sRdlName + "' class='questext2 " + jClass + "' cellpadding='1' cellspacing='0' "
	        + " style='width:" + ((jWidth == '') ? "100%" : jWidth) + "; " + (jShow ? "" : "visibility:hidden;") + " background-Color: transparent;' "
	        + ">";
    if (jOrientation) sHTML += "<tr>";
    for (i = 0; i < aItemList.length; i++) {
        aElement = aItemList[i].split("~");
        if (aElement.length < 2 || IsBlank(aElement[0]) || IsBlank(aElement[1])) continue;

        if (!jOrientation) sHTML += "<tr>";

        sVal = strTrans(jOnChange, "##VALUE##", "" + aElement[1] + "");
        sHTML += "<td nowrap width='1%' align='right' valign='middle'>";
        sHTML += "<input type='radio' id='rd" + sRdlName + "_" + aElement[1] + "' name='rd" + sRdlName + "' "
                + " value='" + aElement[1] + "' " + ((allTrim(aElement[1]) == jSelectedID) ? " checked " : "") + " "
                + " onclick=" + sVal + " " + ((jMode > 0) ? "" : " disabled ") + " />";
        sHTML += "</td>";
        sHTML += "<td align='left' valign='middle'>";
        sHTML += "<a class='questext' id='anc" + sRdlName + "_" + aElement[1] + "' name='anc" + sRdlName + "' "
                + " href=" + sVal + " " + ((jMode > 0) ? "" : " disabled ") + " >" + aElement[0] + "</a>&nbsp;";

        if(iSaveDsPos > 1 && aElement.length > 2){
            sHTML += "<input type ='hidden' id='hdRdDs" + sRdlName + "_" + aElement[1] + "' name='hdRdDs" + sRdlName + "_" + aElement[1] + "' value='" + aElement[iSaveDsPos] + "' />";
        }

        sHTML += "</td>";
        if (!jOrientation) sHTML += "</tr>";
    }
    if (jOrientation) sHTML += "</tr>";
    sHTML += "</table>";
    sHTML += "<input type='hidden' name='hd" + sRdlName + "' id='hd" + sRdlName + "' value='" + jSelectedID + "' />";

    return sHTML;
}
// -------------------------------------------------------------------

//-----  Fill Compbo From Text ---------------------------------------
function jsBuildComboString(sCboName, sCboString, jSelectedID, jMode, jWidth, jShow, jOnChange, jsClass, jsDisplayStyle) {
    var i, jComboString = '', sDisplayStyle='';
    var aItemList, aElement;

    jsClass = SetDefault(jsClass, "InputNoBorder questext2");
    aItemList = sCboString.split("|");

    if(jShow && jsDisplayStyle!= null && jsDisplayStyle != undefined){sDisplayStyle = jsDisplayStyle;}
    else if(!jShow){sDisplayStyle = "visibility:hidden;"; };
    

    jComboString += "<select name='" + sCboName + "' id='" + sCboName + "' class='" + jsClass + "' " + (jOnChange == "" ? "" : jOnChange) + " "
	        + " style='width:" + ((jWidth == '') ? "100%" : jWidth) + "; " + sDisplayStyle + " background-Color: transparent;' "
	        + ((jMode > 0 && aItemList.length > 1) ? "" : " disabled") + ">";

    for (i = 0; i < aItemList.length; i++) {
        aElement = aItemList[i].split("~");
        if (aElement.length > 0 && !IsBlank(aElement[0])) {
            jComboString += "<option value='" + aElement[1] + "' " + ((aElement[1] == jSelectedID) ? " selected " : "") + ">" + aElement[0] + "</option>";
        }
    }

    jComboString += "</select>";

    return jComboString;
}
// -------------------------------------------------------------------

 //-------------------------to calculate order Qty is Divisibale to Master QTy
    function CalcMasterQty(jCalledFrom) {
        var intRemainder = 0, jMQty;
        //jMQty = getNumeric(GetValueByID('txtOrderQty')) / getNumeric(GetValueByID('txtOQty'));
        intRemainder = (getNumeric(GetValueByID('txtOrderQty')) % getNumeric(GetValueByID('txtOQty')))
        if (!intRemainder == 0)
            alert('Order Qty is not divisible to Master Qty. '+ intRemainder +' Remaining to pack  ')
    }

//-----  Fill Compbo From Array --------------------------------------
function BuildComboString(sCboName, xArray, jSelectedID, jMode, jWidth, jShow, jOnChange, jAddFeedTxtName, jAddFeedTxtValue, jFeedTextShow) {
    var i, jComboString = '';

    jComboString += "<select name='" + sCboName + "' id='" + sCboName + "' class='InputNoBorder questext2' " + (jOnChange == "" ? "" : jOnChange) + " "
	        + " style='width:" + ((jWidth == '') ? "100%" : jWidth) + "; " + (jShow ? "" : "visibility:hidden;") + " background-Color: transparent;' "
	        + ((jMode > 0 && xArray.length > 1) ? "" : " disabled ") + ">"
    for (i = 0; i < xArray.length; i++) {
        jComboString += "<option value='" + xArray[i].id + "' " + ((xArray[i].id == jSelectedID) ? " selected " : "") + ">" + xArray[i].ds + "</option>";
    }
    if (jFeedTextShow) {
        jComboString += "<option value='' " + ((jSelectedID == "" && getInteger(jAddFeedTxtValue) > 0) ? " selected " : "") + ">Other</option>";
    }
    jComboString += "</select>"

    jComboString += " <input type='text' id='" + jAddFeedTxtName + "' name='" + jAddFeedTxtName + "' maxlength='10' "
        + " value='" + getInteger(jAddFeedTxtValue) + "' " + ((jMode > 0) ? "onblur='checkNumeric(this,0)'" : "readOnly") + " "
        + " class='InputBorder questext2' style='width:40px;Text-Align:right;" + ((jFeedTextShow && jAddFeedTxtName != null && jAddFeedTxtName != "" && jSelectedID == "" && getInteger(jAddFeedTxtValue) > 0) ? "" : "display:none;") + "' />"

    return jComboString;
}

function FillComboFromArray(sCBO, xArray, sHD, sNoneItem, sFeedText) {
    var i, j, oCBO, oHD;
   
    sNoneItem = SetDefault(sNoneItem, '');
    sFeedText = SetDefault(sFeedText, '');
    if (IsBlank(sCBO)) return;

    oCBO = GetObjectByID(sCBO);
    if (oCBO == null) return;

    // Clear Combo
    for (i = oCBO.options.length; i >= 0; i--)
    { oCBO.options[i] = null; }

    j = 0;
    // Add None Item
	if(!IsBlank(sNoneItem)){ 
        oCBO.options[j] = new Option(sNoneItem);
        oCBO.options[j].value = ""; 
        j++;
    }
    // Fill Combo
    for (i = 0; i < xArray.length; i++) {
        oCBO.options[j] = new Option(xArray[i].ds);
        oCBO.options[j].value = xArray[i].id;
        j++;
    }

    oCBO.value = GetValueByID(sHD);

    if(!IsBlank(sFeedText)){ 
        oCBO.options[j] = new Option('Other');
        oCBO.options[j].value = ""; 
        if(IsBlank(GetValueByID(sHD)) && getInteger(GetValueByID(sFeedText)) > 0 ) oCBO.selectedIndex = j;
    }
    if(oCBO.options.length > 0 && oCBO.selectedIndex < 0) 
        oCBO.selectedIndex = 0;
}

    function FillComboStringByID(sCBO, sValue, shd, sNoneItem)
    {
        var i, arrVal, arrVal1, oCBO;
        shd = SetDefault(shd, '');
        sNoneItem = SetDefault(sNoneItem, '');
        if (IsBlank(sCBO)) return;

        oCBO = GetObjectByID(sCBO);
        if (oCBO == null) return;

        // Clear Combo
        for (i = oCBO.options.length; i >= 0; i--)
        { oCBO.options[i] = null; }
        
        j = 0;
        // Add None Item
	    if(!IsBlank(sNoneItem)){ 
            oCBO.options[j] = new Option(sNoneItem);
            oCBO.options[j].value = ""; 
            j++;
        }

        arrVal = sValue.split('|');
        for (i=0;i<arrVal.length;i++)
        {
            arrVal1= arrVal[i].split('~')
            if(arrVal1.length< 2 || IsBlank(arrVal1[0])) continue;
            oCBO.options[j] = new Option(arrVal1[0]);	
            oCBO.options[j].value = allTrim(arrVal1[1]);
            j++;
        }

		if(!IsBlank(shd)) oCBO.value = allTrim(GetValueByID(shd));
        if(oCBO.length > 0 && oCBO.selectedIndex < 0)
            oCBO.selectedIndex = 0;
    }
    function ResetSelection(hdControlID,txtControlID) {    
        SetValueByID(hdControlID, '', '');
        SetValueByID(txtControlID, '', '');
        return;
    }

// -------------------------------------------------------------------

//-----  Go To Page --------------------------------------------------
//function GoToPageByIDV1(jPgNo, jTotalPages, sBtn, SearchText) {
//    var jSelectedPage = 0, jTotalPages, jPageSize = 10, jParam, jSearchString = '';

//    sBtn = SetDefault(sBtn, "btnPageReload");
//    SearchText = SetDefault(SearchText, "");
//    jSelectedPage = getNumeric(GetValueByID('hdSelectedPage'));
//    jPageSize = getNumeric(GetValueByID('hdPageSize'));

//    jParam = jSelectedPage + '|' + jTotalPages + '|' + jPageSize + '|' + SearchText + '|' + sBtn;

//    if (jPgNo != 0) jSelectedPage += jPgNo;
//    else {		                    // Show Modal Dialog to ask
//        var jRtnVal = '';
//        if (BrowserDetect.browser == 'Safari') {
//            window.open(jRootPath + "/Helps/GoToPage.aspx?ParamString=" + jParam + "", "windGo2Page", "toolbar=no, status=no");     // ;dialogleft:200;dialogtop:200
//            return;
//        }

//        jRtnVal = window.showModalDialog(jRootPath + "/Helps/GoToPage.aspx?ParamString=" + jParam + "", "windGo2Page", 'dialogWidth:350px;dialogHeight:' + ((SearchText != null) ? 200 : 180) + 'px');     // ;dialogleft:200;dialogtop:200
//        if (jRtnVal == null) return;

//        arrRtn = jRtnVal.split('|');

//        jSelectedPage = getNumeric(arrRtn[0]);
//        if (arrRtn.length > 1) jPageSize = getNumeric(arrRtn[1]);
//        if (arrRtn.length > 2) jSearchString = arrRtn[2];
//    }

//    if (jSelectedPage < 0) jSelectedPage = 0;
//    if (jSelectedPage >= jTotalPages) jSelectedPage = jTotalPages - 1;
//    SetValueByID('hdSelectedPage', '', jSelectedPage);

//    if (jPageSize < 0) jPageSize = getNumeric(GetValueByID('hdPageSize'));
//    SetValueByID('hdPageSize', '', jPageSize);

//    SetValueByID('hdSearchPageForString', '', jSearchString);
//    SetAttributeByID(sBtn, '', 'click', '');
//}
// -------------------------------------------------------------------

//-----  Go To Page By C1 Window -------------------------------------
function GoToPageByID(jPgNo, jTotalPages, sBtn, SearchText) {
    var jSelectedPage = 0, jTotalPages, jPageSize = 10, jParam, jSearchString = '';

    _gsC1Win = SetDefault(_gsC1Win, "");
    sBtn = SetDefault(sBtn, "btnPageReload");
    SearchText = SetDefault(SearchText, "");
    jSelectedPage = getNumeric(GetValueByID('hdSelectedPage'));
    jPageSize = getNumeric(GetValueByID('hdPageSize'));

    jParam = jSelectedPage + '|' + jTotalPages + '|' + jPageSize + '|' + SearchText + '|' + sBtn;

    if (jPgNo == 0) {
        jsC1Window_Show(jRootPath + "/Helps/GoToPage.aspx?ParamString=" + jParam + "", 'Go To Page...', 1, false, false, 360, ((SearchText != null) ? 200 : 180));
        return;
    }

    // Navigate to Previous or Next Page
    jSelectedPage += jPgNo;

    if (jSelectedPage < 0) jSelectedPage = 0;
    if (jSelectedPage >= jTotalPages) jSelectedPage = jTotalPages - 1;
    SetValueByID('hdSelectedPage', '', jSelectedPage);

    if (jPageSize < 0) jPageSize = getNumeric(GetValueByID('hdPageSize'));
    SetValueByID('hdPageSize', '', jPageSize);

    SetValueByID('hdSearchPageForString', '', jSearchString);
    SetAttributeByID(sBtn, '', 'click', '');
}
// -------------------------------------------------------------------
// ================================================================================================

function fxTextArea(sTxt, iLen, bMode, iRow) {
    var oTxt;
    
    if(IsBlank(sTxt)) return;
    
    oTxt = GetObjectByID(sTxt);
    if(oTxt == null) return;

    oTxt.rows = ( (bMode) ? iRow : 1);
    if(!bMode && !oTxt.readOnly) return CheckTextAreaLength(oTxt,iLen);
}
