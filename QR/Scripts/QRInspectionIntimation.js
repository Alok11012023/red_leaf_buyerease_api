// ============= Constants ========================================================================
//------ Constants ------//
var tblIntimation_Email = null;
var Intimation_Email_Cols = 0;
var Intimation_Email_Heading_Rows = 0;
var Intimation_Email_Records = 0;
var Intimation_Email_ListIndex = -1;
var Intimation_Email_QRHdrID = '';
var Intimation_Email_VendorAcceptance = 0;
var Intimation_Email_EnableHtmlLink = 0;
var Intimation_Email_VendorID = '';
var Intimation_Email_VendorAddressID = '';
var Intimation_Email_EmailIDs = '';

function Intimation_Email_setVars(sQRHdrID, iScreenType, iVendorAcceptance, iEnableHtmlLink, sVendorID, sVendorAddressID) {
    var sVal, sHelpAnchor;
    tblIntimation_Email = GetObjectByID('Intimation_Email_Table');

    Intimation_Email_QRHdrID = sQRHdrID;
    Intimation_Email_VendorAcceptance = iVendorAcceptance;
    Intimation_Email_EnableHtmlLink = iEnableHtmlLink;

    Intimation_Email_VendorID = sVendorID;
    Intimation_Email_VendorAddressID = sVendorAddressID;    
    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;&nbsp;&nbsp; "
        + "|<input type='checkbox' name='chkIntimation_Email_IncludeAll' id='chkIntimation_Email_IncludeAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_Include','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' />"
        + "|<span class='questext2'>&nbsp;" + sCap_00_82 + "&nbsp;</span>|<span class='questext2 Bold'>&nbsp;" + sCap_00_78 + "&nbsp;</span>";//Caption - Name, Email Address

    sVal += "<br /><span class='questext2'>&nbsp;" + sCap_00_83 + ":&nbsp;</span>&nbsp;";//Add Email
    sHelpAnchor = "javascript:Intimation_Email_AddNewRow(2)"
    sVal += "<img id='img_Intimation_Email_AddHelpIcon' name='img_Intimation_Email_AddHelpIcon' "
        + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " src='" + jRootPath + "/sysImages/add.gif' alt='" + sCap_00_79 + "' onclick=" + sHelpAnchor + " />"
        + "&nbsp;<a class='questions' href=" + sHelpAnchor + ">" + sCap_00_80 + "</a>;&nbsp;&nbsp;";//New

    sHelpAnchor = "javascript:Intimation_Email_AddNewRowViaAjax(1)"
    sVal += "<img id='img_Intimation_Email_AddVendorHelpIcon' name='img_Intimation_Email_AddVendorHelpIcon' "
        + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " src='" + jRootPath + "/sysImages/unread.gif' alt='" + sCap_51_599 + "...' onclick=" + sHelpAnchor + " />"
        + "&nbsp;<a class='questions' href=" + sHelpAnchor + ">" + sCap_00_35 + "</a>;&nbsp;&nbsp;";//Vendor

    sHelpAnchor = "javascript:Intimation_Email_AddNewRowViaAjax(2)"
    sVal += "<img id='img_Intimation_Email_AddPOHelpIcon' name='img_Intimation_Email_AddPOHelpIcon' "
        + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " src='" + jRootPath + "/sysImages/icon_merge.png' alt='" + sCap_51_636 +"...' onclick=" + sHelpAnchor + " />"
        + "&nbsp;<a class='questions' href=" + sHelpAnchor + ">" + sCap_51_635 + "</a>&nbsp;";
    
    sVal += "|<span class='questext2'>&nbsp;" + sCap_51_637 + "&nbsp;<br/>"
        + "<input type='checkbox' name='chkIntimation_Email_LinkAll' id='chkIntimation_Email_LinkAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_Link','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' /></span>";

    sVal += "|<span class='questext2'>&nbsp;" + sCap_51_638 + "&nbsp;<br/>"
        + "<input type='checkbox' name='chkIntimation_Email_ReportAll' id='chkIntimation_Email_ReportAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_Report','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' /></span>";

    if (Intimation_Email_EnableHtmlLink > 0) {
        sVal += "|<span class='questext2'>&nbsp;" + sCap_51_639 + "&nbsp;<br/>"
            + "<input type='checkbox' name='chkIntimation_Email_HtmlLinkAll' id='chkIntimation_Email_HtmlLinkAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_HtmlLink','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' /></span>";
    }
    if (Intimation_Email_VendorAcceptance > 5) {
        sVal += "|<span class='questext2'>&nbsp;Receive Applicable&nbsp;<br/>"
            + "<input type='checkbox' name='chkIntimation_Email_IsRcvApplicableAll' id='chkIntimation_Email_IsRcvApplicableAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_IsRcvApplicable','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' /></span>";
    }
    Intimation_Email_putHeading(sVal);
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Intimation_Email_SetIndex(iNewIndex) {
    if (iNewIndex == Intimation_Email_ListIndex) return;
    Intimation_Email_ListIndex = iNewIndex;
    jsTableSelectRow(tblIntimation_Email, iNewIndex, Intimation_Email_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Intimation_Email_putHeading(sHeading) {
    if (tblIntimation_Email == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblIntimation_Email.rows[0];
    if (objRow == undefined) {
        objRow = tblIntimation_Email.insertRow(Intimation_Email_Records);
        Intimation_Email_Records++;
    }
    Intimation_Email_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Intimation_Email_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (Intimation_Email_VendorAcceptance < 5 && i == 4) objCell.style.display = "none";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3) ? "45%" : "1%");
        jsTableSetCellFormat(objCell, ((i == 3) ? "" : "bold"), "xx-small", ((i == 2 || i == 3) ? "left" : "center"), "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Intimation_Email_addItem(sRowID, sID, sName, sEmail, iRecType, iLink, iReport, iHtmlLink, iSelected, isRcvApplicable) {
    if (tblIntimation_Email == null) return;
    if (!IsBlank(sEmail)) {
        if (Intimation_Email_EmailIDs.indexOf('|' + allTrim(sEmail) + '|') >= 0) return;
        Intimation_Email_EmailIDs += '|' + allTrim(sEmail) + '|';
    }

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Intimation_Email_Records;
    objRow = tblIntimation_Email.insertRow(iRow);
    Intimation_Email_Records++;
    Intimation_Email_Cols = (Intimation_Email_VendorAcceptance > 5?8:7);
    if (IsBlank(sRowID)) sRowID = 'new_' + iRow;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < Intimation_Email_Cols; i++) {
        objCell = objRow.insertCell(i);
        if (i == 6 && Intimation_Email_EnableHtmlLink < 1) continue;

        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Intimation_Email_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' name='hdIntimation_Email_RowID_" + iRow + "' id='hdIntimation_Email_RowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdIntimation_Email_ID_" + iRow + "' id='hdIntimation_Email_ID_" + iRow + "' value='" + sID + "' />"
                    + "<input type='hidden' name='hdIntimation_Email_RecType_" + iRow + "' id='hdIntimation_Email_RecType_" + iRow + "' value='" + iRecType + "' />";
                break;
             
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkIntimation_Email_Include_" + iRow + "' name='chkIntimation_Email_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " />";
                break;
            
            case 2:             // Name
                sHTML = "<input type=text name='txtIntimation_Email_Name_" + iRow + "' id='txtIntimation_Email_Name_" + iRow + "' "
                    + " value='" + sName + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:98%;' />";
                break;
                
            case 3:             // Email
                sHTML = "<input type=text name='txtIntimation_Email_EmailID_" + iRow + "' id='txtIntimation_Email_EmailID_" + iRow + "' "
                    + " value='" + sEmail + "' onblur=javascript:CheckEmailByID('txtIntimation_Email_EmailID_" + iRow + "',1); "
                    + " class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:98%;' />";
                break;

            case 4:             // Link
                if (Intimation_Email_VendorAcceptance < 5) objCell.style.display = "none";
                sHTML = "<input type='checkbox' id='chkIntimation_Email_Link_" + iRow + "' name='chkIntimation_Email_Link_" + iRow + "' "
                    + " value='1' " + ((Intimation_Email_VendorAcceptance > 5 && iLink > 0) ? " checked " : "") + " />";
                break;

            case 5:             // Report
                sHTML = "<input type='checkbox' id='chkIntimation_Email_Report_" + iRow + "' name='chkIntimation_Email_Report_" + iRow + "' "
                    + " value='1' " + ((iReport > 0) ? " checked " : "") + " />";
                break;

            case 6:             // HTML Link
                sHTML = "<input type='checkbox' id='chkIntimation_Email_HtmlLink_" + iRow + "' name='chkIntimation_Email_HtmlLink_" + iRow + "' "
                    + " value='1' " + ((iHtmlLink > 0) ? " checked " : "") + " />";
                break;  
                
            case 7:             // Is receive Applicable
                sHTML = "<input type='checkbox' id='chkIntimation_Email_IsRcvApplicable_" + iRow + "' name='chkIntimation_Email_IsRcvApplicable_" + iRow + "' "
                    + " value='1' " + ((isRcvApplicable > 0) ? " checked " : "") + " />";
                break;  

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2 || i == 3) ? "45%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 2 || i == 3) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Intimation_Email_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    sVal = (Intimation_Email_Records > Intimation_Email_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkIntimation_Email_IncludeAll', 'chk', 'visibility', sVal);
    SetAttributeByID('chkIntimation_Email_LinkAll', 'chk', 'visibility', sVal);
    SetAttributeByID('chkIntimation_Email_ReportAll', 'chk', 'visibility', sVal);
    
    if (Intimation_Email_EnableHtmlLink > 0) { SetAttributeByID('chkIntimation_Email_HtmlLinkAll', 'chk', 'visibility', sVal); }
    if (Intimation_Email_VendorAcceptance > 5) { SetAttributeByID('chkIntimation_Email_IsRcvApplicableAll', 'chk', 'visibility', sVal); }
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Intimation_Email_AddNewRow(iCalledFrom) {
    Intimation_Email_addItem('', '', '', '', 100, 0, 1, 0, 1,1);
   
    Intimation_Email_SetIndex(Intimation_Email_Records);
    if(iCalledFrom > 0)
        SetAttributeByID('txtIntimation_Email_Name_' + (getInteger(Intimation_Email_Records) - 1), '', 'focus', '');
}

function Intimation_Email_AddNewRowViaAjax(iCalledFrom) {           //iCalledFrom = 1~Vandor|2~PO
    if (AjaxObj == null) return;
    var sRtnVal, arr, arrCol, sRowID, sID, sName, sEmail, iRecType, iLink, iReport, iHtmlLink, iSelected, iRcvApplicable;

    // Load EmailID's
    sRtnVal = AjaxObj.LoadDetailsViaAjax(iCalledFrom, Intimation_Email_QRHdrID, Intimation_Email_VendorID, Intimation_Email_VendorAddressID);
    if (sRtnVal == null || sRtnVal.value == null) return;
    if (IsBlank(sRtnVal.value)) return;

    arr = sRtnVal.value.split(")RW(");
    for (i = 0; i < arr.length; i++) {
        arrCol = arr[i].split(")CW(");
        if (arrCol.length < (Intimation_Email_VendorAcceptance>5?10:9) || IsBlank(arrCol[3])) continue;

        sRowID = arrCol[0]; sID = arrCol[1];
        sName = arrCol[2]; sEmail = arrCol[3];
        iRecType = getInteger(arrCol[4]); iLink = getInteger(arrCol[5]);
        iReport = getInteger(arrCol[6]); iHtmlLink = getInteger(arrCol[7]);
        iSelected = getInteger(arrCol[8]);
        iRcvApplicable = getInteger(arrCol[9]);
        Intimation_Email_addItem(sRowID, sID, sName, sEmail, iRecType, iLink, iReport, iHtmlLink, iSelected, iRcvApplicable);
    }
    
    Intimation_Email_SetIndex(Intimation_Email_Records);
    SetAttributeByID('txtIntimation_Email_Name_' + (getInteger(Intimation_Email_Records) - 1), '', 'focus', '');
}

function jsIntimation_Email_Save() {
    var i, sSaveStr = '', sAllKeys = '', sKey = '', sSep = "!~|";

    for (i = Intimation_Email_Heading_Rows; i < Intimation_Email_Records; i++) {
        if (!IsBlank(GetValueByID('txtIntimation_Email_EmailID_' + i))) {
            if (GetValueByID('chkIntimation_Email_Include_' + i, 'chk') && !CheckEmailByID('txtIntimation_Email_EmailID_' + i, 1)) {
                SetAttributeByID('txtIntimation_Email_EmailID_' + i, '', 'select', '');
                Intimation_Email_SetIndex(i);
                return false;
            }

            sKey = '|' + GetValueByID('txtIntimation_Email_EmailID_' + i).toLowerCase() + '|';
            if (GetValueByID('chkIntimation_Email_Include_' + i, 'chk') && sAllKeys.indexOf(sKey) >= 0) {
                Intimation_Email_SetIndex(i);
                alert(GetValueByID('txtIntimation_Email_EmailID_' + i) + ' ' + sCap_51_281 + '');
                return false;
            }
            sAllKeys += sKey;
            sSaveStr += ((sSaveStr != '') ? '|~!' : '')
                + GetValueByID('hdIntimation_Email_RowID_' + i)
                + sSep + GetValueByID('hdIntimation_Email_ID_' + i)
                + sSep + getNumeric(GetValueByID('hdIntimation_Email_RecType_' + i))
                + sSep + GetValueByID('txtIntimation_Email_Name_' + i)
                + sSep + GetValueByID('txtIntimation_Email_EmailID_' + i)
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_Link_' + i, 'nchk'))
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_Report_' + i, 'nchk'))
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_HtmlLink_' + i, 'nchk'))
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_Include_' + i, 'nchk'))
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_IsRcvApplicable_' + i, 'nchk'));
            
        } // Check Duplicacy & Save
    } // For

    if (IsBlank(sSaveStr)) { alert(sCap_51_643); return false; }
    SetValueByID('hdIntimationEmailDtl_Save', '', sSaveStr);
    return true;
}
// ================================================================================================