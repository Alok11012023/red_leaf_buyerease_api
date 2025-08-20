// ============= Constants ========================================================================
//------ Constants ------//
var tblIntimation_Email = null;
var Intimation_Email_Cols = 0;
var Intimation_Email_Heading_Rows = 0;
var Intimation_Email_Records = 0;
var Intimation_Email_ListIndex = -1;
var Intimation_Email_VPOHdrID = '';
var Intimation_Email_VPOTypeID = '';
var Intimation_Email_VendorCaption = '';
var Intimation_Email_VendorCapAbbr = '';
var Intimation_Email_HeaderText = '';
var Intimation_Email_EmailIDs = '';
var Intimation_Email_Called = 0;

function Intimation_Email_setVars(iScreenType) {   
        
    var sVal, sHelpAnchor, sVal1;
    Intimation_Email_VPOHdrID = GetValueByID('hdVPOpRowID');
    Intimation_Email_VPOTypeID = GetValueByID('hdVPOTypeID');
    Intimation_Email_VendorCaption = GetValueByID('hdVenderName');
    Intimation_Email_VendorCapAbbr = GetValueByID('hdVendorAbbr');
    Intimation_Email_Called = 1;
    tblIntimation_Email = GetObjectByID('MRP_Rate_Email_Table');

    // ------- Put Header Message --------------------------------------
    Intimation_Email_HeaderText = GetObjectByID('dvHeaderMsg');
    sVal1 = (Intimation_Email_VPOTypeID == '01' ? 'Materials' : 'Processes');
    if (Intimation_Email_VPOTypeID == "01") {
        Intimation_Email_HeaderText.innerHTML = "<div style='padding:6px; padding-left:40px; background-position:6px,5px; background-image:url(" + jRootPath + '/sysImages/info.gif' + ");background-repeat:no-repeat;' class='yellow' >Some Materials has higher price than MRP or master rate or material order qty is greater than MRP qty. Send list of those Materials to the following recipients. </div>"
    }
    else if (Intimation_Email_VPOTypeID == "11") {
        Intimation_Email_HeaderText.innerHTML = "<div style='padding:6px; padding-left:40px; background-position:6px,5px; background-image:url(" + jRootPath + '/sysImages/info.gif' + ");background-repeat:no-repeat;' class='yellow' >Some Processes has higher price than MRP rate or material order qty is greater than MRP qty. Send list of those Processes to the following recipients. </div>"
    }
    else {
        Intimation_Email_HeaderText.innerHTML = "<div style='padding:6px; padding-left:40px; background-position:6px,5px; background-image:url(" + jRootPath + '/sysImages/info.gif' + ");background-repeat:no-repeat;' class='yellow' >Some Production Activity has higher price than MRP rate. Send list of those Production Activity to the following recipients. </div>"
    }
    // ------- Put Table Heading ---------------------------------------
    sVal = "&nbsp;&nbsp;&nbsp;&nbsp; "
        + "|<input type='checkbox' name='chkIntimation_Email_IncludeAll' id='chkIntimation_Email_IncludeAll' value='1' onclick=SetArrayValueByID('chkIntimation_Email_Include','chk',this.checked,Intimation_Email_Records,true) style='visibility:hidden' />"
        + "|<span class='questext2'>&nbsp;Name&nbsp;</span>|<span class='questext2 Bold'>&nbsp;Email Address&nbsp;</span>"; //Caption - Name, Email Address

    sHelpAnchor = "javascript:Intimation_Email_AddNewRow(2)"
    sVal += "<img id='img_Intimation_Email_AddHelpIcon' name='img_Intimation_Email_AddHelpIcon' "
        + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " src='" + jRootPath + "/sysImages/add.gif' alt='Add New' onclick=" + sHelpAnchor + " />"
        + "&nbsp;<a class='questions' href=" + sHelpAnchor + ">Add New</a>;&nbsp;&nbsp;"; //New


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

        iWidth = ((i == 2 || i == 3) ? "45%" : "1%");
        jsTableSetCellFormat(objCell, ((i == 3) ? "" : "bold"), "xx-small", ((i == 2 || i == 3) ? "left" : "center"), "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function Intimation_Email_addItem(sID, sName, sEmail, iSelected) {
    if (tblIntimation_Email == null) return;
    if (!IsBlank(sEmail)) {
        if (Intimation_Email_EmailIDs.indexOf('|' + allTrim(sEmail) + '|') >= 0) return;
        Intimation_Email_EmailIDs += '|' + allTrim(sEmail) + '|';
    }

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Intimation_Email_Records;
    objRow = tblIntimation_Email.insertRow(iRow);
    Intimation_Email_Records++;
    Intimation_Email_Cols = 4;    

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Intimation_Email_Cols; i++) {
        objCell = objRow.insertCell(i);        

        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Intimation_Email_Heading_Rows + 1) + ".&nbsp;</span>"                    
                    + "<input type='hidden' name='hdIntimation_Email_ID_" + iRow + "' id='hdIntimation_Email_ID_" + iRow + "' value='" + sID + "' />"                    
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

    SetAttributeByID('btnSendIntimationNow', '', 'visibility', 'visible');
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Intimation_Email_AddNewRow(iCalledFrom) {
    Intimation_Email_addItem('', '', '', 1);

    Intimation_Email_SetIndex(Intimation_Email_Records);
    if (iCalledFrom > 0)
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
                alert(GetValueByID('txtIntimation_Email_EmailID_' + i) + ' is duplicate.');
                return false;
            }
            sAllKeys += sKey;
            sSaveStr += ((sSaveStr != '') ? '|~!' : '')                
                + GetValueByID('txtIntimation_Email_Name_' + i)
                + sSep + GetValueByID('txtIntimation_Email_EmailID_' + i)                
                + sSep + getNumeric(GetValueByID('chkIntimation_Email_Include_' + i, 'nchk'));

        } // Check Duplicacy & Save
    } // For

    if (IsBlank(sSaveStr)) { alert('Please specify email id.'); return ""; }
    SetValueByID('hdMRPRateIntimationEmailList_Save', '', sSaveStr);
    return true;
}

function ShowMRPRateEmailBox() {
    var sSaveStr = '', sVal, sVal1;
    if (AjaxObj == null) return;

    SetValueByID('dvSuccessMsg', 'html', '');

    jsC1Window_ShowWithOutUrl('C1Window1', '', 'Send Mail ...', 0, false, false, 580, 300);

    if (Intimation_Email_Called == 1) return false;

    sVal = VPOEntry.MRPRateIntimation_SendScript(GetValueByID('hdVPOpRowID')).value;
    eval(sVal);
}

function SendMRPRateIntimation() {
    var sSaveStr = '', sVal, sVal1;
    if (AjaxObj == null) return;

    if (jsIntimation_Email_Save() == false)
        return false;

    sVal = VPOEntry.SendMRPRateIntimation_ViaMail(Intimation_Email_VendorCapAbbr, Intimation_Email_VendorCaption, Intimation_Email_VPOTypeID, Intimation_Email_VPOHdrID, GetValueByID('hdMRPRateIntimationEmailList_Save')).value;
    sVal1 = sVal.split('!');
    SetValueByID('dvSuccessMsg', 'html', "<span style = 'padding:6px; color:"  + (sVal1[1] == 1?"Green":"Red") + "; float:left;'>" + sVal1[0] + "</span>");

}
// ================================================================================================