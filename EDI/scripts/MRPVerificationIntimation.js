// ============= Constants ========================================================================
//------ Constants ------//
var tblMRPVerification_Email = null;
var MRPVerification_Email_Cols = 0;
var MRPVerification_Email_Heading_Rows = 0;
var MRPVerification_Email_Records = 0;
var MRPVerification_Email_ListIndex = -1;
var MRPVerification_Email_POMRPHdrID = '';
var MRPVerification_Email_HeaderText = '';
var MRPVerification_Email_EmailIDs = '';
var MRPVerification_Email_Called = 0;

function MRPVerification_Email_setVars(iScreenType, POMRPHdrID) {
   
    var sVal, sHelpAnchor, sVal1;
    MRPVerification_Email_POMRPHdrID = POMRPHdrID;
    MRPVerification_Email_Called = 1;
    tblMRPVerification_Email = GetObjectByID('MRPVerificationIntimationTbl');

    // ------- Put Header Message --------------------------------------
    MRPVerification_Email_HeaderText = GetObjectByID('dvHeaderMsg');
    SetAttributeByID('btnSendIntimationNow','','visibility','hidden');
    MRPVerification_Email_HeaderText.innerHTML = "<div class='questext2 Bold' style='padding:6px; background-color:" + TABLE_HEADING_COLOR + "; padding-left:40px; background-position:6px,5px; background-image:url(" + jRootPath + '/sysImages/info.gif' + ");background-repeat:no-repeat;' >Verification Intimation </div>"
    
    // ------- Put Table Heading ---------------------------------------
    sVal = "&nbsp;&nbsp;&nbsp;&nbsp; "
        + "|<input type='checkbox' name='chkMRPVerification_Email_IncludeAll' id='chkMRPVerification_Email_IncludeAll' value='1' onclick=SetArrayValueByID('chkMRPVerification_Email_Include','chk',this.checked,MRPVerification_Email_Records,true) style='visibility:hidden' />"
        + "|<span class='questext2'>&nbsp;Name&nbsp;</span>|<span class='questext2 Bold'>&nbsp;Email Address&nbsp;</span>"; //Caption - Name, Email Address

    sHelpAnchor = "javascript:MRPVerification_Email_AddNewRow(2)"
    sVal += "<img id='img_MRPVerification_Email_AddHelpIcon' name='img_MRPVerification_Email_AddHelpIcon' "
        + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " src='" + jRootPath + "/sysImages/add.gif' alt='Add New' onclick=" + sHelpAnchor + " />"
        + "&nbsp;<a class='questions' href=" + sHelpAnchor + ">Add New</a>;&nbsp;&nbsp;"; //New


    MRPVerification_Email_putHeading(sVal);
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function MRPVerification_Email_SetIndex(iNewIndex) {
    if (iNewIndex == MRPVerification_Email_ListIndex) return;
    MRPVerification_Email_ListIndex = iNewIndex;
    jsTableSelectRow(tblMRPVerification_Email, iNewIndex, MRPVerification_Email_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MRPVerification_Email_putHeading(sHeading) {
    if (tblMRPVerification_Email == null) return;

    var i, iWidth, objRow, objCell, aCells;

        objRow = tblMRPVerification_Email.rows[0];
    if (objRow == undefined) {
        objRow = tblMRPVerification_Email.insertRow(MRPVerification_Email_Records);
        MRPVerification_Email_Records++;
    }
    MRPVerification_Email_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    MRPVerification_Email_Cols = aCells.length;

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

function MRPVerification_Email_addItem(sID, sName, sEmail, iSelected) {
    if (tblMRPVerification_Email == null) return;
    if (!IsBlank(sEmail)) {
        if (MRPVerification_Email_EmailIDs.indexOf('|' + allTrim(sEmail) + '|') >= 0) return;
        MRPVerification_Email_EmailIDs += '|' + allTrim(sEmail) + '|';
    }

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = MRPVerification_Email_Records;
    objRow = tblMRPVerification_Email.insertRow(iRow);
    MRPVerification_Email_Records++;
    MRPVerification_Email_Cols = 4;    

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < MRPVerification_Email_Cols; i++) {
        objCell = objRow.insertCell(i);        

        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - MRPVerification_Email_Heading_Rows + 1) + ".&nbsp;</span>"                    
                    + "<input type='hidden' name='hdMRPVerification_Email_ID_" + iRow + "' id='hdMRPVerification_Email_ID_" + iRow + "' value='" + sID + "' />"                    
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkMRPVerification_Email_Include_" + iRow + "' name='chkMRPVerification_Email_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " />";
                break;

            case 2:             // Name
                sHTML = "<input type=text name='txtMRPVerification_Email_Name_" + iRow + "' id='txtMRPVerification_Email_Name_" + iRow + "' "
                    + " value='" + sName + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:98%;' />";
                break;

            case 3:             // Email
                sHTML = "<input type=text name='txtMRPVerification_Email_EmailID_" + iRow + "' id='txtMRPVerification_Email_EmailID_" + iRow + "' "
                    + " value='" + sEmail + "' onblur=javascript:CheckEmailByID('txtMRPVerification_Email_EmailID_" + iRow + "',1); "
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
    objRow.setAttribute("onclick", "MRPVerification_Email_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    sVal = (MRPVerification_Email_Records > MRPVerification_Email_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkMRPVerification_Email_IncludeAll', 'chk', 'visibility', sVal);

    SetAttributeByID('btnSendIntimationNow', '', 'visibility', 'visible');
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function MRPVerification_Email_AddNewRow(iCalledFrom) {
    MRPVerification_Email_addItem('', '', '', 1);

    MRPVerification_Email_SetIndex(MRPVerification_Email_Records);
    if (iCalledFrom > 0)
        SetAttributeByID('txtMRPVerification_Email_Name_' + (getInteger(MRPVerification_Email_Records) - 1), '', 'focus', '');
}

function jsMRPVerification_Email_Save() {
    var i, sSaveStr = '', sAllKeys = '', sKey = '', sSep = "!~|";
    
    for (i = MRPVerification_Email_Heading_Rows; i < MRPVerification_Email_Records; i++) {
        if (!IsBlank(GetValueByID('txtMRPVerification_Email_EmailID_' + i))) {
            if (GetValueByID('chkMRPVerification_Email_Include_' + i, 'chk') && !CheckEmailByID('txtMRPVerification_Email_EmailID_' + i, 1)) {
                SetAttributeByID('txtMRPVerification_Email_EmailID_' + i, '', 'select', '');
                MRPVerification_Email_SetIndex(i);
                return false;
            }

            sKey = '|' + GetValueByID('txtMRPVerification_Email_EmailID_' + i).toLowerCase() + '|';
            if (GetValueByID('chkMRPVerification_Email_Include_' + i, 'chk') && sAllKeys.indexOf(sKey) >= 0) {
                MRPVerification_Email_SetIndex(i);
                alert(GetValueByID('txtMRPVerification_Email_EmailID_' + i) + ' is duplicate.');
                return false;
            }
            sAllKeys += sKey;
            sSaveStr += ((sSaveStr != '') ? '|~!' : '')                
                + GetValueByID('txtMRPVerification_Email_Name_' + i)
                + sSep + GetValueByID('txtMRPVerification_Email_EmailID_' + i)                
                + sSep + getNumeric(GetValueByID('chkMRPVerification_Email_Include_' + i, 'nchk'));

        } // Check Duplicacy & Save
    } // For

    if (IsBlank(sSaveStr)) { alert('Please specify email id.'); return ""; }
    SetValueByID('hdMRPVirificationEmailList_Save', '', sSaveStr);
    return true;
}

function ShowMRPVerificationEmailBox() {
    var sSaveStr = '', sVal, sVal1;
    if (AjaxObj == null) return;

    SetValueByID('dvSuccessMsg', 'html', '');
    
    jsC1Window_ShowWithOutUrl('C1Window1', '', 'Send Mail ...', 0, false, false, 580, 300);
    
    if (MRPVerification_Email_Called == 1) return false;
    sVal = GetValueByID('hdPOMRPHdrID');
    sVal = MRPEDITranx.MRPVerificationIntimation_SendScript(sVal).value;
    eval(sVal);  
}

function SendMRPVerificationEmail() {
    var sSaveStr = '', sVal, sVal1;
    if (AjaxObj == null) return;

    if (jsMRPVerification_Email_Save() == false)
        return false;

    sVal = GetValueByID('hdPOMRPHdrID');
    sVal1 = GetValueByID('hdMRPVirificationEmailList_Save');

    sVal = MRPEDITranx.SendMRPVerificationIntimation_ViaMail(sVal, sVal1).value;
    
    sVal1 = sVal.split('!');
    SetValueByID('dvSuccessMsg', 'html', "<span style = 'padding:6px; color:"  + (sVal1[1] == 1?"Green":"Red") + "; float:left;'>" + sVal1[0] + "</span>");

}
// ================================================================================================