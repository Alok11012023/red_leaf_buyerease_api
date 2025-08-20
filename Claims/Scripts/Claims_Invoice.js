// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_Invoice = null;
var Claims_Invoice_Cols = 0;
var Claims_Invoice_Heading_Rows = 0;
var Claims_Invoice_Records = 0;

var Claims_Invoice_ListIndex = -1;
var Claims_Invoice_Mode = 0;
var Claims_Invoice_CustomerID = '';
var Claims_Invoice_VendorID = '';

function Claims_Invoice_setVars(iMode, iScreenType, sCustomerID, sVendorID) {
    var sVal;

    Claims_Invoice_Mode = iMode;
    Claims_Invoice_CustomerID = sCustomerID;
    Claims_Invoice_VendorID = sVendorID;
    tblClaims_Invoice = GetObjectByID('Claims_Invoice_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_Invoice_IncludeAll' id='chkClaims_Invoice_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_Invoice_Include','chk',this.checked,Claims_Invoice_Records,true) style='visibility:hidden' />";

    if (Claims_Invoice_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>Inv No.†</span>&nbsp;|&nbsp;"; }
    else {
        // INV NO.
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('INVNAV','301031000') >Inv No.† &nbsp;</a>"
            + "|&nbsp;<a class='AncHomePage' href='javascript:Claims_Invoice_OpenHelp()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_Invoice_AddHelpIcon' name='img_Claims_Invoice_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a Invoice...' onclick='javascript:Claims_Invoice_OpenHelp()' />&nbsp;";
    }
    sVal += "|&nbsp;Date&nbsp;|&nbsp;Receipt<br/>Amount&nbsp;|&nbsp;Receipt<br/>Date&nbsp;";
    // ------- Put Heading ---------------------------------------------
    Claims_Invoice_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_Invoice_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_Invoice_ListIndex) return;
    Claims_Invoice_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_Invoice, iNewIndex, Claims_Invoice_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_Invoice_putHeading(sHeading) {
    if (tblClaims_Invoice == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_Invoice.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_Invoice.insertRow(Claims_Invoice_Records);
        Claims_Invoice_Records++;
    }
    Claims_Invoice_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_Invoice_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "80%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_Invoice_addItem(sRowID, sInvNo, dInvDt, iPaid, dPayDt, sInvID, iSelected) {
    if (tblClaims_Invoice == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_Invoice_Cols = 6;

    iRow = Claims_Invoice_Records;
    objRow = tblClaims_Invoice.insertRow(iRow);
    Claims_Invoice_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_Invoice_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_Invoice_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_Invoice_InvNo_" + iRow + "' name='hdClaims_Invoice_InvNo_" + iRow + "' value='" + sInvNo + "' />"
		            + "<input type='hidden' id='hdClaims_Invoice_InvRowID_" + iRow + "' name='hdClaims_Invoice_InvRowID_" + iRow + "' value='" + sInvID + "' />"
            		+ "<input type='hidden' id='hdClaims_Invoice_ID_" + iRow + "' name='hdClaims_Invoice_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkClaims_Invoice_Include_" + iRow + "' name='chkClaims_Invoice_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (Claims_Invoice_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Inv No
                objCell.colSpan = "2";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('INVE','" + sInvID + "') >" + sInvNo + "</a>";
                break;

            case 3:             // Inv Date 
                sHTML = "<input type='text' id='txtClaims_Invoice_InvDate_" + iRow + "' name='txtClaims_Invoice_InvDate_" + iRow + "' value='" + dInvDt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;'  />";
                break;

            case 4:             // Reciept Amt
                sHTML = "<input type='text' id='txtClaims_Invoice_RecpAmt_" + iRow + "' name='txtClaims_Invoice_RecpAmt_" + iRow + "'  value='" + iPaid + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;'  />";
                break;

            case 5:             // Reciept Date
                sHTML = "<input type='text' id='txtClaims_Invoice_RecpDate_" + iRow + "' name='txtClaims_Invoice_RecpDate_" + iRow + "' value='" + dPayDt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "30%" : ((i > 2) ? "20%" : "1%"));
        sAlign = ((i == 0 || i == 4) ? "right" : ((i > 1) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_Invoice_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_Invoice_Mode > 0 && Claims_Invoice_Records > Claims_Invoice_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_Invoice_IncludeAll', 'chk', 'visibility', sVal);
    Claims_Invoice_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function Claims_Invoice_OpenHelp() {
    var sSearchOn = '', sCustomerItemRefString = '';

    sCustomerItemRefString = Claims_ItemRef_CustomerItemRefString();
    if (IsBlank(sCustomerItemRefString)) {
        alert("Please select Item Reference");
        return;
    }
    sSearchOn = " Hdr.CustomerID='" + Claims_Invoice_CustomerID + "'";
    sSearchOn += " And Hdr.VendorID ='" + Claims_Invoice_VendorID + "'";
    sSearchOn += " And (PO.CustomerItemRef in(" + sCustomerItemRefString + ") Or It.ItemBriefDescr in(" + sCustomerItemRefString + ") ) ";
    sSearchOn += " And Hdr.status = '20' ";
    jsOpenHelp("244", "hdClaims_Invoice_AddRowDs", "hdClaims_Invoice_AddRowID", "btnClaims_Invoice_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function Claims_Invoice_HelpSelected() {
    var i, arr, sReturnIDs, sInvID, sInvNo, dInvDt = '', iPaid = 0, dPayDt = '';
    sInvNo = GetValueByID('hdClaims_Invoice_AddRowDs');
    sReturnIDs = GetValueByID('hdClaims_Invoice_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdClaims_Invoice_AddRowID', '', ''); SetValueByID('hdClaims_Invoice_AddRowDs', '', '');

    sInvNo = strTrans(strTrans(sInvNo, "'", "&#39;"), '//', '/');
    sReturnIDs = strTrans(sReturnIDs, '//', '/');
    arr = sReturnIDs.split("|");
    sInvID = allTrim(arr[0]);
    if (IsBlank(sInvID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_Invoice_Heading_Rows; i < Claims_Invoice_Records; i++) {
        if (allTrim(GetValueByID('hdClaims_Invoice_InvRowID_' + i, "")) == sInvID) {
            Claims_Invoice_SetIndex(i);
            SetValueByID('chkClaims_Invoice_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (arr.length > 1 && !IsBlank(arr[1])) dInvDt = ConvertDate2String(StringToDateV5(arr[1], 1));
    if (arr.length > 2) iPaid = getNumeric(arr[2]);
    if (arr.length > 3 && !IsBlank(arr[3])) dPayDt = ConvertDate2String(StringToDateV5(arr[3], 1));
    Claims_Invoice_addItem('New' + Claims_Invoice_Records, sInvNo, dInvDt, iPaid, dPayDt, sInvID, 1);
    // -------------------------------------------------------------------

}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_Invoice_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_Invoice_SaveDtl', '', '');

    for (i = Claims_Invoice_Heading_Rows; i < Claims_Invoice_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_Invoice_ID_' + i)
            + '|' + GetValueByID('hdClaims_Invoice_InvRowID_' + i)
            + '|' + GetValueByID('hdClaims_Invoice_InvNo_' + i)
            + '|' + GetValueByID('txtClaims_Invoice_InvDate_' + i)
            + '|' + GetValueByID('txtClaims_Invoice_RecpAmt_' + i)
            + '|' + GetValueByID('txtClaims_Invoice_RecpDate_' + i)
            + '|' + (GetValueByID('chkClaims_Invoice_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_Invoice_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// ================================================================================================