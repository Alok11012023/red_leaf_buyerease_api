// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_POCommitment = null;
var Claims_POCommitment_Cols = 0;
var Claims_POCommitment_Heading_Rows = 0;
var Claims_POCommitment_Records = 0;

var Claims_POCommitment_ListIndex = -1;
var Claims_POCommitment_Mode = 0;
var Claims_POCommitment_CustomerID = '';
var Claims_POCommitment_VendorID = '';
var Claims_POCommitment_HdrID = '';

function Claims_POCommitment_setVars(iMode, iScreenType, sCustomerID, sVendorID, sHdrID) {
    var sVal;

    Claims_POCommitment_Mode = iMode;
    Claims_POCommitment_CustomerID = sCustomerID;
    Claims_POCommitment_VendorID = sVendorID;
    Claims_POCommitment_HdrID = sHdrID;

    tblClaims_POCommitment = GetObjectByID('Claims_POCommitment_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_POCommitment_IncludeAll' id='chkClaims_POCommitment_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_POCommitment_Include','chk',this.checked,Claims_POCommitment_Records,true) style='visibility:hidden' />";

    if (Claims_POCommitment_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>PO<br />No.†</span>&nbsp;|&nbsp;"; }
    else {
        // PO NO.
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('PONAV','301015000') >PO<br />No.†&nbsp;</a>"
            + "|&nbsp;<a class='AncHomePage' href='javascript:Claims_POCommitment_OpenHelp()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_POCommitment_AddHelpIcon' name='img_Claims_POCommitment_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a PO...' onclick='javascript:Claims_POCommitment_OpenHelp()' />&nbsp;";
    }
    sVal += "|PO<br />Date|Confirm <br>Del. Date|PO<br />Amount|Previous<br />Claim Amount|Balance<br />Amount|Commit<br />Now";
    // ------- Put Heading ---------------------------------------------
    Claims_POCommitment_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_POCommitment_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_POCommitment_ListIndex) return;
    Claims_POCommitment_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_POCommitment, iNewIndex, Claims_POCommitment_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_POCommitment_putHeading(sHeading) {
    if (tblClaims_POCommitment == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_POCommitment.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_POCommitment.insertRow(Claims_POCommitment_Records);
        Claims_POCommitment_Records++;
    }
    Claims_POCommitment_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_POCommitment_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 4 || i == 5 || i == 8) ? "15%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_POCommitment_addItem(sRowID, sPONo, dPODt, dConfirmDelDt, iPOValue, iPreviousClaim, iBalAmount, iCommitNow, sPOID, iSelected) {

    if (tblClaims_POCommitment == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_POCommitment_Cols = 9;

    iRow = Claims_POCommitment_Records;
    objRow = tblClaims_POCommitment.insertRow(iRow);
    Claims_POCommitment_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_POCommitment_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_POCommitment_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_POCommitment_PONo_" + iRow + "' name='hdClaims_POCommitment_PONo_" + iRow + "' value='" + sPONo + "' />"
		            + "<input type='hidden' id='hdClaims_POCommitment_PORowID_" + iRow + "' name='hdClaims_POCommitment_PORowID_" + iRow + "' value='" + sPOID + "' />"
            		+ "<input type='hidden' id='hdClaims_POCommitment_ID_" + iRow + "' name='hdClaims_POCommitment_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkClaims_POCommitment_Include_" + iRow + "' name='chkClaims_POCommitment_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + (Claims_POCommitment_Mode > 0 ? " " : " disabled ") + " />";
                break;

            case 2:         // PO No
                objCell.colSpan = "2";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('BPO','" + sPOID + "') >" + sPONo + "</a>";
                break;

            case 3:         // PO Date 
                sHTML = "<input type='text' id='txtClaims_POCommitment_PODate_" + iRow + "' name='txtClaims_POCommitment_PODate_" + iRow + "' value='" + dPODt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                break;

            case 4:         // Confirm Del. Date
                sHTML = "<input type='text' id='txtClaims_POCommitment_POConfirmDelDate_" + iRow + "' name='txtClaims_POCommitment_POConfirmDelDate_" + iRow + "'  value='" + dConfirmDelDt + "' readonly class='InputNoBorder XXSmall' style='background-color: transparent; width:97%;' />";
                break;

            case 5:         // PO Amt
                sHTML = "<input type='text' id='txtClaims_POCommitment_POAmt_" + iRow + "' name='txtClaims_POCommitment_POAmt_" + iRow + "' value='" + iPOValue + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;

            case 6:         // Previous Claim
                sHTML = "<input type='text' id='txtClaims_POCommitment_Claim_" + iRow + "' name='txtClaims_POCommitment_Claim_" + iRow + "' value='" + iPreviousClaim + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            case 7:         // Balance Amount
                sHTML = "<input type='text' id='txtClaims_POCommitment_Balance_" + iRow + "' name='txtClaims_POCommitment_Balance_" + iRow + "'  value='" + iBalAmount + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;

            case 8:         // Commit Now
                sHTML = "<input type='checkbox' id='chkClaims_POCommitment_CommitNow_" + iRow + "' name='chkClaims_POCommitment_CommitNow_" + iRow + "' " + ((Claims_POCommitment_Mode < 1) ? " disabled " : " onclick='Claims_POCommitment_CommitBalance(this, " + iRow + ")'") + " value='" + sRowID + "') />"
                      + "<input type='text' id='txtClaims_POCommitment_CommitNow_" + iRow + "' name='txtClaims_POCommitment_CommitNow_" + iRow + "' value='" + iCommitNow + "' " + ((Claims_POCommitment_Mode < 1) ? " readonly " : "") + " class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3 || i == 4 || i == 7) ? "15%" : "1%");
        sAlign = ((i == 1) ? "center" : ((i == 0 || i == 5 || i == 6 || i == 8) ? "right" : "left"));


        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_POCommitment_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_POCommitment_Mode > 0 && Claims_POCommitment_Records > Claims_POCommitment_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_POCommitment_IncludeAll', 'chk', 'visibility', sVal);
    Claims_POCommitment_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Open Help ------------------------------------------------------------------------
function Claims_POCommitment_OpenHelp() {
    var sSearchOn = " Hdr.CustomerID='" + Claims_POCommitment_CustomerID + "'";
    sSearchOn += " And Hdr.VendorID ='" + Claims_POCommitment_VendorID + "'";
    jsOpenHelp("992", "hdClaims_POCommitment_AddRowDs", "hdClaims_POCommitment_AddRowID", "btnClaims_POCommitment_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function Claims_POCommitment_HelpSelected() {
    var i, arr, arrVal, sReturnIDs, sPOID, sPONo, dPODt = '', dConfirmDelDt = '', iPOValue = 0, iPreviousClaim = 0, iBalAmount = 0, jVal;
    sPONo = GetValueByID('hdClaims_POCommitment_AddRowDs');
    sReturnIDs = GetValueByID('hdClaims_POCommitment_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdClaims_POCommitment_AddRowID', '', ''); SetValueByID('hdClaims_POCommitment_AddRowDs', '', '');

    sPONo = strTrans(strTrans(sPONo, "'", "&#39;"), '//', '/');
    sReturnIDs = strTrans(sReturnIDs, '//', '/');
    arr = sReturnIDs.split("|");
    sPOID = allTrim(arr[0]);
    if (IsBlank(sPOID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_POCommitment_Heading_Rows; i < Claims_POCommitment_Records; i++) {
        if (allTrim(GetValueByID('hdClaims_POCommitment_PORowID_' + i, "")) == sPOID) {
            Claims_POCommitment_SetIndex(i);
            SetValueByID('chkClaims_POCommitment_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (AjaxObj == null) return;
    jVal = AjaxObj.GetPreviousPOClaimAmount(Claims_POCommitment_HdrID, sPOID);
    if (jVal == null || IsBlank(jVal.value)) return;

    arrVal = jVal.value.split("|");
    if (arrVal.length > 0) iPreviousClaim = arrVal[0];

    if (arr.length > 1 && !IsBlank(arr[1])) dPODt = ConvertDate2String(StringToDateV5(strTrans(arr[1], "//", "/"), 1));
    if (arr.length > 2 && !IsBlank(arr[2])) dConfirmDelDt = ConvertDate2String(StringToDateV5(arr[2], 1));
    if (arr.length > 3) iPOValue = arr[3];

    iBalAmount = iPOValue - iPreviousClaim;

    Claims_POCommitment_addItem('New' + Claims_POCommitment_Records, sPONo, dPODt, dConfirmDelDt, iPOValue, iPreviousClaim, iBalAmount, 0, sPOID, 1);
    // -------------------------------------------------------------------

}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_POCommitment_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_POCommitment_SaveDtl', '', '');

    for (i = Claims_POCommitment_Heading_Rows; i < Claims_POCommitment_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_POCommitment_ID_' + i)
            + '|' + GetValueByID('hdClaims_POCommitment_PORowID_' + i)
            + '|' + GetValueByID('hdClaims_POCommitment_PONo_' + i)
            + '|' + GetValueByID('txtClaims_POCommitment_PODate_' + i)
            + '|' + GetValueByID('txtClaims_POCommitment_POAmt_' + i)
            + '|' + GetValueByID('txtClaims_POCommitment_POConfirmDelDate_' + i)
            + '|' + GetValueByID('txtClaims_POCommitment_Claim_' + i)
            + '|' + GetValueByID('txtClaims_POCommitment_CommitNow_' + i)
            + '|' + (GetValueByID('chkClaims_POCommitment_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_POCommitment_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Calculations ---------------------------------------------------------------------
function Claims_POCommitment_CommitBalance(obj, iRow) {
    var iAmount = 0, iCommitAmount = 0, iClaimAmount, iBalanceAmount=0;
    iClaimAmount = GetValueByID('txtClaimAmt');

    if (obj.checked) {
        for (i = Claims_POCommitment_Heading_Rows; i < Claims_POCommitment_Records; i++) {
            if ((!GetValueByID('chkClaims_POCommitment_Include_' + 1, 'chk')) || i == iRow) continue;
            iCommitAmount += getNumeric(GetValueByID('txtClaims_POCommitment_CommitNow_' + i));
        }

        iBalanceAmount = iClaimAmount - iCommitAmount;

        iAmount = Math.min(iBalanceAmount, getNumeric(GetValueByID("txtClaims_POCommitment_POAmt_" + iRow)));
    }

    SetValueByID("txtClaims_POCommitment_CommitNow_" + iRow, "", iAmount);
}

// --------------------------------------------------------------------------------------

// ================================================================================================