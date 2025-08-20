// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_Adjustment = null;
var Claims_Adjustment_Cols = 0;
var Claims_Adjustment_Heading_Rows = 0;
var Claims_Adjustment_Records = 0;

var Claims_Adjustment_ListIndex = -1;
var Claims_Adjustment_Mode = 0;
var Claims_Adjustment_CustomerID = '';
var Claims_Adjustment_VendorID = '';
var Claims_Adjustment_HdrID = '';

function Claims_Adjustment_setVars(iMode, iScreenType, sCustomerID, sVendorID, sHdrID) {
    var sVal;

    Claims_Adjustment_Mode = iMode;
    Claims_Adjustment_CustomerID = sCustomerID;
    Claims_Adjustment_VendorID = sVendorID;
    Claims_Adjustment_HdrID = sHdrID;

    tblClaims_Adjustment = GetObjectByID('Claims_Adjustment_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_Adjustment_IncludeAll' id='chkClaims_Adjustment_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_Adjustment_Include','chk',this.checked,Claims_Adjustment_Records,true) style='visibility:hidden' />";

    if (Claims_Adjustment_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>Invoice<br />No.†</span>&nbsp;|&nbsp;"; }
    else {
        // INV NO.
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('INVNAV','301031000') >Invoice<br />No.†&nbsp;</a>"
            + "|&nbsp;<a class='AncHomePage' href='javascript:Claims_Adjustment_OpenHelp()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_Adjustment_AddHelpIcon' name='img_Claims_Adjustment_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a Invoice...' onclick='javascript:Claims_Adjustment_OpenHelp()' />&nbsp;";
    }
    sVal += "|Invoice<br />Date|Sailed <br>Out Date|Invoice<br />Amount|Received<br />Till Date|Receipt<br />Date|Previous<br />Claim Amount|Balance<br />Amount|Adjust<br />Now";
    // ------- Put Heading ---------------------------------------------
    Claims_Adjustment_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_Adjustment_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_Adjustment_ListIndex) return;
    Claims_Adjustment_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_Adjustment, iNewIndex, Claims_Adjustment_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_Adjustment_putHeading(sHeading) {
    if (tblClaims_Adjustment == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_Adjustment.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_Adjustment.insertRow(Claims_Adjustment_Records);
        Claims_Adjustment_Records++;
    }
    Claims_Adjustment_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_Adjustment_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 4 || i == 5 || i == 8 || i == 11) ? "15%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_Adjustment_addItem(sRowID, sInvNo, dInvDt, dSailedDt, iInvoiceValue, iPaid, dPayDt, iPreviousClaim, iBalAmount, iAdjustNow, sInvID, iSelected) {

    if (tblClaims_Adjustment == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_Adjustment_Cols = 11;

    iRow = Claims_Adjustment_Records;
    objRow = tblClaims_Adjustment.insertRow(iRow);
    Claims_Adjustment_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_Adjustment_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_Adjustment_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_Adjustment_InvNo_" + iRow + "' name='hdClaims_Adjustment_InvNo_" + iRow + "' value='" + sInvNo + "' />"
		            + "<input type='hidden' id='hdClaims_Adjustment_InvRowID_" + iRow + "' name='hdClaims_Adjustment_InvRowID_" + iRow + "' value='" + sInvID + "' />"
            		+ "<input type='hidden' id='hdClaims_Adjustment_ID_" + iRow + "' name='hdClaims_Adjustment_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkClaims_Adjustment_Include_" + iRow + "' name='chkClaims_Adjustment_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + (Claims_Adjustment_Mode > 0 ? " onclick='Claims_Adjustment_CalcClaimBalance()' " : " disabled ") + " />";
                break;

            case 2:         // Inv No
                objCell.colSpan = "2";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('INVE','" + sInvID + "') >" + sInvNo + "</a>";
                break;

            case 3:         // Inv Date 
                sHTML = "<input type='text' id='txtClaims_Adjustment_InvDate_" + iRow + "' name='txtClaims_Adjustment_InvDate_" + iRow + "' value='" + dInvDt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                break;
            
            case 4:         // Sail Out Date
                sHTML = "<input type='text' id='txtClaims_Adjustment_InvSailedOutDate_" + iRow + "' name='txtClaims_Adjustment_InvSailedOutDate_" + iRow + "'  value='" + dSailedDt + "' readonly class='InputNoBorder XXSmall' style='background-color: transparent; width:97%;' />";
                break;

            case 5:         // Invoice Amt
                sHTML = "<input type='text' id='txtClaims_Adjustment_InvAmt_" + iRow + "' name='txtClaims_Adjustment_InvAmt_" + iRow + "' value='" + iInvoiceValue + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;

            case 6:         // Receipt Amt
                sHTML = "<input type='text' id='txtClaims_Adjustment_RecpAmt_" + iRow + "' name='txtClaims_Adjustment_RecpAmt_" + iRow + "'  value='" + iPaid + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            case 7:         // Reciept Date
                sHTML = "<input type='text' id='txtClaims_Adjustment_RecpDate_" + iRow + "' name='txtClaims_Adjustment_RecpDate_" + iRow + "' value='" + dPayDt + "' readonly class='InputNoBorder XXSmall' style='background-color: transparent; width:91%;' />";
                break;

            case 8:         // Previous Claim
                sHTML = "<input type='text' id='txtClaims_Adjustment_Claim_" + iRow + "' name='txtClaims_Adjustment_Claim_" + iRow + "' value='" + iPreviousClaim + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            case 9:         // Balance Amount
                sHTML = "<input type='text' id='txtClaims_Adjustment_Balance_" + iRow + "' name='txtClaims_Adjustment_Balance_" + iRow + "'  value='" + iBalAmount + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;

            case 10:         // Adjust Now
                sHTML = "<input type='checkbox' id='chkClaims_Adjustment_AdjustNow_" + iRow + "' name='chkClaims_Adjustment_AdjustNow_" + iRow + "' " + ((Claims_Adjustment_Mode < 1) ? " disabled " : " onclick='Claims_Adjustment_AdjustBalance(this, " + iRow + ")'") + " value='" + sRowID + "') />"
                      + "<input type='text' id='txtClaims_Adjustment_AdjustNow_" + iRow + "' name='txtClaims_Adjustment_AdjustNow_" + iRow + "' value='" + iAdjustNow + "' " + ((Claims_Adjustment_Mode < 1) ? " readonly " : "") + " class='InputNoBorder XXSmall' onchange='Claims_Adjustment_CalcClaimBalance()' style='text-align:right; background-color: transparent;' />";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3 || i == 4 || i == 7 || i == 10) ? "15%" : "1%");
        sAlign = ((i == 1) ? "center" : ((i == 0 || i == 5 || i == 6 || i == 8 || i == 9 || i == 10) ? "right" : "left"));
        
      
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_Adjustment_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_Adjustment_Mode > 0 && Claims_Adjustment_Records > Claims_Adjustment_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_Adjustment_IncludeAll', 'chk', 'visibility', sVal);
    Claims_Adjustment_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Open Help ------------------------------------------------------------------------
function Claims_Adjustment_OpenHelp() {
    var sSearchOn = " Hdr.CustomerID='" + Claims_Adjustment_CustomerID + "'";
    sSearchOn += " And Hdr.VendorID ='" + Claims_Adjustment_VendorID + "'";
    jsOpenHelp("246", "hdClaims_Adjustment_AddRowDs", "hdClaims_Adjustment_AddRowID", "btnClaims_Adjustment_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function Claims_Adjustment_HelpSelected() {
    var i, arr, arrVal, sReturnIDs, sInvID, sInvNo, dInvDt = '', dSailedDt = '', iInvoiceValue = 0, iPaid = 0, dPayDt = '', iPreviousClaim = 0, iBalAmount = 0, jVal;
    sInvNo = GetValueByID('hdClaims_Adjustment_AddRowDs');
    sReturnIDs = GetValueByID('hdClaims_Adjustment_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdClaims_Adjustment_AddRowID', '', ''); SetValueByID('hdClaims_Adjustment_AddRowDs', '', '');

    sInvNo = strTrans(strTrans(sInvNo, "'", "&#39;"), '//', '/');
    sReturnIDs = strTrans(sReturnIDs, '//', '/');
    arr = sReturnIDs.split("|");
    sInvID = allTrim(arr[0]);
    if (IsBlank(sInvID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_Adjustment_Heading_Rows; i < Claims_Adjustment_Records; i++) {
        if (allTrim(GetValueByID('hdClaims_Adjustment_InvRowID_' + i, "")) == sInvID) {
            Claims_Adjustment_SetIndex(i);
            SetValueByID('chkClaims_Adjustment_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (AjaxObj == null) return;
    jVal = AjaxObj.GetPreviousClaimAmount(Claims_Adjustment_HdrID, sInvID);
    if (jVal == null || IsBlank(jVal.value)) return;

    arrVal = jVal.value.split("|");
    if (arrVal.length > 0) iPreviousClaim = arrVal[0];

    if (arr.length > 1 && !IsBlank(arr[1])) dInvDt = ConvertDate2String(StringToDateV5(strTrans(arr[1], "//", "/"), 1));
    if (arr.length > 2 && !IsBlank(arr[2])) dSailedDt = ConvertDate2String(StringToDateV5(arr[2], 1));
    if (arr.length > 3) iInvoiceValue = arr[3];
    if (arr.length > 4) iPaid = getNumeric(arr[4]);
    if (arr.length > 5 && !IsBlank(arr[5])) dPayDt = ConvertDate2String(StringToDateV5(arr[5], 1));

    iBalAmount = iInvoiceValue - iPaid - iPreviousClaim;

    Claims_Adjustment_addItem('New' + Claims_Adjustment_Records, sInvNo, dInvDt, dSailedDt, iInvoiceValue, iPaid, dPayDt, iPreviousClaim, iBalAmount, 0, sInvID, 1);
    // -------------------------------------------------------------------

}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_Adjustment_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_Adjustment_SaveDtl', '', '');

    for (i = Claims_Adjustment_Heading_Rows; i < Claims_Adjustment_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_Adjustment_ID_' + i)
            + '|' + GetValueByID('hdClaims_Adjustment_InvRowID_' + i)
            + '|' + GetValueByID('hdClaims_Adjustment_InvNo_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_InvDate_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_InvAmt_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_RecpAmt_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_RecpDate_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_InvSailedOutDate_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_Claim_' + i)
            + '|' + GetValueByID('txtClaims_Adjustment_AdjustNow_' + i)
            + '|' + (GetValueByID('chkClaims_Adjustment_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_Adjustment_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Calculations ---------------------------------------------------------------------
function Claims_Adjustment_AdjustBalance(obj, iRow) {
    var iAmount = 0;

    if (obj.checked) {
        iAmount = Math.min(getNumeric(GetValueByID("txtBalanceAmt")) + getNumeric(GetValueByID("txtClaims_Adjustment_AdjustNow_" + iRow)), getNumeric(GetValueByID("txtClaims_Adjustment_Balance_" + iRow)));
    }

    SetValueByID("txtClaims_Adjustment_AdjustNow_" + iRow, "", iAmount);
    Claims_Adjustment_CalcClaimBalance();
}

function Claims_Adjustment_CalcClaimBalance() {
    var iClaimAmt, iChqAmt, iOthersAmt, iTotalClaimAmt, iTotalAdjustedAgainstInvoice, iTotalAdjusted;

    iClaimAmt = getNumeric(GetValueByID("txtClaimAmt"));
    iChqAmt = getNumeric(GetValueByID("txtChqAmt"));
    iOthersAmt = getNumeric(GetValueByID("txtOthersAmt"));
    
    SetValueByID("txtClaimAmt", "", iClaimAmt);
    SetValueByID("txtChqAmt", "", iChqAmt);
    SetValueByID("txtOthersAmt", "", iOthersAmt);
    SetValueByID("txtTotalClaimAmt", "", (iClaimAmt + getNumeric(GetValueByID("txtBHClaimAmt"))));

    iTotalAdjustedAgainstInvoice = CalcArrayTotalExByID("txtClaims_Adjustment_AdjustNow", "chkClaims_Adjustment_Include", Claims_Adjustment_Records, 1);
    iTotalAdjusted = iTotalAdjustedAgainstInvoice + iChqAmt + iOthersAmt;
    SetValueByID("txtBalanceAmt", "", (iClaimAmt - iTotalAdjusted));
}

// --------------------------------------------------------------------------------------

// ================================================================================================