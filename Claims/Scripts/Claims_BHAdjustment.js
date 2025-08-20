// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_BHAdjustment = null;
var Claims_BHAdjustment_Cols = 0;
var Claims_BHAdjustment_Heading_Rows = 0;
var Claims_BHAdjustment_Records = 0;

var Claims_BHAdjustment_ListIndex = -1;
var Claims_BHAdjustment_Mode = 0;
var Claims_BHAdjustment_CustomerID = '';
var Claims_BHAdjustment_HdrID = '';

function Claims_BHAdjustment_setVars(iMode, iScreenType, sCustomerID, sHdrID) {
    var sVal;

    Claims_BHAdjustment_Mode = iMode;
    Claims_BHAdjustment_CustomerID = sCustomerID;
    Claims_BHAdjustment_HdrID = sHdrID;

    tblClaims_BHAdjustment = GetObjectByID('Claims_BHAdjustment_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_BHAdjustment_IncludeAll' id='chkClaims_BHAdjustment_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_BHAdjustment_Include','chk',this.checked,Claims_BHAdjustment_Records,true) style='visibility:hidden' />";

    if (Claims_BHAdjustment_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>Commission<br />Note No.†&nbsp;</span>|&nbsp;&nbsp;|Date|&nbsp;<span class='questext2'>Invoice<br />No.†&nbsp;</span>"; }
    else {
        // Commission No., Commission Date & Invoice No.
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('DNNAV','301043000') >Commission<br />Note No.†&nbsp;</a>"
            + "|&nbsp;<a class='AncHomePage' href='javascript:Claims_BHAdjustment_OpenHelp()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_BHAdjustment_AddHelpIcon' name='img_Claims_BHAdjustment_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a Commission...' onclick='javascript:Claims_BHAdjustment_OpenHelp()' />&nbsp;"
            + "|Date|&nbsp;<a class=questions href=javascript:jsCallMasterForm('INVNAV','301031000') >Invoice<br />No.†&nbsp;</a>";
    }
    sVal += "|Invoice<br/>Date|Billed<br/>Amount|Received<br/>Till Date|Previous<br/>Claim Amount|Balance Amount|Adjust Now";
    // ------- Put Heading ---------------------------------------------
    Claims_BHAdjustment_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_BHAdjustment_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_BHAdjustment_ListIndex) return;
    Claims_BHAdjustment_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_BHAdjustment, iNewIndex, Claims_BHAdjustment_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_BHAdjustment_putHeading(sHeading) {
    if (tblClaims_BHAdjustment == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_BHAdjustment.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_BHAdjustment.insertRow(Claims_BHAdjustment_Records);
        Claims_BHAdjustment_Records++;
    }
    Claims_BHAdjustment_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_BHAdjustment_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 4 || i == 5 || i == 6 || i == 7) ? "15%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_BHAdjustment_addItem(sRowID, sDNHdrID, sDNNo, dDNDt, sInvHdrID, sInvNo, dInvDt, iDNAmount, iRecdTD, iPreviousClaim, iBalAmount, iAdjustNow, sDNDtlID, iSelected) {

    if (tblClaims_BHAdjustment == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_BHAdjustment_Cols = 11;

    iRow = Claims_BHAdjustment_Records;
    objRow = tblClaims_BHAdjustment.insertRow(iRow);
    Claims_BHAdjustment_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_BHAdjustment_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_BHAdjustment_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_BHAdjustment_DNNo_" + iRow + "' name='hdClaims_BHAdjustment_DNNo_" + iRow + "' value='" + sDNNo + "' />"
		            + "<input type='hidden' id='hdClaims_BHAdjustment_DNHdrID_" + iRow + "' name='hdClaims_BHAdjustment_DNHdrID_" + iRow + "' value='" + sDNHdrID + "' />"
            		+ "<input type='hidden' id='hdClaims_BHAdjustment_InvNo_" + iRow + "' name='hdClaims_BHAdjustment_InvNo_" + iRow + "' value='" + sInvNo + "' />"
		            + "<input type='hidden' id='hdClaims_BHAdjustment_InvHdrID_" + iRow + "' name='hdClaims_BHAdjustment_InvHdrID_" + iRow + "' value='" + sInvHdrID + "' />"
            		+ "<input type='hidden' id='hdClaims_BHAdjustment_DNDtlID_" + iRow + "' name='hdClaims_BHAdjustment_DNDtlID_" + iRow + "' value='" + sDNDtlID + "' />"
                    + "<input type='hidden' id='hdClaims_BHAdjustment_ID_" + iRow + "' name='hdClaims_BHAdjustment_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkClaims_BHAdjustment_Include_" + iRow + "' name='chkClaims_BHAdjustment_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + (Claims_BHAdjustment_Mode > 0 ? " onclick='Claims_BHAdjustment_CalcClaimBalance()' " : " disabled ") + " />";
                break;

            case 2:         // DN No
                objCell.colSpan = "2";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('DEBITNOTE','" + sDNHdrID + "') >" + sDNNo + "</a>";
                break;

            case 3:         // DN Date 
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_DNDate_" + iRow + "' name='txtClaims_BHAdjustment_DNDate_" + iRow + "' value='" + dDNDt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                break;

            case 4:         // Inv No
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('INVE','" + sInvHdrID + "') >" + sInvNo + "</a>";
                break;

            case 5:         // Inv Date 
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_InvDate_" + iRow + "' name='txtClaims_BHAdjustment_InvDate_" + iRow + "' value='" + dInvDt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
                break;

            case 6:         // Commission Amt
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_CommissionAmt_" + iRow + "' name='txtClaims_BHAdjustment_CommissionAmt_" + iRow + "'  value='" + iDNAmount + "' readonly class='InputNoBorder XXSmall' style='background-color: transparent; width:97%;' />";
                break;
                 
            case 7:         // Receipt Amt
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_RecpAmt_" + iRow + "' name='txtClaims_BHAdjustment_RecpAmt_" + iRow + "'  value='" + iRecdTD + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            case 8:         // Cliam Adjusted Previously
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_Claim_" + iRow + "' name='txtClaims_BHAdjustment_Claim_" + iRow + "' value='" + iPreviousClaim + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent;' />";
                break;

            case 9:         // Balance Amount
                sHTML = "<input type='text' id='txtClaims_BHAdjustment_Balance_" + iRow + "' name='txtClaims_BHAdjustment_Balance_" + iRow + "'  value='" + iBalAmount + "' readonly class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;

            case 10:         // Adjust Now
                sHTML = "<input type='checkbox' id='chkClaims_BHAdjustment_AdjustNow_" + iRow + "' name='chkClaims_BHAdjustment_AdjustNow_" + iRow + "' " + ((Claims_BHAdjustment_Mode < 1) ? " disabled " : " onclick='Claims_BHAdjustment_AdjustBalance(this, " + iRow + ")'") + " value='" + sRowID + "') />"
                      + "<input type='text' id='txtClaims_BHAdjustment_AdjustNow_" + iRow + "' name='txtClaims_BHAdjustment_AdjustNow_" + iRow + "' value='" + iAdjustNow + "' " + ((Claims_BHAdjustment_Mode < 1) ? " readonly " : "") + " class='InputNoBorder XXSmall' onchange='Claims_BHAdjustment_CalcClaimBalance()' style='text-align:right; background-color: transparent;' />";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3 || i == 4 || i == 5 || i == 6) ? "15%" : "1%");
        sAlign = ((i == 1) ? "center" : ((i == 0 || i > 5) ? "right" : "left"));
        
      
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_BHAdjustment_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_BHAdjustment_Mode > 0 && Claims_BHAdjustment_Records > Claims_BHAdjustment_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_BHAdjustment_IncludeAll', 'chk', 'visibility', sVal);
    Claims_BHAdjustment_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Open Help ------------------------------------------------------------------------
function Claims_BHAdjustment_OpenHelp() {
    var sSearchOn = " Hdr.CustomerID='" + Claims_BHAdjustment_CustomerID + "'";   
    jsOpenHelp("279", "hdClaims_BHAdjustment_AddRowDs", "hdClaims_BHAdjustment_AddRowID", "btnClaims_BHAdjustment_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function Claims_BHAdjustment_HelpSelected() {
    var i, arr, arrVal, sReturnIDs, sDNDtlID, jVal;
    var sDNHdrID = '', sDNNo = '', dDNDt = '', sInvHdrID = '', sInvNo = '', dInvDt = '', iDNAmount = 0, iRecdTD = 0, iPreviousClaim = 0, iBalAmount = 0 ;
    
    sInvNo = GetValueByID('hdClaims_BHAdjustment_AddRowDs');
    sReturnIDs = GetValueByID('hdClaims_BHAdjustment_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdClaims_BHAdjustment_AddRowID', '', ''); SetValueByID('hdClaims_BHAdjustment_AddRowDs', '', '');

    sInvNo = strTrans(strTrans(sInvNo, "'", "&#39;"), '//', '/');
    sReturnIDs = strTrans(sReturnIDs, '//', '/');
    arr = sReturnIDs.split("|");
    sDNDtlID = allTrim(arr[0]);
    if (IsBlank(sDNDtlID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_BHAdjustment_Heading_Rows; i < Claims_BHAdjustment_Records; i++) {
        if (allTrim(GetValueByID('hdClaims_BHAdjustment_DNDtlID_' + i, "")) == sDNDtlID) {
            Claims_BHAdjustment_SetIndex(i);
            SetValueByID('chkClaims_BHAdjustment_Include_' + i, 'chk', true);
            return false;
        }
    }       //for
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (AjaxObj == null) return;
    jVal = AjaxObj.GetPreviousBHClaimAmount(Claims_BHAdjustment_HdrID, sDNDtlID);
    if (jVal == null || IsBlank(jVal.value)) return;
    arrVal = jVal.value.split("|");

    if (arrVal.length > 0) sDNHdrID = arrVal[0];
    if (arrVal.length > 1) sDNNo = arrVal[1];
    if (arrVal.length > 2) dDNDt = arrVal[2];
    if (arrVal.length > 3) sInvHdrID = arrVal[3];
    if (arrVal.length > 4) sInvNo = arrVal[4];
    if (arrVal.length > 5) dInvDt = arrVal[5];
    if (arrVal.length > 6) iDNAmount = getNumeric(arrVal[6]);
    if (arrVal.length > 7) iRecdTD = getNumeric(arrVal[7]);
    if (arrVal.length > 8) iPreviousClaim = getNumeric(arrVal[8]);
    if (arrVal.length > 9) iBalAmount = getNumeric(arrVal[9]);

    Claims_BHAdjustment_addItem('New' + Claims_BHAdjustment_Records, sDNHdrID, sDNNo, dDNDt, sInvHdrID, sInvNo, dInvDt, iDNAmount, iRecdTD, iPreviousClaim, iBalAmount, 0, sDNDtlID, 1);
    // -------------------------------------------------------------------

}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_BHAdjustment_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_BHAdjustment_SaveDtl', '', '');

    for (i = Claims_BHAdjustment_Heading_Rows; i < Claims_BHAdjustment_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_BHAdjustment_DNDtlID_' + i)
                + '|' + GetValueByID('hdClaims_BHAdjustment_DNHdrID_' + i)
                + '|' + GetValueByID('hdClaims_BHAdjustment_DNNo_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_DNDate_' + i)
                + '|' + GetValueByID('hdClaims_BHAdjustment_InvHdrID_' + i)
                + '|' + GetValueByID('hdClaims_BHAdjustment_InvNo_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_InvDate_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_CommissionAmt_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_RecpAmt_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_Claim_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_Balance_' + i)
                + '|' + GetValueByID('txtClaims_BHAdjustment_AdjustNow_' + i)
                + '|' + (GetValueByID('chkClaims_BHAdjustment_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_BHAdjustment_SaveDtl', '', sSaveStr);
    return true;
}

// --------------------------------------------------------------------------------------

// --- Calculations ---------------------------------------------------------------------
function Claims_BHAdjustment_AdjustBalance(obj, iRow) {
    var iAmount = 0;
    if (obj.checked) {
        iAmount = Math.min(getNumeric(GetValueByID("txtBHBalanceAmt")) + getNumeric(GetValueByID("txtClaims_BHAdjustment_AdjustNow_" + iRow)), getNumeric(GetValueByID("txtClaims_BHAdjustment_Balance_" + iRow)));
    }

    SetValueByID("txtClaims_BHAdjustment_AdjustNow_" + iRow, "", iAmount);
    Claims_BHAdjustment_CalcClaimBalance();
}

function Claims_BHAdjustment_CalcClaimBalance() {
    var iBHClaimAmt, iBHChqAmt, iBHOthersAmt, iTotalAdjustedAgainstInvoice, iTotalAdjusted;

    iBHClaimAmt = getNumeric(GetValueByID("txtBHClaimAmt"));
    iBHChqAmt = getNumeric(GetValueByID("txtBHChqAmt"));
    iBHOthersAmt = getNumeric(GetValueByID("txtBHOthersAmt"));
    
    SetValueByID("txtBHClaimAmt", "", iBHClaimAmt);
    SetValueByID("txtBHChqAmt", "", iBHChqAmt);
    SetValueByID("txtBHOthersAmt", "", iBHOthersAmt);
    SetValueByID("txtTotalClaimAmt", "", (getNumeric(GetValueByID("txtClaimAmt")) + iBHClaimAmt));

    iTotalAdjustedAgainstInvoice = CalcArrayTotalExByID("txtClaims_BHAdjustment_AdjustNow", "chkClaims_BHAdjustment_Include", Claims_BHAdjustment_Records, 1);
    iTotalAdjusted = iTotalAdjustedAgainstInvoice + iBHChqAmt + iBHOthersAmt;
    SetValueByID("txtBHBalanceAmt", "", (iBHClaimAmt - iTotalAdjusted));
}
// --------------------------------------------------------------------------------------

// ================================================================================================