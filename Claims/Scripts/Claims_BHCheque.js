// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_BHCheque = null;
var Claims_BHCheque_Cols = 0;
var Claims_BHCheque_Heading_Rows = 0;
var Claims_BHCheque_Records = 0;

var Claims_BHCheque_ListIndex = -1;
var Claims_BHCheque_Mode = 0;

function Claims_BHCheque_setVars(iMode, iScreenType) {
    var sVal;

    Claims_BHCheque_Mode = iMode;

    tblClaims_BHCheque = GetObjectByID('Claims_BHCheque_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_BHCheque_IncludeAll' id='chkClaims_BHCheque_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_BHCheque_Include','chk',this.checked,Claims_BHCheque_Records,true) style='visibility:hidden' />"
            + "|&nbsp;<span class='questext2'>Cheque No.</span>&nbsp;|&nbsp;";

    if (Claims_BHCheque_Mode > 0) {
        sVal += "<a class='AncHomePage' href='javascript:Claims_BHCheque_ADDNew()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_BHCheque_AddHelpIcon' name='img_Claims_BHCheque_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/add.gif' alt='Add a Cheque...' onclick='javascript:Claims_BHCheque_ADDNew()' />&nbsp;";
    }
    sVal += "|Date|Bank|Amount";
    // ------- Put Heading ---------------------------------------------
    Claims_BHCheque_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_BHCheque_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_BHCheque_ListIndex) return;
    Claims_BHCheque_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_BHCheque, iNewIndex, Claims_BHCheque_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_BHCheque_putHeading(sHeading) {
    if (tblClaims_BHCheque == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_BHCheque.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_BHCheque.insertRow(Claims_BHCheque_Records);
        Claims_BHCheque_Records++;
    }
    Claims_BHCheque_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_BHCheque_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 5) ? "30%" : ((i == 4) ? "20%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_BHCheque_addItem(sRowID, sChqNo, dChqDt, sChqBank, iChqAmt, iSelected) {

    if (tblClaims_BHCheque == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_BHCheque_Cols = 6;

    iRow = Claims_BHCheque_Records;
    objRow = tblClaims_BHCheque.insertRow(iRow);
    Claims_BHCheque_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_BHCheque_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_BHCheque_Heading_Rows + 1) + ".&nbsp;</span>"
                   + "<input type='hidden' id='hdClaims_BHCheque_ID_" + iRow + "' name='hdClaims_BHCheque_ID_" + iRow + "' value='" + sRowID + "'>";
                break;

            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkClaims_BHCheque_Include_" + iRow + "' name='chkClaims_BHCheque_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (Claims_BHCheque_Mode > 0 ? " onclick='Claims_BHCheque_CalcChequeTotal()' " : " disabled ") + " />";
                break;

            case 2:         // Chq No
                objCell.colSpan = "2";
                sHTML = "<input type='text' id='txtClaims_BHCheque_ChqNo_" + iRow + "' name='txtClaims_BHCheque_ChqNo_" + iRow + "' value='" + sChqNo + "' " + ((Claims_BHCheque_Mode > 0) ? "" : " readOnly ") + " class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
		            
                break;

            case 3:         // Chq Dt
                sHTML = JSGetC1DateTextHTML('txtClaims_BHCheque_ChqDt_' + iRow, 'hdClaims_BHCheque_ChqDt_' + iRow, dChqDt, 0, (Claims_BHCheque_Mode > 0), true, iRow, true, '', 'OnMouseOver', 'OnMouseOver', '', '');
                break;
            
            case 4:         // Drawn On Bank
                sHTML = "<input type='text' id='txtClaims_BHCheque_ChqBank_" + iRow + "' name='txtClaims_BHCheque_ChqBank_" + iRow + "'  value='" + sChqBank + "' " + ((Claims_BHCheque_Mode > 0) ? "" : " readOnly ") + " class='InputNoBorder XXSmall' style='background-color: transparent; width:97%;' />";
                break;

            case 5:         // Chq Amt
                sHTML = "<input type='text' id='txtClaims_BHCheque_ChqAmt_" + iRow + "' name='txtClaims_BHCheque_ChqAmt_" + iRow + "' value='" + iChqAmt + "' " + ((Claims_BHCheque_Mode > 0) ? " onblur='Claims_BHCheque_CalcChequeTotal()' " : " readOnly ") + " class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
                break;
           
            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 4) ? "30%" : ((i == 3) ? "20%" : "1%"));
        sAlign = ((i == 1) ? "center" : ((i == 0 || i == 5) ? "right" : "left"));
        
      
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_BHCheque_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_BHCheque_Mode > 0 && Claims_BHCheque_Records > Claims_BHCheque_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_BHCheque_IncludeAll', 'chk', 'visibility', sVal);
    Claims_BHCheque_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Add New Row ----------------------------------------------------------------------
function Claims_BHCheque_ADDNew() {
    Claims_BHCheque_addItem('New' + Claims_BHCheque_Records, '', '', '', 0, 1);

    // --- Focus on New Row ----------------
    Claims_BHCheque_SetIndex(Claims_BHCheque_Records);
    SetAttributeByID('txtClaims_BHCheque_ChqNo_' + (getInteger(Claims_BHCheque_Records) - 1), '', 'focus', '');
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_BHCheque_Save() {
    var i, sSaveStr = '', sChqString = '';
    SetValueByID('hdClaims_BHCheque_SaveDtl', '', '');

    for (i = Claims_BHCheque_Heading_Rows; i < Claims_BHCheque_Records; i++) {
        if (GetValueByID("chkClaims_BHCheque_Include_" + i, "chk") && getNumeric(GetValueByID("txtClaims_BHCheque_ChqAmt_" + i)) != 0) {
            if (IsBlank(GetValueByID("txtClaims_BHCheque_ChqNo_" + i))) {
                alert('Please specify Cheque Details.');
                Claims_BHCheque_SetIndex(i);
                SetAttributeByID('txtClaims_BHCheque_ChqNo_' + i, '', 'focus', '');
                return false;
            }

            if (sChqString.indexOf("|" + GetValueByID("txtClaims_BHCheque_ChqNo_" + i) + "|") >= 0) {
                alert('Cheque No. cannot be duplicate.');
                Claims_BHCheque_SetIndex(i);
                SetAttributeByID('txtClaims_BHCheque_ChqNo_' + i, '', 'focus', '');
                return false;
            }
            sChqString += "|" + GetValueByID("txtClaims_BHCheque_ChqNo_" + i) + "|";
        }

        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_BHCheque_ID_' + i)
            + '|' + GetValueByID('txtClaims_BHCheque_ChqNo_' + i)
            + '|' + GetValueByID('txtClaims_BHCheque_ChqDt_' + i)
            + '|' + GetValueByID('txtClaims_BHCheque_ChqBank_' + i)
            + '|' + GetValueByID('txtClaims_BHCheque_ChqAmt_' + i)
            + '|' + (GetValueByID('chkClaims_BHCheque_Include_' + i, 'nchk'));
    } // for
    SetValueByID('hdClaims_BHCheque_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Calculations ---------------------------------------------------------------------
 function Claims_BHCheque_CalcChequeTotal(){
    var iChqAmt = CalcArrayTotalExByID("txtClaims_BHCheque_ChqAmt", "chkClaims_BHCheque_Include", Claims_BHCheque_Records, 1);
    SetValueByID('txtBHChqAmt', '', iChqAmt);
    Claims_BHAdjustment_CalcClaimBalance();
}
// --------------------------------------------------------------------------------------

// ================================================================================================