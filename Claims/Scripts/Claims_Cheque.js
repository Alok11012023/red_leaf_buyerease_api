// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_Cheque = null;
var Claims_Cheque_Cols = 0;
var Claims_Cheque_Heading_Rows = 0;
var Claims_Cheque_Records = 0;

var Claims_Cheque_ListIndex = -1;
var Claims_Cheque_Mode = 0;

function Claims_Cheque_setVars(iMode, iScreenType) {
    var sVal;

    Claims_Cheque_Mode = iMode;

    tblClaims_Cheque = GetObjectByID('Claims_Cheque_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_Cheque_IncludeAll' id='chkClaims_Cheque_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_Cheque_Include','chk',this.checked,Claims_Cheque_Records,true) style='visibility:hidden' />"
            + "|&nbsp;<span class='questext2'>Cheque No.</span>&nbsp;|&nbsp;";

    if (Claims_Cheque_Mode > 0) {
        sVal += "<a class='AncHomePage' href='javascript:Claims_Cheque_ADDNew()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_Cheque_AddHelpIcon' name='img_Claims_Cheque_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/add.gif' alt='Add a Cheque...' onclick='javascript:Claims_Cheque_ADDNew()' />&nbsp;";
    }
    sVal += "|Date|Bank|Amount";
    // ------- Put Heading ---------------------------------------------
    Claims_Cheque_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_Cheque_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_Cheque_ListIndex) return;
    Claims_Cheque_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_Cheque, iNewIndex, Claims_Cheque_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_Cheque_putHeading(sHeading) {
    if (tblClaims_Cheque == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_Cheque.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_Cheque.insertRow(Claims_Cheque_Records);
        Claims_Cheque_Records++;
    }
    Claims_Cheque_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_Cheque_Cols = aCells.length;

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

function Claims_Cheque_addItem(sRowID, sChqNo, dChqDt, sChqBank, iChqAmt, iSelected) {

    if (tblClaims_Cheque == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_Cheque_Cols = 6;

    iRow = Claims_Cheque_Records;
    objRow = tblClaims_Cheque.insertRow(iRow);
    Claims_Cheque_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Claims_Cheque_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_Cheque_Heading_Rows + 1) + ".&nbsp;</span>"
                   + "<input type='hidden' id='hdClaims_Cheque_ID_" + iRow + "' name='hdClaims_Cheque_ID_" + iRow + "' value='" + sRowID + "'>";
                break;

            case 1:         // Include
                sHTML = "<input type='checkbox' id='chkClaims_Cheque_Include_" + iRow + "' name='chkClaims_Cheque_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (Claims_Cheque_Mode > 0 ? " onclick='Claims_Cheque_CalcChequeTotal()' " : " disabled ") + " />";
                break;

            case 2:         // Chq No
                objCell.colSpan = "2";
                sHTML = "<input type='text' id='txtClaims_Cheque_ChqNo_" + iRow + "' name='txtClaims_Cheque_ChqNo_" + iRow + "' value='" + sChqNo + "' " + ((Claims_Cheque_Mode > 0) ? "" : " readOnly ") + " class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
		            
                break;

            case 3:         // Chq Dt
                sHTML = JSGetC1DateTextHTML('txtClaims_Cheque_ChqDt_' + iRow, 'hdClaims_Cheque_ChqDt_' + iRow, dChqDt, 0, (Claims_Cheque_Mode > 0), true, iRow, true, '', 'OnMouseOver', 'OnMouseOver', '', '');
                break;
            
            case 4:         // Drawn On Bank
                sHTML = "<input type='text' id='txtClaims_Cheque_ChqBank_" + iRow + "' name='txtClaims_Cheque_ChqBank_" + iRow + "'  value='" + sChqBank + "' " + ((Claims_Cheque_Mode > 0) ? "" : " readOnly ") + " class='InputNoBorder XXSmall' style='background-color: transparent; width:97%;' />";
                break;

            case 5:         // Chq Amt
                sHTML = "<input type='text' id='txtClaims_Cheque_ChqAmt_" + iRow + "' name='txtClaims_Cheque_ChqAmt_" + iRow + "' value='" + iChqAmt + "' " + ((Claims_Cheque_Mode > 0) ? " onblur='Claims_Cheque_CalcChequeTotal()' " : " readOnly ") + " class='InputNoBorder XXSmall' style='text-align:right; background-color: transparent; width:97%;' />";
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
    objRow.setAttribute("onclick", "Claims_Cheque_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_Cheque_Mode > 0 && Claims_Cheque_Records > Claims_Cheque_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_Cheque_IncludeAll', 'chk', 'visibility', sVal);
    Claims_Cheque_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================

// --- Add New Row ----------------------------------------------------------------------
function Claims_Cheque_ADDNew() {
    Claims_Cheque_addItem('New' + Claims_Cheque_Records, '', '', '', 0, 1);

    // --- Focus on New Row ----------------
    Claims_Cheque_SetIndex(Claims_Cheque_Records);
    SetAttributeByID('txtClaims_Cheque_ChqNo_' + (getInteger(Claims_Cheque_Records) - 1), '', 'focus', '');
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function Claims_Cheque_Save() {
    var i, sSaveStr = '', sChqString = '';
    SetValueByID('hdClaims_Cheque_SaveDtl', '', '');

    for (i = Claims_Cheque_Heading_Rows; i < Claims_Cheque_Records; i++) {
        if (GetValueByID("chkClaims_Cheque_Include_" + i, "chk") && getNumeric(GetValueByID("txtClaims_Cheque_ChqAmt_" + i)) != 0) {
            if (IsBlank(GetValueByID("txtClaims_Cheque_ChqNo_" + i))) {
                alert('Please specify Cheque Details.');
                Claims_Cheque_SetIndex(i);
                SetAttributeByID('txtClaims_Cheque_ChqNo_' + i, '', 'focus', '');
                return false;
            }

            if (sChqString.indexOf("|" + GetValueByID("txtClaims_Cheque_ChqNo_" + i) + "|") >= 0) {
                alert('Cheque No. cannot be duplicate.');
                Claims_Cheque_SetIndex(i);
                SetAttributeByID('txtClaims_Cheque_ChqNo_' + i, '', 'focus', '');
                return false;
            }
            sChqString += "|" + GetValueByID("txtClaims_Cheque_ChqNo_" + i) + "|";
        }

        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_Cheque_ID_' + i)
            + '|' + GetValueByID('txtClaims_Cheque_ChqNo_' + i)
            + '|' + GetValueByID('txtClaims_Cheque_ChqDt_' + i)
            + '|' + GetValueByID('txtClaims_Cheque_ChqBank_' + i)
            + '|' + GetValueByID('txtClaims_Cheque_ChqAmt_' + i)
            + '|' + (GetValueByID('chkClaims_Cheque_Include_' + i, 'nchk'));
    } // for
    SetValueByID('hdClaims_Cheque_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Calculations ---------------------------------------------------------------------
 function Claims_Cheque_CalcChequeTotal(){
    var iChqAmt = CalcArrayTotalExByID("txtClaims_Cheque_ChqAmt", "chkClaims_Cheque_Include", Claims_Cheque_Records, 1);
    SetValueByID('txtChqAmt', '', iChqAmt);
    Claims_Adjustment_CalcClaimBalance();
}
// --------------------------------------------------------------------------------------

// ================================================================================================