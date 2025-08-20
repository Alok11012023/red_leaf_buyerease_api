// ============= Constants ========================================================================
//------ Constants ------//
var tblPriceQuote = null;
var PriceQuote_Cols = 0;
var PriceQuote_Heading_Rows = 0;
var PriceQuote_Records = 0;
var PriceQuote_Edit = 0; 

var PriceQuote_ListIndex = -1;
var PriceQuote_Mode = 0;

function PriceQuote_setVars(iMode, iScreenType, sFieldCaption, iEdit) {
    var i, sVal;

    PriceQuote_Mode = iMode;
    PriceQuote_Edit = iEdit;

    tblPriceQuote = GetObjectByID('PriceQuote_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No.|Set As<br />Default|" + sFieldCaption + "|Target<br />Price|Price<br />Quoted|Remarks|Remove";

    PriceQuote_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function PriceQuote_SetIndex(iNewIndex) {
    if (iNewIndex >= PriceQuote_Records) return;
    if (iNewIndex == PriceQuote_ListIndex) return;
    PriceQuote_ListIndex = iNewIndex;
    jsTableSelectRow(tblPriceQuote, iNewIndex, PriceQuote_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function PriceQuote_putHeading(sHeading) {
    if (tblPriceQuote == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblPriceQuote.rows[0];
    if (objRow == undefined) {
        objRow = tblPriceQuote.insertRow(PriceQuote_Records);
        PriceQuote_Records++;
    }
    PriceQuote_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    PriceQuote_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "4%" : "16%");
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function PriceQuote_addItem(sPRowID, iDefaultID, sQtyVolume, sTargetCost, sQuotedPrice, sRemarks, iRemoveFlag) {

    if (tblPriceQuote == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sItemData;

    iRow = PriceQuote_Records;
    objRow = tblPriceQuote.insertRow(iRow);
    PriceQuote_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) { sPRowID = 'New ' + (iRow - PriceQuote_Heading_Rows); }

    for (i = 0; i < PriceQuote_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr No
                sHTML = "<span class='questext2'>" + (iRow - PriceQuote_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdPriceQuote_CpRowID_" + iRow + "' name='hdPriceQuote_CpRowID_" + iRow + "' value='" + sPRowID + "' />";
                break;
            case 1:         //Default Value
                sHTML = "<input type='radio' id='rdPriceQuote_Default_" + iRow + "' name='rdPriceQuote_Default' " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " disabled " : "") + " value='" + iRow + "' style='font-size: x-small; color: #466542' " + ((iDefaultID == 1) ? " checked " : "") + " />";
                break;
            case 2:         //   // Max Marks
                sHTML = "<input type='text' id='txtPriceQuote_Sign_" + iRow + "' name='txtPriceQuote_Sign_" + iRow + "' readonly class='InputNoBorder questext2' style='width:14px;background-color:transparent' value='>=' />"
                        + "<input type='text' id='txtPriceQuote_Marks_" + iRow + "' name='txtPriceQuote_Marks_" + iRow + "' maxlength=10  value='" + sQtyVolume + "' " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:50px; text-align:right;background-color:transparent' onchange='PriceQuote_checkMarks(" + (iRow) + ")' />";
                break;
            case 3:         // target Price
                sHTML = "<input type='text' id='txtPriceQuote_Target_" + iRow + "' name='txtPriceQuote_Target_" + iRow + "' maxlength=10  value='" + sTargetCost + "' " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:100%; text-align:right;background-color:transparent' onblur='checkNumeric(this,0)' />";
                break;
            case 4:         // 
                sHTML = "<input type='text' id='txtPriceQuote_Quated_" + iRow + "' name='txtPriceQuote_Quated_" + iRow + "' maxlength=10  value='" + sQuotedPrice + "' " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:100%; text-align:right;background-color:transparent' onblur='checkNumeric(this,0)' />";
                break;
            case 5:         // 
                sHTML = "<textarea id='txtPriceQuote_Remark_" + iRow + "' name='txtPriceQuote_Remark_" + iRow + "' rows='2' " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:100%; text-align:left;background-color:transparent' onblur='CheckTextAreaLength(this,255)'>" + strTrans(sRemarks, "<br>", "\n") + "</textarea>";
                break;
            case 6:         // 
                sHTML = "<input type='checkbox' id='ChkPriceQuote_CriteriaRem_" + iRow + "' name='ChkPriceQuote_CriteriaRem_" + iRow + "' style=width: 10px " + ((PriceQuote_Mode < 1 && PriceQuote_Edit < 1) ? " disabled " : "") + " " + ((iRemoveFlag == 1) ? " checked " : "") + " value='" + sPRowID + "') />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "4%" : "16%");
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "PriceQuote_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function PriceQuote_Add() {
    PriceQuote_addItem('', 0, '', '0', '0', '', 0) ;
    PriceQuote_CheckPriceQuote();

    // --- Focus on New Row ----------------
    PriceQuote_SetIndex(getInteger(PriceQuote_Records) - 2);
    SetAttributeByID('txtPriceQuote_Marks_' + (PriceQuote_Records - 2), '', 'select', '');
}

function PriceQuote_checkMarks(jIdx) {
    SetValueByID('txtPriceQuote_Marks_' + (jIdx), '', getInteger(GetValueByID('txtPriceQuote_Marks_' + (jIdx))));
    PriceQuote_CheckPriceQuote();
}

//--------- Check PriceQuote ----------------------------------------------
function PriceQuote_CheckPriceQuote() {
    var i;
    for (i = PriceQuote_Heading_Rows; i < PriceQuote_Records; i++) {
        SetValueByID('txtPriceQuote_Sign_' + (i), '', ((i == PriceQuote_Records - 1) ? ">" : "<="));
        SetAttributeByID('txtPriceQuote_Marks_' + (i), '', 'disabled', ((i == PriceQuote_Records - 1 || PriceQuote_Mode == 0) ? true : false));
    }
    i = getInteger(GetValueByID('txtPriceQuote_Marks_' + (PriceQuote_Records - 2)));
    SetValueByID('txtPriceQuote_Marks_' + (PriceQuote_Records - 1), '', i);
}
//------------------------------------------------------------------------
//--------- Save PriceQuote List -------------------------------------------
function PriceQuote_Save() {
    var i, strCriteriaDetail = '', jFldSep = '!~|';

    for (i = PriceQuote_Heading_Rows; i < PriceQuote_Records; i++) {
        strCriteriaDetail = strCriteriaDetail + ((strCriteriaDetail == '') ? "" : "|~!") +
		    GetValueByID('hdPriceQuote_CpRowID_' + (i)) +
		    jFldSep + GetValueByID('rdPriceQuote_Default_' + (i), 'nchk') +
		    jFldSep + GetValueByID('txtPriceQuote_Sign_' + (i)) +
			jFldSep + GetValueByID('txtPriceQuote_Marks_' + (i)) +
			jFldSep + GetValueByID('txtPriceQuote_Target_' + (i)) +
			jFldSep + GetValueByID('txtPriceQuote_Quated_' + (i)) +
			jFldSep + GetValueByID('txtPriceQuote_Remark_' + (i)) +
			jFldSep + GetValueByID('ChkPriceQuote_CriteriaRem_' + (i), 'nchk');
    }
    SetValueByID('hdPriceQuote_Save', '', strCriteriaDetail);
    return true;
}
//------------------------------------------------------------------------
// ================================================================================================
