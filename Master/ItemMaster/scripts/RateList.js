// ============= Constants ========================================================================
//------ Constants ------//
var tblRateList = null;
var RateList_Cols = 0;
var RateList_Heading_Rows = 0;
var RateList_Records = 0;
var RateList_IsRMStock = 0;

var RateList_ListIndex = -1;
var RateList_Mode = 0;

function RateList_setVars(iMode, iScreenType, iIsRMStock) {

    var sVal, sHelpAnchor;

    RateList_Mode = iMode;
    RateList_IsRMStock = iIsRMStock;

    tblRateList = GetObjectByID('RateList_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.|Stock Date|Rate";
    RateList_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function RateList_SetIndex(iNewIndex) {
    if (iNewIndex >= RateList_Records) return;
    if (iNewIndex == RateList_ListIndex) return;
    RateList_ListIndex = iNewIndex;
    jsTableSelectRow(tblRateList, iNewIndex, RateList_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function RateList_putHeading(sHeading) {
    if (tblRateList == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblRateList.rows[0];
    if (objRow == undefined) {
        objRow = tblRateList.insertRow(RateList_Records);
        RateList_Records++;
    }
    RateList_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    RateList_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i==0)? "2%": "49%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 2) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function RateList_addItem(sRowID, sEffectiveDate, sRate) {
    if (tblRateList == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = RateList_Records;
    objRow = tblRateList.insertRow(iRow);
    RateList_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - RateList_Heading_Rows);

    for (i = 0; i < RateList_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - RateList_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdRateList_StockRate_" + iRow + "' name='hdRateList_StockRate_" + iRow + "' value='" + sRowID + "' />";
                if (RateList_Mode > 0)
                    sHTML += "<input type='hidden' name='hdRateList_RateRowID_" + iRow + "' id='hdRateList_RateRowID_" + iRow + "' "
                            + " style=height:10px;width:100px value='" + sRowID + "'>";
                break;
            case 1:         // Effective Date 
                sHTML = JSGetC1DateTextHTML('txtRateList_StockDate_' + iRow, 'hdRateList_StockDate_' + iRow, sEffectiveDate,
                        0, RateList_Mode > 0, true, -1, true, '', 'OnMouseOver', 'OnMouseOver', '80%', '');
                break;
            case 2: 			// Rate
                sHTML = "<input type='text' id='txtRateList_StockRate_" + iRow + "' name='txtRateList_StockRate_" + iRow + "'  maxlength=10 value='" + sRate + "' " 
                        + ((RateList_Mode < 1) ? " readOnly " : " onblur='checkNumeric(this,0)' ") + " class='InputNoBorder questext2' style='width:100%; text-align:right;background-color:transparent' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "2%" : "49%");
        sAlign = ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 2) ? 1 : 0), 1, 0,1);

    }   // for
    objRow.setAttribute("onclick", "RateList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function RateList_Add() {
    RateList_addItem('','', '0');

    // --- Focus on New Row ----------------
    RateList_SetIndex(getInteger(RateList_Records) - 1);
    SetAttributeByID('txtRateList_StockDate_' + (getInteger(RateList_Records) - 1), '', 'focus', '');
}


function RateList_SaveCurrency() {
    var k, str = '', allDate = '', oneDate = '', jFldSep = '|';
    for (i = RateList_Heading_Rows; i < RateList_Records; i++) {
        if (!IsBlank(GetValueByID('txtRateList_StockDate_' + (i))) && getNumeric(GetValueByID('txtRateList_StockRate_' + (i))) > 0) {
            oneDate = '|' + GetValueByID('txtRateList_StockDate_' + (i)) + '|';
            if (allDate.indexOf(oneDate) >= 0) {
                alert("The Rate for " + GetValueByID('txtRateList_StockDate_' + (i)) + " is already defined.\n\nCannot define the Rate with the same effective date again.");
                SetAttributeByID('txtRateList_StockDate_' + (i), '', 'select', '');
                return false;
            }
            allDate += oneDate;
        }
        str = str + ((str == '') ? "" : "~")
                + GetValueByID('hdRateList_RateRowID_' + (i))
                + jFldSep + GetValueByID('txtRateList_StockDate_' + (i)) 
                + jFldSep + GetValueByID('txtRateList_StockRate_' + (i));
    }
    SetValueByID('hdRateList_Save', '', str);
    return true;
}
// ================================================================================================
