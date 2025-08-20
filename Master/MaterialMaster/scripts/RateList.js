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
    sVal = "Sr.|Supplier |w.e.f. (with effect from)|Rate";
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
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function RateList_addItem(sRowID, sAssoID, sEffectiveDate, sRate, sAssoName) {
    if (tblRateList == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    RateList_Cols = 4;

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

            case 1:

                sHTML = "<input type='text' name='txtRateList_StockAssoID_" + (iRow) + "' id='txtRateList_StockAssoID_" + (iRow) + "' "
                        + " value = '" + sAssoName +  "' readonly class='InputBorder questext2' style='width:90%; text-align:Left;background-color:transparent' /> "
                        + " <input type='button' id='BtnVendorID_" + (iRow) + "' name='BtnVendorID_" + (iRow) + "' onclick='SetSelectedHelpValue(" + iRow + ");' style='display:none;' />"
                        + " <input type='hidden' id='hdVendorID_" + (iRow) + "' name='hdVendorID_" + (iRow) + "' value='" + sAssoID + "' />"
                        + "<img title='Add New' style='cursor: pointer' onclick=javascript:jsOpenHelp('994','txtRateList_StockAssoID_" + (iRow) + "','hdVendorID_" + (iRow) + "','BtnVendorID_" + (iRow) + "') src='../../sysImages/file.gif' name='imgHelp' tabindex='25' title='Select'>";


                break;

            case 2:         // Effective Date 
                sHTML = JSGetC1DateTextHTML('txtRateList_StockDate_' + iRow, 'hdRateList_StockDate_' + iRow, sEffectiveDate,
                        0, RateList_Mode > 0, true, -1, true, '', 'Always', 'OnMouseOver', '120px', '');
                break;
            case 3: 			// Rate
                sHTML = "<input type='text' id='txtRateList_StockRate_" + iRow + "' name='txtRateList_StockRate_" + iRow + "'  maxlength=10 value='" + sRate + "' " 
                        + ((RateList_Mode < 1) ? " readOnly " : " onblur='checkNumeric(this,0)' ") + " class='InputBorder questext2' style='width:120px; text-align:right;background-color:transparent' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "2%" : "49%");
        sAlign = "center"; //  ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "RateList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function RateList_Add() {
    RateList_addItem('', '', '', '0', '');


    // --- Focus on New Row ----------------
    RateList_SetIndex(getInteger(RateList_Records) - 1);
    SetAttributeByID('txtRateList_StockDate_' + (getInteger(RateList_Records) - 1), '', 'focus', '');

    //ShowC1Calendar('img_txtRateList_StockDate_' + (getInteger(RateList_Records) - 1), 'txtRateList_StockDate_' + (getInteger(RateList_Records) - 1), 'dd-MMM-yyyy');
}


function RateList_SaveCurrency() {
    if (RateList_IsRMStock == 0) return true;
    var k, str = '', allDate = '', oneDate = '', jFldSep = '|';
    for (i = RateList_Heading_Rows; i < RateList_Records; i++) {

        if (!IsBlank(GetValueByID('txtRateList_StockDate_' + (i))) && getNumeric(GetValueByID('txtRateList_StockRate_' + (i))) > 0) {
            oneDate = '|' + GetValueByID('txtRateList_StockDate_' + (i)) + '|';
            if (allDate.indexOf(oneDate) >= 0) {
                alert("The Rate for " + GetValueByID('txtRateList_StockDate_' + (i)) + " is already defined.\n\nCannot define the Rate with the same effective date again.");
                SetAttributeByID('txtRateList_StockDate_' + (i), '', 'focus', '');
                return false;
            }
            allDate += oneDate;
        }
        str = str + ((str == '') ? "" : "~")
                + GetValueByID('hdRateList_RateRowID_' + (i))
                + jFldSep + GetValueByID('hdVendorID_' + (i)) 
                + jFldSep + GetValueByID('txtRateList_StockDate_' + (i)) 
                + jFldSep + GetValueByID('txtRateList_StockRate_' + (i));
    }
    SetValueByID('hdRateList', '', str);
    return true;
}
// ================================================================================================
