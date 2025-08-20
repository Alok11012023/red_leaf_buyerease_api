// ============= Constants ========================================================================
//------ Constants ------//
var tblOperationRateList = null;
var OperationRateList_Cols = 0;
var OperationRateList_Heading_Rows = 0;
var OperationRateList_Records = 0;

var OperationRateList_ListIndex = -1;
var OperationRateList_Mode = 0;

function OperationRateList_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    OperationRateList_Mode = iMode;

    tblOperationRateList = GetObjectByID('OperationRateList_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.|Date|Rate "
    OperationRateList_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function OperationRateList_SetIndex(iNewIndex) {
    if (iNewIndex >= OperationRateList_Records) return;
    if (iNewIndex == OperationRateList_ListIndex) return;
    OperationRateList_ListIndex = iNewIndex;
    jsTableSelectRow(tblOperationRateList, iNewIndex, OperationRateList_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function OperationRateList_putHeading(sHeading) {
    if (tblOperationRateList == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblOperationRateList.rows[0];
    if (objRow == undefined) {
        objRow = tblOperationRateList.insertRow(OperationRateList_Records);
        OperationRateList_Records++;
    }
    OperationRateList_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    OperationRateList_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i==0)? "10%": ((i == 1) ? "45%" :  "45%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function OperationRateList_addItem(sRowID, sEffectiveDate, sRate) {
    if (tblOperationRateList == null) return;

    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell;

    OperationRateList_Cols = 3;

    iRow = OperationRateList_Records;
    objRow = tblOperationRateList.insertRow(iRow);
    OperationRateList_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - OperationRateList_Heading_Rows);

    for (i = 0; i < OperationRateList_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:         // Conv Date 
                sHTML = JSGetC1DateTextHTML('txtOperationRateList_EffectiveDate_' + iRow, 'hdOperationRateList_EffectiveDate_' + iRow, sEffectiveDate, 
                        0, OperationRateList_Mode > 0, true, -1, true, '', 'OnMouseOver', 'OnMouseOver', '80px', '');
                if (OperationRateList_Mode > 0)
                    sHTML += "<input type=hidden name=hdOperationRateList_RateRowID_" + iRow + " id=hdOperationRateList_RateRowID_" + iRow + " "
                            + " style=Height:10px;Width:100px value='" + sRowID + "'>";
                break;
            case 2: 			// Conv To INR
                sHTML = "<input type=text name=txtOperationRateList_Rate_" + iRow + " id=txtOperationRateList_Rate_" + iRow
                        + " " + ((OperationRateList_Mode > 0) ? ' onblur="checkNumeric(this,0)"' : 'readonly') + " value='" + sRate
                        + "' class='InputNoBorder questext2' style='width:100%; background-color: transparent;Text-Align:right'>";
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - OperationRateList_Heading_Rows + 1) + ".&nbsp;</span>"
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "45%" : "45%"));
        sAlign = ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "OperationRateList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function OperationRateList_AddRow() {
    OperationRateList_addItem('', '', 0, 0); 
    var iIndex = getInteger(OperationRateList_Records) - 1;

    // --- Focus on New Row ----------------
    OperationRateList_SetIndex(iIndex);
    var oTxt = GetObjectByID('txtOperationRateList_EffectiveDate_' + (iIndex));
    if (oTxt != null) oTxt.focus();
    ShowC1Calendar('img_txtOperationRateList_EffectiveDate_' + (iIndex), 'txtOperationRateList_EffectiveDate_' + (iIndex), 'dd-MMM-yyyy');
}

function OperationRateList_Save() {
    var k, strRateDetail = '', allDate = '', oneDate = '', oTxtEffectiveDate, oTxtRate;
    for (i = OperationRateList_Heading_Rows; i < OperationRateList_Records; i++) {

        oTxtEffectiveDate = GetObjectByID('txtOperationRateList_EffectiveDate_' + (i));
        oHDRowID = GetObjectByID('hdOperationRateList_RateRowID_' + (i));
        oTxtRate = GetObjectByID('txtOperationRateList_Rate_' + (i));
        if (oTxtEffectiveDate != null && oTxtRate != null && oHDRowID != null) {

            if (!IsBlank(oTxtEffectiveDate.value) && getNumeric(oTxtRate.value) > 0) {
                oneDate = '|' + oTxtEffectiveDate.value + '|';
                if (allDate.indexOf(oneDate) >= 0) {
                    alert("The Rate for " + oTxtEffectiveDate.value + " is already defined.\n\nCannot define the Rate with the same effective date again.");
                    oTxtEffectiveDate.focus();
                    return false;
                }
                allDate += oneDate;
            }
            strRateDetail += ((strRateDetail == '') ? "" : "~")
                        + oHDRowID.value
                        + '|' + oTxtEffectiveDate.value
                        + '|' + oTxtRate.value;
        }
    }

    SetValueByID('hdRateDetail', '', strRateDetail);
    return true;
}
   

// ================================================================================================
