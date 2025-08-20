// ============= Constants ========================================================================
//------ Constants ------//
var tblCurrencyConversion = null;
var CurrencyConversion_Cols = 0;
var CurrencyConversion_Heading_Rows = 0;
var CurrencyConversion_Records = 0;

var CurrencyConversion_ListIndex = -1;
var CurrencyConversion_Mode = 0;

function CurrencyConversion_setVars(iMode, iScreenType,sHeading) {

    var sVal, sHelpAnchor;

    CurrencyConversion_Mode = iMode;

    tblCurrencyConversion = GetObjectByID('CurrencyConversion_Table');

    // ------- Put Heading ---------------------------------------------
    CurrencyConversion_putHeading(sHeading);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function CurrencyConversion_SetIndex(iNewIndex) {
    if (iNewIndex >= CurrencyConversion_Records) return;
    if (iNewIndex == CurrencyConversion_ListIndex) return;
    CurrencyConversion_ListIndex = iNewIndex;
    jsTableSelectRow(tblCurrencyConversion, iNewIndex, CurrencyConversion_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function CurrencyConversion_putHeading(sHeading) {
    if (tblCurrencyConversion == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblCurrencyConversion.rows[0];
    if (objRow == undefined) {
        objRow = tblCurrencyConversion.insertRow(CurrencyConversion_Records);
        CurrencyConversion_Records++;
    }
    CurrencyConversion_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    CurrencyConversion_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i==0)? "10%": ((i == 1) ? "30%" :  "20%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function CurrencyConversion_addItem(sRowID, sConvDate, sConvINR, sConvUS) {
    if (tblCurrencyConversion == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    CurrencyConversion_Cols = 4;

    iRow = CurrencyConversion_Records;
    objRow = tblCurrencyConversion.insertRow(iRow);
    CurrencyConversion_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - CurrencyConversion_Heading_Rows);

    for (i = 0; i < CurrencyConversion_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:         // Conv Date 
                sHTML = JSGetC1DateTextHTML('txtCurrencyConversion_ConvDate_' + iRow, 'hdCurrencyConversion_ConvDate_' + iRow, sConvDate, 
                        0, CurrencyConversion_Mode > 0, true, -1, true, '', 'OnMouseOver', 'OnMouseOver', '80px', '');
                if (CurrencyConversion_Mode > 0)
                    sHTML += "<input type=hidden name=hdCurrencyConversion_CuRowID_" + iRow + " id=hdCurrencyConversion_CuRowID_" + iRow + " "
                            + " style=Height:10px;Width:100px value='" + sRowID + "'>";
                break;
            case 2: 			// Conv To INR
                sHTML = "<input type=text name=txtCurrencyConversion_ConvINR_" + iRow + " id=txtCurrencyConversion_ConvINR_" + iRow
                        + " " + ((CurrencyConversion_Mode > 0) ? ' onblur="checkNumeric(this,0)"' : 'readonly') + " value='" + sConvINR 
                        + "' class='InputNoBorder questext2' style='width:100%; background-color: transparent;Text-Align:right'>";
                break;
            case 3: 			// Conv To US
                sHTML = "<input type=text name=txtCurrencyConversion_ConvUS_" + iRow + " id=txtCurrencyConversion_ConvUS_" + iRow
                        + " " + ((CurrencyConversion_Mode > 0) ? ' onblur="checkNumeric(this,0)"' : 'readonly') + " value='" + sConvUS 
                        + "' class ='InputNoBorder questext2' style='width:100%; background-color: transparent;Text-Align:right'>";
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - CurrencyConversion_Heading_Rows + 1) + ".&nbsp;</span>"
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "30%" : "20%"));
        sAlign = ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "CurrencyConversion_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function CurrencyConversion_AddCurrencyRow() {
    CurrencyConversion_addItem('', '', 0, 0); 
    
    var iIndex = getInteger(CurrencyConversion_Records) - 1;
    
    var oTxt = GetObjectByID('txtCurrencyConversion_ConvDate_' + (iIndex));
    if (oTxt != null) oTxt.focus();
    CurrencyConversion_SetIndex(iIndex);

    ShowC1Calendar('img_txtCurrencyConversion_ConvDate_' + (iIndex), 'txtCurrencyConversion_ConvDate_' + (iIndex), 'dd-MMM-yyyy');
}


function CurrencyConversion_SaveCurrency() {
    var objConvDate, objConvINR, objConvUS, objCuRowID;
    var sConvDate, sConvINR, sConvUS, sCuRowID, strCurrencyDetail = '', allDate = '', oneDate = '';

    for (i = CurrencyConversion_Heading_Rows; i < CurrencyConversion_Records; i++) {

        objConvDate = GetObjectByID('txtCurrencyConversion_ConvDate_' + (i));
        objConvINR = GetObjectByID('txtCurrencyConversion_ConvINR_' + (i));
        objConvUS = GetObjectByID('txtCurrencyConversion_ConvUS_' + (i));
        objCuRowID = GetObjectByID('hdCurrencyConversion_CuRowID_' + (i));

        if (objConvDate != null && objConvINR != null, objConvUS != null, objCuRowID != null) {

            sConvDate = GetValueByID('txtCurrencyConversion_ConvDate_' + (i));
            sConvINR = GetValueByID('txtCurrencyConversion_ConvINR_' + (i));
            sConvUS = GetValueByID('txtCurrencyConversion_ConvUS_' + (i));
            sCuRowID = GetValueByID('hdCurrencyConversion_CuRowID_' + (i));

            if (!IsBlank(sConvDate) && (getNumeric(sConvINR) + getNumeric(sConvUS)) > 0) {
                oneDate = '|' + sConvDate + '|';
                if (allDate.indexOf(oneDate) >= 0) {
                    alert("The Conversion Rate for " + sConvDate + " is already defined.\n\nCannot define the Rate with the same effective date again.");
                    objConvDate.focus();
                    return false;
                }
                allDate += oneDate;
            }
            strCurrencyDetail = strCurrencyDetail + ((strCurrencyDetail == '') ? "" : "~") + sCuRowID + '|' + sConvDate + '|' + sConvINR + '|' + sConvUS;
        }
    }

    SetValueByID('hdCurrencyConversion_Currency', '', strCurrencyDetail);
    return true;
}
// ================================================================================================
