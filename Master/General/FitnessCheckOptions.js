// ============= Constants ========================================================================
//------ Constants ------//
var tblFitnessCheckOptions = null;
var FitnessCheckOptions_Cols = 0;
var FitnessCheckOptions_Heading_Rows = 0;
var FitnessCheckOptions_Records = 0;

var FitnessCheckOptions_ListIndex = -1;
var FitnessCheckOptions_Mode = 0;

function FitnessCheckOptions_setVars(iMode, iScreenType) {
    var i, sVal;

    FitnessCheckOptions_Mode = iMode;

    tblFitnessCheckOptions = GetObjectByID('FitnessCheckOptions_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No.|"
            + ((iMode != 0) ? "<a class='AncHomePage XXSmall' href='javascript:FitnessCheckOptions_Add()'>Add Option</a>" : "Criteria") + "|Validation";

    FitnessCheckOptions_putHeading(sVal);
    // -----------------------------------------------------------------

}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function FitnessCheckOptions_SetIndex(iNewIndex) {
    if (iNewIndex >= FitnessCheckOptions_Records) return;
    if (iNewIndex == FitnessCheckOptions_ListIndex) return;
    FitnessCheckOptions_ListIndex = iNewIndex;
    jsTableSelectRow(tblFitnessCheckOptions, iNewIndex, FitnessCheckOptions_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function FitnessCheckOptions_putHeading(sHeading) {
    if (tblFitnessCheckOptions == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblFitnessCheckOptions.rows[0];
    if (objRow == undefined) {
        objRow = tblFitnessCheckOptions.insertRow(FitnessCheckOptions_Records);
        FitnessCheckOptions_Records++;
    }
    FitnessCheckOptions_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    FitnessCheckOptions_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "60%" : "30%"));
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function FitnessCheckOptions_addItem(sName,sValidation) {

    if (tblFitnessCheckOptions == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    FitnessCheckOptions_Cols = 3;

    iRow = FitnessCheckOptions_Records;
    objRow = tblFitnessCheckOptions.insertRow(iRow);
    FitnessCheckOptions_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    
    for (i = 0; i < FitnessCheckOptions_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:         // Option Name
                sHTML = "<input type=text name='txtFitnessCheckOptions_Name_" + iRow + "' id='txtFitnessCheckOptions_Name_" + iRow + "' maxlength=50 value='" + sName + "' " + ((FitnessCheckOptions_Mode == 0) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:100%; background-color: transparent' />";
                break;
            case 2:         // Validation
                sHTML = jsBuildComboString('cboFitnessCheckOptions_Validation_' + (iRow), 'None~0|Cannot Accept~1|Cannot Reject~2', sValidation, FitnessCheckOptions_Mode, '80px', true, '');
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - FitnessCheckOptions_Heading_Rows + 1) + ".&nbsp;</span>"
                break;        
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "60%" : "30%"));
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "FitnessCheckOptions_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function FitnessCheckOptions_Add() {
    var oTxt;
    FitnessCheckOptions_addItem('', '');
 
    // --- Focus on New Row ----------------
    FitnessCheckOptions_SetIndex(getInteger(FitnessCheckOptions_Records) - 1);
    oTxt = GetObjectByID('txtFitnessCheckOptions_Name_' + (getInteger(FitnessCheckOptions_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

//--------- Save Delay Days Criteria List --------------------------------
function FitnessCheckOptions_Save() {
    var i, sVal, sTxtParamName = '', sCboParamValidate = '';

    for (i = FitnessCheckOptions_Heading_Rows; i < FitnessCheckOptions_Records; i++) {
        sVal = GetValueByID('txtFitnessCheckOptions_Name_' + i);
        if (IsBlank(sVal)) continue;

        sTxtParamName += (IsBlank(sTxtParamName) ? "" : "|") + sVal + '~' + (i - FitnessCheckOptions_Heading_Rows);
        sCboParamValidate += (IsBlank(sCboParamValidate) ? "" : "|") + getNumeric(GetValueByID('cboFitnessCheckOptions_Validation_' + i));
    }   //for

    sVal = sTxtParamName + ')S(' + sCboParamValidate;

    SetValueByID('hdSaveFitnessCheckOptions', '', sVal);
    return true;
}
//------------------------------------------------------------------------
// ================================================================================================
