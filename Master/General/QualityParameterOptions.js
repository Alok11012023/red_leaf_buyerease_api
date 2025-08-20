// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityParameterOptions = null;
var QualityParameterOptions_Cols = 0;
var QualityParameterOptions_Heading_Rows = 0;
var QualityParameterOptions_Records = 0;

var QualityParameterOptions_ListIndex = -1;
var QualityParameterOptions_Mode = 0;

function QualityParameterOptions_setVars(iMode, iScreenType) {
    var i, sVal;

    QualityParameterOptions_Mode = iMode;

    tblQualityParameterOptions = GetObjectByID('QualityParameterOptions_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No.|"
            + ((iMode != 0) ? "<a class='AncHomePage XXSmall' href='javascript:QualityParameterOptions_Add()'>Add Option</a>" : "Criteria") + "|Validation";

    QualityParameterOptions_putHeading(sVal);
    // -----------------------------------------------------------------

}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityParameterOptions_SetIndex(iNewIndex) {
    if (iNewIndex >= QualityParameterOptions_Records) return;
    if (iNewIndex == QualityParameterOptions_ListIndex) return;
    QualityParameterOptions_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityParameterOptions, iNewIndex, QualityParameterOptions_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityParameterOptions_putHeading(sHeading) {
    if (tblQualityParameterOptions == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblQualityParameterOptions.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityParameterOptions.insertRow(QualityParameterOptions_Records);
        QualityParameterOptions_Records++;
    }
    QualityParameterOptions_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    QualityParameterOptions_Cols = aCells.length;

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

function QualityParameterOptions_addItem(sName,sValidation) {

    if (tblQualityParameterOptions == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    QualityParameterOptions_Cols = 3;

    iRow = QualityParameterOptions_Records;
    objRow = tblQualityParameterOptions.insertRow(iRow);
    QualityParameterOptions_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    
    for (i = 0; i < QualityParameterOptions_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:         // Option Name
                sHTML = "<input type=text name='txtQualityParameterOptions_Name_" + iRow + "' id='txtQualityParameterOptions_Name_" + iRow + "' maxlength=50 value='" + sName + "' " + ((QualityParameterOptions_Mode == 0) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:100%; background-color: transparent' />";
                break;
            case 2:         // Validation
                sHTML = jsBuildComboString('cboQualityParameterOptions_Validation_' + (iRow), 'None~0|Cannot Accept~1|Cannot Reject~2', sValidation, QualityParameterOptions_Mode, '80px', true, '');
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - QualityParameterOptions_Heading_Rows + 1) + ".&nbsp;</span>"
                break;        
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "60%" : "30%"));
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "QualityParameterOptions_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function QualityParameterOptions_Add() {
    var oTxt;
    QualityParameterOptions_addItem('', '');
 
    // --- Focus on New Row ----------------
    QualityParameterOptions_SetIndex(getInteger(QualityParameterOptions_Records) - 1);
    oTxt = GetObjectByID('txtQualityParameterOptions_Name_' + (getInteger(QualityParameterOptions_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

//--------- Save Delay Days Criteria List --------------------------------
function QualityParameterOptions_Save() {
    var i, sVal, sTxtParamName = '', sCboParamValidate = '';

    for (i = QualityParameterOptions_Heading_Rows; i < QualityParameterOptions_Records; i++) {
        sVal = GetValueByID('txtQualityParameterOptions_Name_' + i);
        if (IsBlank(sVal)) continue;

        sTxtParamName += (IsBlank(sTxtParamName) ? "" : "|") + sVal + '~' + (i - QualityParameterOptions_Heading_Rows);
        sCboParamValidate += (IsBlank(sCboParamValidate) ? "" : "|") + getNumeric(GetValueByID('cboQualityParameterOptions_Validation_' + i));
    }   //for

    sVal = sTxtParamName + ')S(' + sCboParamValidate;

    SetValueByID('hdSaveQualityParameterOptions', '', sVal);
    return true;
}
//------------------------------------------------------------------------
// ================================================================================================
