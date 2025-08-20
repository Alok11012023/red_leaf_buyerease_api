// ============= Constants ========================================================================
//------ Constants ------//
var tblCriteria = null;
var Criteria_Cols = 0;
var Criteria_Heading_Rows = 0;
var Criteria_Records = 0;

var Criteria_ListIndex = -1;
var Criteria_Mode = 0;

function Criteria_setVars(iMode, iScreenType) {
    var i, sVal;

    Criteria_Mode = iMode;

    tblCriteria = GetObjectByID('Criteria_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No."
        + "|" + ((Criteria_Mode != 0) ? "<a class='AncHomePage XXSmall' href='javascript:Criteria_Add()'>Add<br />Grade(s)</a>" : "Grades")
        + "|Color|Max<br />Marks|Description|Remove";

    Criteria_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Criteria_SetIndex(iNewIndex) {
    if (iNewIndex >= Criteria_Records) return;
    if (iNewIndex == Criteria_ListIndex) return;
    Criteria_ListIndex = iNewIndex;
    jsTableSelectRow(tblCriteria, iNewIndex, Criteria_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Criteria_putHeading(sHeading) {
    if (tblCriteria == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblCriteria.rows[0];
    if (objRow == undefined) {
        objRow = tblCriteria.insertRow(Criteria_Records);
        Criteria_Records++;
    }
    Criteria_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Criteria_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 2 || i == 5) ? "1%" : "32%");
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function Criteria_addItem(sPRowID, sCriteriaDescr, sColor, sMarks, sCriteriaDescription, iRemoveFlag) {

    if (tblCriteria == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sItemData;

    iRow = Criteria_Records;
    objRow = tblCriteria.insertRow(iRow);
    Criteria_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) { sPRowID = 'New ' + (iRow - Criteria_Heading_Rows); }

    for (i = 0; i < Criteria_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr No
                sHTML = "<span class='questext2'>" + (iRow - Criteria_Heading_Rows + 1) + ".&nbsp;</span>"
                        + "<input type='hidden' id='hdCriteria_CpRowID_"+iRow+"' name='hdCriteria_CpRowID_"+iRow+"' value='" + sPRowID + "'/>"
                        + "<input type='hidden' id='hdCriteria_ColorID_"+iRow+"' name='hdCriteria_ColorID_"+iRow+"' value='" + sColor + "'/>";
                break;
            case 1:         //Criteria Description  
                sHTML = "<input type='text' id='txtCriteria_CriteriaDescr_"+iRow+"'  name='txtCriteria_CriteriaDescr_"+iRow+"' maxlength=50 value='" + sCriteriaDescr + "' " + ((Criteria_Mode == 0) ? " ReadOnly " : "") + " class='InputNoBorder questext2' style='text-align: center;width:70px;background-color:transparent'/>";
                break;
            case 2:         // Color
                sHTML = "<input type='text' value= '' id='txtCriteria_Color_" + iRow + "' name='txtCriteria_Color_" + iRow + "' maxlength='7' size='7' class='questext2' readOnly style='background-color: " + sColor + "; width:18px; cursor:pointer' onClick='Criteria_openWindow(" + (iRow) + ", txtCriteria_Color_" + iRow + ", hdCriteria_ColorID_" + iRow + ")' />";
                break;
            case 3:         // 
                sHTML = "<input type='text' id='txtCriteria_Sign_"+iRow+"' name='txtCriteria_Sign_"+iRow+"' readonly class='InputNoBorder questext2' style='width:20px;background-color:transparent' value='" + iRemoveFlag + "' />"
                        + "<input type='text' id='txtCriteria_Marks_" + iRow + "' name='txtCriteria_Marks_" + iRow + "' maxlength=4  value='" + sMarks + "' " + ((Criteria_Mode == 0) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:30px; text-align:right;background-color:transparent' onchange='Criteria_checkMarks(" + (iRow) + ")' />";
                break;
            case 4:         // 
                sHTML = "<input type='text' id='txtCriteria_CriteriaDescription_"+iRow+"' name='txtCriteria_CriteriaDescription_"+iRow+"' maxlength=100  value='" + sCriteriaDescription + "' " + ((Criteria_Mode == 0) ? " ReadOnly " : "") + " class='InputNoBorder questext2' style='text-align: center;width:70px;background-color:transparent' />";
                break;
            case 5:         // 
                sHTML = "<input type='checkbox' id='ChkCriteria_CriteriaRem_"+iRow+"' name='ChkCriteria_CriteriaRem_"+iRow+"' style=width: 10px " + ((Criteria_Mode == 0) ? " disabled " : "") + " " + ((iRemoveFlag == "1") ? " checked " : "") + " value='" + sPRowID + "') />";
                break;
            default:        
                continue;
                break; 
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "50%" : "20%"));
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Criteria_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Criteria_Add() {
    Criteria_addItem('', 'A', '', '', '', 0);
    Criteria_CheckCriteria();

    // --- Focus on New Row ----------------
    Criteria_SetIndex(getInteger(Criteria_Records) - 2);
    SetAttributeByID('txtCriteria_Marks_' + (Criteria_Records - 2), '', 'select', '');
}

function Criteria_checkMarks(jIdx) {
    SetValueByID('txtCriteria_Marks_' + (jIdx), '', getInteger(GetValueByID('txtCriteria_Marks_' + (jIdx))));
    Criteria_CheckCriteria();
}

//--------- Check Criteria ----------------------------------------------
function Criteria_CheckCriteria() {
    var i;
    for (i = Criteria_Heading_Rows; i < Criteria_Records; i++) {
        SetValueByID('txtCriteria_Sign_' + (i), '', ((i == Criteria_Records - 1) ? "<" : ">="));
        SetAttributeByID('txtCriteria_Marks_' + (i), '', 'disabled', ((i == Criteria_Records -1 || Criteria_Mode == 0) ? true : false));
    }
    i = getInteger(GetValueByID('txtCriteria_Marks_' + (Criteria_Records - 2)));
    SetValueByID('txtCriteria_Marks_' + (Criteria_Records - 1), '', i);
}
//------------------------------------------------------------------------
//--------- Color Pallet -------------------------------------------------
var currentField, currentFieldID;
function Criteria_openWindow(jNo, theField, theFieldID) {
    var newcolor;
    var k;
    var objTxt = GetObjectByID('txtCriteria_Color_' + (jNo));
    var objID = GetObjectByID('hdCriteria_ColorID_' + (jNo));
    if (objTxt == null || objID == null) return;

    jsC1Window_Show(jRootPath + '/Helps/select_color.html?RequestTxtField=txtCriteria_Color_' + (jNo) + '&RequestIDField=hdCriteria_ColorID_' + (jNo) + '&CodeWithHash=1', 'Select Color', 1, false, false, 250, 230);
    //newcolor = showModalDialog("../../Helps/select_color.html&RequestTxt="+ objTxt +"&RequestID=" + objID + "", objID.value, "resizable: no; help: no; status: no; scroll: no;");
//    if (newcolor == null) return;
//    newcolor = '#' + newcolor;
//    currentField = objTxt;
//    currentFieldID = objID;
//    Criteria_setColor(newcolor);
}

function Criteria_setColor(theColor) {

    try {
        currentField.style.background = theColor;
    } catch (errorObject) {
        alert("'" + theColor + "' is an invalid colour or colour code.For selecting color please use colour picker link");
        currentFieldID.value = "";
        currentField.style.backgroundColor = "white";
        return false;
    }
    currentFieldID.value = theColor;
    return true;
}
//------------------------------------------------------------------------

//--------- Save Criteria List -------------------------------------------
function Criteria_Save() {
    var i, strCriteriaDetail = '', strMarksString = '', strAllMarksString = '', strGradeString = '', strAllGradeString = '';

    for (i = Criteria_Heading_Rows; i < Criteria_Records; i++) {
        if (!GetValueByID('ChkCriteria_CriteriaRem_' + (i), 'chk')) {
            if (IsBlank(GetValueByID('txtCriteria_CriteriaDescr_' + (i)))) {
                alert('The Grade is not defined.\n\nYou are requested to either define the Grade or mark the checkbox to remove the row');
                SetAttributeByID('txtCriteria_CriteriaDescr_' + (i), '', 'focus', '');
                return false;
            }

            strGradeString = '|' + GetValueByID('txtCriteria_CriteriaDescr_' + (i)) + '|';
            if (strAllGradeString.indexOf(strGradeString) >= 0) {
                alert('The Grade ' + GetValueByID('txtCriteria_CriteriaDescr_' + (i)) + ' is duplicate\n\nPlease verify & fix.');
                SetAttributeByID('txtCriteria_CriteriaDescr_' + (i), '', 'focus', '');
                return false;
            }
            strAllGradeString += strGradeString;

            strMarksString = '|' + GetValueByID('txtCriteria_Sign_' + (i)) + '' + GetValueByID('txtCriteria_Marks_' + (i)) + '|';
            if (strAllMarksString.indexOf(strMarksString) >= 0) {
                alert('The Max Mark ' + GetValueByID('txtCriteria_Marks_' + (i)) + ' is duplicate\n\nPlease verify & fix.');
                SetAttributeByID('txtCriteria_Marks_' + (i), '', 'focus', '');
                return false;
            }
            strAllMarksString += strMarksString;
        }
        strCriteriaDetail = strCriteriaDetail + ((strCriteriaDetail == '') ? "" : "~") +
				        GetValueByID('hdCriteria_CpRowID_' + (i)) +
				        '|' + GetValueByID('txtCriteria_CriteriaDescr_' + (i)) +
				        '|' + GetValueByID('hdCriteria_ColorID_' + (i)) +
				        '|' + GetValueByID('txtCriteria_Sign_' + (i)) +
				        '|' + GetValueByID('txtCriteria_Marks_' + (i)) +
				        '|' + GetValueByID('txtCriteria_CriteriaDescription_' + (i)) +
				        '|' + GetValueByID('ChkCriteria_CriteriaRem_' + (i), 'nchk');
}

    SetValueByID('hdCriteriaDetail', '', strCriteriaDetail);
    return true;
}
//------------------------------------------------------------------------
// ================================================================================================
