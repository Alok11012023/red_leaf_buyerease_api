// ============= Constants ========================================================================
//------ Constants ------//
var tblAssoPenalties = null;
var AssoPenalties_Cols = 0;
var AssoPenalties_Heading_Rows = 0;
var AssoPenalties_Records = 0;
var AssoPenalties_Edit = 0; 

var AssoPenalties_ListIndex = -1;
var AssoPenalties_Mode = 0;

function AssoPenalties_setVars(iMode, iScreenType, sFieldCaption, iEdit) {
    var i, sVal;

    AssoPenalties_Mode = iMode;
    AssoPenalties_Edit = iEdit;

    tblAssoPenalties = GetObjectByID('AssoPenalties_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "S. No."
	    + "|<input type='checkBox' name='chkAssoPenalties_SelectAll' id='chkAssoPenalties_SelectAll' onclick='AssoPenalties_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|Delay|%age";

    AssoPenalties_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function AssoPenalties_SetIndex(iNewIndex) {
    if (iNewIndex >= AssoPenalties_Records) return;
    if (iNewIndex == AssoPenalties_ListIndex) return;
    AssoPenalties_ListIndex = iNewIndex;
    jsTableSelectRow(tblAssoPenalties, iNewIndex, AssoPenalties_Heading_Rows);
    AssoPenalties_CheckAssoPenalties();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function AssoPenalties_putHeading(sHeading) {
    if (tblAssoPenalties == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblAssoPenalties.rows[0];
    if (objRow == undefined) {
        objRow = tblAssoPenalties.insertRow(AssoPenalties_Records);
        AssoPenalties_Records++;
    }
    AssoPenalties_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    AssoPenalties_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1) ? "2%" : "48%");
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 3) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function AssoPenalties_addItem(sPRowID, sPenaltySlab, sPenaltyPage, iSelected) {

    if (tblAssoPenalties == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sItemData;

    iRow = AssoPenalties_Records;
    objRow = tblAssoPenalties.insertRow(iRow);
    AssoPenalties_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) { sPRowID = 'New ' + (iRow - AssoPenalties_Heading_Rows); }

    for (i = 0; i < AssoPenalties_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr No
                sHTML = "<span class='questext2'>" + (iRow - AssoPenalties_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdAssoPenalties_PenaltyRowID_" + iRow + "' name='hdAssoPenalties_PenaltyRowID_" + iRow + "' value='" + sPRowID + "'>";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkAssoPenalties_Include_" + iRow + "' name='chkAssoPenalties_Include_" + iRow + "' "
                    + " " + ((AssoPenalties_Mode < 1) ? " disabled " : " onclick='AssoPenalties_CheckAssoPenalties()' ") + " "
                    + " " + ((iSelected == 1) ? " checked " : "") + " value='1' />";
                break;
            case 2:         //   // Max Marks
                sHTML = "<input type='text' id='txtAssoPenalties_Sign_" + iRow + "' name='txtAssoPenalties_Sign_" + iRow + "' value='>='  "
                        + "readonly class='InputNoBorder questext2' style='Width:14px; background-color: transparent' />";

                sHTML += "<input type='text' name='txtAssoPenalties_PenaltySlab_" + iRow + "' id='txtAssoPenalties_PenaltySlab_" + iRow + "' "
                        + "maxlength=10 class ='InputNoBorder questext2' value='" + sPenaltySlab + "' " + ((AssoPenalties_Mode < 1) ? " readOnly " : " onchange='AssoPenalties_CheckDelayPenalties(" + iRow + ")' ")
                        + " class='InputNoBorder questext2' style='Width:50px; Text-Align:Right; background-color: transparent' />";

                sHTML += "&nbsp;<span class='questext2'>days</span>";

                break;
            case 3:         // target Price
                sHTML = "<input type=text name='txtAssoPenalties_PenaltyPage_" + iRow + "' id='txtAssoPenalties_PenaltyPage_" + iRow + "' maxlength=10 "
                        + "value='" + sPenaltyPage + "' " + ((AssoPenalties_Mode < 1) ? " readOnly " : " onblur='checkNumeric(this,0)' ") + "class='InputNoBorder questext2' style='Width:80px; Text-Align:Right; background-color: transparent' />"
		                + "&nbsp;<span class='questext2'>%</span>";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0 || i == 1) ? "2%" : "48%");
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 3) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "AssoPenalties_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkAssoPenalties_SelectAll', 'chk', 'visibility', (AssoPenalties_Mode > 0 && AssoPenalties_Records > AssoPenalties_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function AssoPenalties_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkAssoPenalties_Include', 'chk', IsChecked, AssoPenalties_Records, false);
}

function AssoPenalties_Add() {
    AssoPenalties_addItem('', '0', '0', 1);
    AssoPenalties_CheckAssoPenalties();

    // --- Focus on New Row ----------------
    AssoPenalties_SetIndex(getInteger(AssoPenalties_Records) - 2);
    SetAttributeByID('txtAssoPenalties_PenaltySlab_' + (AssoPenalties_Records - 2), '', 'select', '');
}

function AssoPenalties_CheckDelayPenalties(jIdx) {
    SetValueByID('txtAssoPenalties_PenaltySlab_' + (jIdx), '', getInteger(GetValueByID('txtAssoPenalties_PenaltySlab_' + (jIdx))));
    AssoPenalties_CheckAssoPenalties();
}

//--------- Check AssoPenalties ----------------------------------------------
function AssoPenalties_CheckAssoPenalties() {
    var i, iVal = 0;
    for (i = AssoPenalties_Heading_Rows; i < AssoPenalties_Records; i++) {
        SetValueByID('txtAssoPenalties_Sign_' + (i), '', ((i == AssoPenalties_Records - 1) ? ">" : "<="));
        SetAttributeByID('txtAssoPenalties_PenaltySlab_' + (i), '', 'disabled', ((i == AssoPenalties_Records - 1 || AssoPenalties_Mode == 0) ? true : false));
        SetAttributeByID('chkAssoPenalties_Include_' + (i), '', 'disabled', ((i == AssoPenalties_Records - 1 || AssoPenalties_Mode == 0) ? true : false));

        if (i < AssoPenalties_Records - 1 && GetValueByID('chkAssoPenalties_Include_' + i, 'chk') && iVal < getInteger(GetValueByID('txtAssoPenalties_PenaltySlab_' + i)))
            iVal = getInteger(GetValueByID('txtAssoPenalties_PenaltySlab_' + i));
    }
    SetValueByID('txtAssoPenalties_PenaltySlab_' + (AssoPenalties_Records - 1), '', iVal);
}
//------------------------------------------------------------------------
//--------- Save AssoPenalties List -------------------------------------------
function AssoPenalties_Save() {
    var i, str = '';
    for (i = AssoPenalties_Heading_Rows; i < AssoPenalties_Records; i++) {
        str += (IsBlank(str) ? "" : "|")
			+ GetValueByID('hdAssoPenalties_PenaltyRowID_' + i) 
			+ '~' + GetValueByID('txtAssoPenalties_Sign_' + i)
			+ '~' + GetValueByID('txtAssoPenalties_PenaltySlab_' + i)
			+ '~' + GetValueByID('txtAssoPenalties_PenaltyPage_' + i)
			+ '~' + GetValueByID('chkAssoPenalties_Include_' + i, 'nchk');
    }

    SetValueByID('hdAssoPenalties_Save', '', str);
    return true; 	
}
//------------------------------------------------------------------------
// ================================================================================================
