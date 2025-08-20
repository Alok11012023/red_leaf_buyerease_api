// ============= Constants ========================================================================
//------ Constants ------//
var tblAssoMachineInfo = null;
var AssoMachineInfo_Cols = 0;
var AssoMachineInfo_Heading_Rows = 0;
var AssoMachineInfo_Records = 0;

var AssoMachineInfo_ListIndex = -1;
var AssoMachineInfo_Mode = 0;
var AssoMachineInfo_ActivityList = '';

function AssoMachineInfo_setVars(iMode, iScreenType, sActivityList) {
    var i, sVal;

    AssoMachineInfo_Mode = iMode;
    AssoMachineInfo_ActivityList = sActivityList;
    tblAssoMachineInfo = GetObjectByID('AssoMachineInfo_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "S. No.|Effective Date|Activity|Allocate|Total";
    AssoMachineInfo_putHeading(sVal);
    // -----------------------------------------------------------------
}

// ============= INTERNAL =========================================================================
function AssoMachineInfo_SetIndex(iNewIndex) {
    if (iNewIndex >= AssoMachineInfo_Records) return;
    if (iNewIndex == AssoMachineInfo_ListIndex) return;
    AssoMachineInfo_ListIndex = iNewIndex;
    jsTableSelectRow(tblAssoMachineInfo, iNewIndex, AssoMachineInfo_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function AssoMachineInfo_putHeading(sHeading) {
    if (tblAssoMachineInfo == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblAssoMachineInfo.rows[0];
    if (objRow == undefined) {
        objRow = tblAssoMachineInfo.insertRow(AssoMachineInfo_Records);
        AssoMachineInfo_Records++;
    }
    AssoMachineInfo_Heading_Rows++;
    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    AssoMachineInfo_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1) ? "2%" : ((i == 3) ? "36%" : "20%"));
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 4) ? 1 : 0), 1, 0);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function AssoMachineInfo_addItem(sRowID, dDate, sActivityID, iAllocated, iTotal) {
    if (tblAssoMachineInfo == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sItemData;

    iRow = AssoMachineInfo_Records;
    objRow = tblAssoMachineInfo.insertRow(iRow);
    AssoMachineInfo_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) { sRowID = 'New ' + (iRow - AssoMachineInfo_Heading_Rows); }

    for (i = 0; i < AssoMachineInfo_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr No
                sHTML = "<span class='questext2'>" + (iRow - AssoMachineInfo_Heading_Rows + 1) + ".&nbsp;</span>"
                   + "<input type='hidden' id='hdAssoMachineInfo_RowID_" + iRow + "' name='hdAssoMachineInfo_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:             // Date
                sHTML = JSGetC1DateTextHTML('txtAssoMachineInfo_EffectDate_' + iRow, '', dDate, 0, (AssoMachineInfo_Mode > 0), false, iRow, false, '', 'OnMouseOver', 'OnMouseOver', '100px', 'InputNoBorder questext2');
                break;

            case 2:             // Activity
                sHTML = jsBuildComboString('cboAssoMachineInfo_Activity_' + iRow, AssoMachineInfo_ActivityList, sActivityID, AssoMachineInfo_Mode, '160px', true, '', 'InputNoBorder questext2', '');
                break;

            case 3:             // Allocated
                sHTML = "<input type='text' name='txtAssoMachineInfo_Allocated_" + iRow + "' id='txtAssoMachineInfo_Allocated_" + iRow + "' maxlength=10 "
                    + "value='" + iAllocated + "' " + ((AssoMachineInfo_Mode > 0) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " "
                    + "class='InputNoBorder questext2' style='Width:80px; Text-Align:Right; background-color:transparent;' />";
                break;

            case 4:             // Total
                sHTML = "<input type='text' name='txtAssoMachineInfo_Total_" + iRow + "' id='txtAssoMachineInfo_Total_" + iRow + "' maxlength=10 "
                    + "value='" + iTotal + "' " + ((AssoMachineInfo_Mode > 0) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " "
                    + "class='InputNoBorder questext2' style='Width:80px; Text-Align:Right; background-color:transparent;' />";
                break;

            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0 || i == 1) ? "2%" : ((i == 3) ? "36%" : "20%"));
        sAlign = ((i == 4 || i == 5) ? "right" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 3) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "AssoMachineInfo_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function AssoMachineInfo_Add() {
    AssoMachineInfo_addItem('', GetSystemDateV5(0), '', 0, 0);
    AssoMachineInfo_SetIndex(getInteger(AssoMachineInfo_Records) - 1);
    SetAttributeByID('txtAssoMachineInfo_EffectDate_' + (AssoMachineInfo_Records - 1), '', 'select', '');
}

//--------- Save AssoMachineInfo List -------------------------------------------
function AssoMachineInfo_Save() {
    var i, str = '', sFildSep = '~!|', sDate, sKey, sKeyVal;
    sKeyVal = '';
    for (i = AssoMachineInfo_Heading_Rows; i < AssoMachineInfo_Records; i++) {
        sDate = GetValueByID('txtAssoMachineInfo_EffectDate_' + i);
        sKey = sDate + '|' + GetValueByID('cboAssoMachineInfo_Activity_' + i);

        if (!IsBlank(sDate) && sKeyVal.indexOf(sKey) > 0) {
            AssoMachineInfo_SetIndex(i);
            alert('Error.Could not save.\nThere is Duplicate Effective Date & Activity.');
            return false;
        }
        sKeyVal += '__' + sKey + '__';
        str += (IsBlank(str) ? "" : "|!~")
			+ GetValueByID('hdAssoMachineInfo_RowID_' + i) + sFildSep + sDate
            + sFildSep + GetValueByID('cboAssoMachineInfo_Activity_' + i)
			+ sFildSep + GetValueByID('txtAssoMachineInfo_Allocated_' + i)
            + sFildSep + GetValueByID('txtAssoMachineInfo_Total_' + i);
    }

    SetValueByID('hdAssoMachineInfo_Save', '', str);
    return true; 	
}
//------------------------------------------------------------------------
// ================================================================================================
