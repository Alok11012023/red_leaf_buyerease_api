// ============= Constants ========================================================================
//------ Constants ------//
var tblComponent = null;
var Component_Cols = 0;
var Component_Heading_Rows = 0;
var Component_Records = 0;

var Component_ListIndex = -1;
var Component_Mode = 0;

function Component_setVars(iMode, iScreenType,sHeading) {

    var sVal;

    Component_Mode = iMode;

    tblComponent = GetObjectByID('Component_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.<br />No.|Component|Source";
    Component_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Component_SetIndex(iNewIndex) {
    if (iNewIndex >= Component_Records) return;
    if (iNewIndex == Component_ListIndex) return;
    Component_ListIndex = iNewIndex;
    jsTableSelectRow(tblComponent, iNewIndex, Component_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Component_putHeading(sHeading) {
    if (tblComponent == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblComponent.rows[0];
    if (objRow == undefined) {
        objRow = tblComponent.insertRow(Component_Records);
        Component_Records++;
    }
    Component_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Component_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "2%" : "49%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Component_addItem(sPRowID, sCompDescr, sSourceDescr, iInUseCount, iSourceCount, iSourceDescrID) {
    if (tblComponent == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell , aSource;

    iRow = Component_Records;
    objRow = tblComponent.insertRow(iRow);
    Component_Records++;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) sPRowID = 'New ' + (iRow - Component_Heading_Rows);

    for (i = 0; i < Component_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:    // Sr No
                sHTML = "<span class='questext2'>" + (iRow - Component_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdComponent_Descr_" + iRow + "' name='hdComponent_Descr_" + iRow + "' value='" + sCompDescr + "' />"
                        + "<input type='hidden' id='hdComponent_InUse_" + iRow + "' name='hdComponent_InUse_" + iRow + "' value='" + iInUseCount + "' />"
                        + "<input type='hidden' id='hdComponent_RowID_" + iRow + "' name='hdComponent_RowID_" + iRow + "' value='" + sPRowID + "' />";
                break;
            case 1:         // Description
                sHTML = "<input type=text id='txtComponent_Descr_" + iRow + "' name='txtComponent_Descr_" + iRow + "'  maxlength=200 class='InputNoBorder questext2' " + ((Component_Mode < 1) ? " readonly " : " onchange='javascript:Component_Validate(" + (iRow) + ")' ") + " value='" + sCompDescr + "' style='width:99%;background-color:transparent' />";
                break;
            case 2:         // Component Source Descr
                if (iSourceCount < 1) {
                    sHTML = "<input type=text id='txtComponent_SourceDescr_" + iRow + "' name='txtComponent_SourceDescr_" + iRow + "'  maxlength=100 class='InputNoBorder questext2' " + ((Component_Mode < 1) ? " readonly " : "") + " value='" + sSourceDescr + "' style='width:99%;background-color:transparent' />";
                }
                else {

                    sHTML = jsBuildComboString("cboComponent_SourceDescr_" + iRow + "", sSourceDescr, iSourceDescrID, 1, "720px", true, "");
                   
                }
                break;
            default:
                continue;
                break; 
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "2%" : "49%");
        sAlign = ((i == 1) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Component_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function Component_Add(iSourceCount, strSourceDescr) {
     if (iSourceCount < 1) {
        Component_addItem('', '', '', 0, 0, '');
    }
    else {
        Component_addItem('', '', strSourceDescr, 0, 1, '');
    }

    // --- Focus on New Row ----------------
    Component_SetIndex(getInteger(Component_Records) - 1);
    SetAttributeByID('txtComponent_Descr_' + (getInteger(Component_Records) - 1), '', 'focus', '');
}

function Component_Validate(jIdx) {
    if (IsBlank(GetValueByID('hdComponent_RowID_' + (jIdx))) && getNumeric(GetValueByID('hdComponent_InUse_' + (jIdx))) > 0)
        SetValueByID('txtComponent_Descr_' + (jIdx),'', GetValueByID('hdComponent_Descr_' + (jIdx)));
}
// ============= Save Data ========================================================================

function Component_Save() {
    var k, str = '', allDate = '', oneDate = '', jFldSep = '|';
    for (i = Component_Heading_Rows; i < Component_Records; i++) {
        if (!IsBlank(GetValueByID('txtComponent_Descr_' + (i)))) {
            oneDate = '|' + GetValueByID('txtComponent_Descr_' + (i)) + '|';
            if (allDate.indexOf(oneDate) >= 0) {
                alert("The Component " + GetValueByID('txtComponent_Descr_' + (i)) + " is already defined.");
                SetAttributeByID('txtComponent_Descr_' + (i), 'txt', 'focus', '');
                Component_SetIndex(i);
                return false;
            }
            allDate += oneDate;
        }
        str = str + ((str == '') ? "" : "~")
                    + GetValueByID('hdComponent_RowID_' + (i))
                    + jFldSep + GetValueByID('txtComponent_Descr_' + (i))
                    + jFldSep + GetValueByID('txtComponent_SourceDescr_' + (i))
                    + jFldSep + GetValueByID('cboComponent_SourceDescr_' + (i));
    }
    SetValueByID('hdComponent_Save', '', str);
    return true;
}
// ================================================================================================
