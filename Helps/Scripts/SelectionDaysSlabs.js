// ============= Constants ========================================================================
//------ Constants ------//
var tblDaysSlabs = null;
var DaysSlabs_Cols = 0;
var DaysSlabs_Heading_Rows = 0;
var DaysSlabs_Records = 0;

var DaysSlabs_ListIndex = -1;
var DaysSlabs_Mode = 0;
var DaysSlabs_DaysSlabMode = 0;

function DaysSlabs_setVars(iMode, iDaysSlabMode, iScreenType) {
    var i, sVal;

    DaysSlabs_Mode = iMode;
    DaysSlabs_DaysSlabMode = iDaysSlabMode;
    tblDaysSlabs = GetObjectByID('DaysSlabs_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;<span class='questext2 Bold'>&nbsp;Days Slab</span>&nbsp;";
    sVal += "<a id='btnDaysSlabs_AddRow' name='btnDaysSlabs_AddRow' class='AncHomePage XXSmall' "
        + " style='visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
        + " href='javascript:DaysSlabs_Add(2)'>Add</a>&nbsp;";
    DaysSlabs_putHeading(sVal);
    // -----------------------------------------------------------------

    // ------- Load List -----------------------------------------------
    if (DaysSlabs_List != null && DaysSlabs_List.length > 0) {
        for (i = 0; i < DaysSlabs_List.length; i++)
        { DaysSlabs_addItem('>=|' + DaysSlabs_List[i]); }
    }
    else { DaysSlabs_addItem('>=|0'); }

    DaysSlabs_CheckSlabs();
    // -----------------------------------------------------------------

    // ------- Set Index -----------------------------------------------
    DaysSlabs_SetIndex(DaysSlabs_Heading_Rows);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function DaysSlabs_SetIndex(iNewIndex) {
    if (iNewIndex == DaysSlabs_ListIndex) return;
    DaysSlabs_ListIndex = iNewIndex;
    jsTableSelectRow(tblDaysSlabs, iNewIndex, DaysSlabs_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function DaysSlabs_putHeading(sHeading) {
    if (tblDaysSlabs == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblDaysSlabs.rows[0];
    if (objRow == undefined) {
        objRow = tblDaysSlabs.insertRow(DaysSlabs_Records);
        DaysSlabs_Records++;
    }
    DaysSlabs_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    DaysSlabs_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "60%" : "40%");
        sAlign = ((i == 0) ? "left" : "right");
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function DaysSlabs_addItem(sText) {
    if (tblDaysSlabs == null) return;

    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    DaysSlabs_Cols = 2;

    iRow = DaysSlabs_Records;
    objRow = tblDaysSlabs.insertRow(iRow);
    DaysSlabs_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    objCell = objRow.insertCell(0);
    sHTML = "<span id='spnDaysSlabs_Sign_" + (iRow) + "' class='questext2'>&nbsp;" + aCells[0] + "&nbsp;</span>"
        + "&nbsp;<input type=text id='txtDaysSlabs_Days_" + (iRow) + "' name='txtDaysSlabs_Days_" + (iRow) + "' maxlength=10 "
            + " value='" + getInteger(aCells[1]) + "' class='InputBorder questext2' style='width:60px; text-align:right; background-color: transparent;' "
            + " onchange='DaysSlabs_OnDayChange(" + (iRow) + ")' />";

    objCell.innerHTML = sHTML;
    objCell.colSpan = "2";
    jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", "middle", "100%");
    jsTableSetCellBorder(objCell, 1, 1, 0, 1);

    objRow.setAttribute("onclick", "DaysSlabs_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function DaysSlabs_Add(jCalledFrom) {
    DaysSlabs_addItem('>=|0');
    DaysSlabs_CheckSlabs();

    // --- Focus on New Row ----------------
    DaysSlabs_SetIndex(getInteger(DaysSlabs_Records) - 2);
    var oTxt = GetObjectByID('txtDaysSlabs_Days_' + (getInteger(DaysSlabs_Records) - 2));
    if (oTxt != null) oTxt.focus();
}
function DaysSlabs_OnDayChange(jIdx) {
    var sTxt = 'txtDaysSlabs_Days_' + (jIdx);
    SetValueByID(sTxt, '', getInteger(GetValueByID(sTxt)))

    DaysSlabs_CheckSlabs();
}

function DaysSlabs_CheckSlabs() {
    var i, sVal, sTxt, iDay = 0;

    for (i = DaysSlabs_Heading_Rows; i < DaysSlabs_Records; i++) {
        sVal = ((i < DaysSlabs_Records - 1) ? "<=" : ">&nbsp;&nbsp;");
        SetValueByID('spnDaysSlabs_Sign_' + i, 'html', sVal);

        oTxt = GetObjectByID('txtDaysSlabs_Days_' + i);
        if (oTxt != null) {
            oTxt.readOnly = ((i < DaysSlabs_Records - 1) ? false : true);
            if (i == DaysSlabs_Records - 1)
                oTxt.value = iDay;
            if (getInteger(oTxt.value) > iDay) iDay = getInteger(oTxt.value);
        }
    }
}

function DaysSlabs_Save() {
    var i, iDay, j = 0, str = '', aDay = new Array();

    for (i = DaysSlabs_Heading_Rows; i < DaysSlabs_Records; i++) {
        iDay = getInteger(GetValueByID('txtDaysSlabs_Days_' + i));
        if (DaysSlabs_DaysSlabMode == 1 || iDay > 0) aDay[j++] = iDay;
    }

    aDay = aDay.sort(CompareInteger);
    for (i = 0; i < aDay.length; i++) {
        if (aDay[i] > 0 && (i == 0 || aDay[i] > aDay[i - 1]))
            str += (IsBlank(str) ? '' : '~') + aDay[i];
    }
    if (aDay.length > 0) str += (IsBlank(str) ? '' : '~') + aDay[aDay.length - 1];
    return str;
}
// ================================================================================================
