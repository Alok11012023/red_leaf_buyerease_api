// ============= Constants ========================================================================
//------ Constants ------//
var tblColorMatrix = null;
var ColorMatrix_Cols = 0;
var ColorMatrix_Heading_Rows = 0;
var ColorMatrix_Records = 0;
var ColorMatrix_IsColor = 0;

var ColorMatrix_ListIndex = -1;
var ColorMatrix_Mode = 0;

function ColorMatrix_setVars(iMode, iScreenType, iIsColor) {

    var sVal, sHelpAnchor;

    ColorMatrix_Mode = iMode;
    ColorMatrix_IsColor = iIsColor;
    tblColorMatrix = GetObjectByID('ColorMatrix_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "S. No."
	    + "|<input type='checkBox' name='chkColorMatrix_SelectAll' id='chkColorMatrix_SelectAll' onclick='ColorMatrix_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|<a class='AncHomePage' href=javascript:jsCallMasterForm('010')>Color</a>"
        + "|Display Name|Ref. Code|Is Consolidated<br />Size Pack"

    ColorMatrix_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ColorMatrix_SetIndex(iNewIndex) {
    if (iNewIndex >= ColorMatrix_Records) return;
    if (iNewIndex == ColorMatrix_ListIndex) return;
    ColorMatrix_ListIndex = iNewIndex;
    jsTableSelectRow(tblColorMatrix, iNewIndex, ColorMatrix_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ColorMatrix_putHeading(sHeading) {
    if (tblColorMatrix == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblColorMatrix.rows[0];
    if (objRow == undefined) {
        objRow = tblColorMatrix.insertRow(ColorMatrix_Records);
        ColorMatrix_Records++;
    }
    ColorMatrix_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ColorMatrix_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1) ? "2%" : "24%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ColorMatrix_addItem(sRowID, sColorID, sColorDescr, sColorDisplayDescr, sIntroCode, iSizePack, iSelected) {
    if (tblColorMatrix == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = ColorMatrix_Records;
    objRow = tblColorMatrix.insertRow(iRow);
    ColorMatrix_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New' + (iRow - ColorMatrix_Heading_Rows);

    for (i = 0; i < ColorMatrix_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ColorMatrix_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden'  id='hdColorMatrix_RowID_" + iRow + "' name='hdColorMatrix_RowID_" + iRow + "' value='" + sRowID + "'/>"
                      + "<input type='hidden' id='hdColorMatrix_ColorID_" + iRow + "' name='hdColorMatrix_ColorID_" + iRow + "'  value='" + sColorID + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkColorMatrix_Include_" + iRow + "' name='chkColorMatrix_Include_" + iRow + "'" + ((ColorMatrix_Mode < 1) ? " disabled " : "")
                        + " " + ((iSelected == 1) ? " checked " : "") + " value='1') />";
                break;
            case 2:         // Name
                sHTML = "<a id='ancColorMatrix_ColorName_" + iRow + "' name='ancColorMatrix_ColorName_" + iRow + "' "
                    + " class='questext2' " + (ColorMatrix_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkColorMatrix_Include_" + iRow + "') >" + sColorDescr + "</a>&nbsp;";

                break;
            case 3: 			// Color Display Name
                sHTML = "<input type='text' name='txtColorMatrix_ColorDisplayName_" + iRow + "' id='txtColorMatrix_ColorDisplayName_" + iRow + "' "
                        + ((ColorMatrix_Mode > 0) ? '' : 'readonly') + " value='" + sColorDisplayDescr + "' "
                        + "maxlength=100 class='InputNoBorder questext2' style='width:99%;background-color:transparent' />";
                break;
            case 4: 			// Intro Code
                sHTML = "<input type='text' name='txtColorMatrix_IntroCode_" + iRow + "' id='txtColorMatrix_IntroCode_" + iRow + "' "
                        + ((ColorMatrix_Mode > 0) ? '' : 'readonly') + " value='" + sIntroCode + "' "
                        + "maxlength=100 class='InputNoBorder questext2' style='width:99%;background-color:transparent' />";
                break;
            case 5: 			// Size Pack
                sHTML = "<input type='checkbox' id='chkColorMatrix_SizePack_" + iRow + "' name='chkColorMatrix_SizePack_" + iRow + "' "
                        + (getNumeric(iSizePack) > 0 ? " checked " : "") + " value='" + sRowID + "' " + ((ColorMatrix_Mode > 0) ? '' : 'disabled') + " />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "2%" : "24%");
        sAlign = ((i == 0 || i == 1 || i == 5) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 1) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "ColorMatrix_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkColorMatrix_SelectAll', 'chk', 'visibility', (ColorMatrix_Mode > 0 && ColorMatrix_Records > ColorMatrix_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ColorMatrix_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkColorMatrix_Include', 'chk', IsChecked, ColorMatrix_Records, false);
}


function ColorMatrix_AddColorMatrix() {
    if (ColorMatrix_Mode < 1) return;
    jsOpenHelp('781', 'hdColorMatrix_AddRowDs', 'hdColorMatrix_AddRowID', 'btnColorMatrix_AddRow', '', -1, 1);
}


function ColorMatrix_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('hdColorMatrix_AddRowDs');
    sID = GetValueByID('hdColorMatrix_AddRowID');
    SetValueByID('hdColorMatrix_AddRowID', '', ''); SetValueByID('hdColorMatrix_AddRowDs', '', '');
    if (IsBlank(sID)) return;

    aVal = sID.split('|');
    if (aVal.length < 2) return;

    // --- Check If Duplicate --------------
    for (i = ColorMatrix_Heading_Rows; i < ColorMatrix_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdColorMatrix_ColorID_' + i)) == allTrim(aVal[1])) {
            ColorMatrix_SetIndex(i);
            SetValueByID('chkColorMatrix_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    ColorMatrix_addItem('', allTrim(aVal[1]), strTrans(sDs, "'", "&#39;"), strTrans(sDs, "'", "&#39;"), '', 0, 1);


    // --- Focus on New Row ----------------
    ColorMatrix_SetIndex(ColorMatrix_Records - 1);
    SetAttributeByID('txtColorMatrix_ColorDisplayName_' + (getInteger(ColorMatrix_Records) - 1), '', 'select', '');

}

function ColorMatrix_Save() {
    if (ColorMatrix_IsColor < 1) return true;
    var i, str = '';
    for (i = ColorMatrix_Heading_Rows; i < ColorMatrix_Records; i++) {
        str += ((str == '') ? "" : "~")
            + GetValueByID('hdColorMatrix_RowID_' + i)
            + '|' + GetValueByID('hdColorMatrix_ColorID_' + i)
            + '|' + GetValueByID('ancColorMatrix_ColorName_' + i, 'html')
            + '|' + GetValueByID('txtColorMatrix_ColorDisplayName_' + i)
            + '|' + GetValueByID('txtColorMatrix_IntroCode_' + i)
            + '|' + GetValueByID('chkColorMatrix_SizePack_' + i, 'nchk')
            + '|' + GetValueByID('chkColorMatrix_Include_' + i, 'nchk');
    }
    SetValueByID('hdColorMatrix_Save', '', str);
    return true;
}

// ================================================================================================

// ===== Build Color List for BOM =================================================================
function ColorMatrix_BuildListOfSelectedColors() {
    var strVal = '';
    SetValueByID('hdStyleColorList', '', '');
    for (i = ColorMatrix_Heading_Rows; i < ColorMatrix_Records; i++) {
        if (!GetValueByID('chkColorMatrix_Include_' + i, 'chk')) continue;
        strVal += ((strVal == '') ? "" : "|")
           + GetValueByID('ancColorMatrix_ColorName_' + i, 'html')
           + '~' + GetValueByID('hdColorMatrix_ColorID_' + i)
    }
    SetValueByID('hdStyleColorList', '', strVal);
}
// ================================================================================================

