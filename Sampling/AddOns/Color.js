// ============= Constants ========================================================================
//------ Constants ------//
var tblColor = null;
var Color_Cols = 0;
var Color_Heading_Rows = 0;
var Color_Records = 0;
var Color_DefaultColor = "";
var Color_Applicable = 0;

var Color_ListIndex = -1;
var Color_Mode = 0;

function Color_setVars(iMode, iScreenType, sDefaultColor, iColorApplicable) {
    var sVal, sAnchor = '';

    Color_Mode = iMode;
    Color_DefaultColor = sDefaultColor;
    Color_Applicable = iColorApplicable;

    tblColor = GetObjectByID('Color_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:jsCallMasterForm('010')";

    sVal = "S No."
           + "|<a class='AncHomePage XXSmall' href=" + sAnchor + ">Color</a>"
           + "|Default|Remove";

    Color_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Color_SetIndex(iNewIndex) {
    if (iNewIndex >= Color_Records) return;
    if (iNewIndex == Color_ListIndex) return;
    Color_ListIndex = iNewIndex;
    jsTableSelectRow(tblColor, iNewIndex, Color_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Color_putHeading(sHeading) {
if (tblColor == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblColor.rows[0];
    if (objRow == undefined) {
        objRow = tblColor.insertRow(Color_Records);
        Color_Records++;
    }
    Color_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Color_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i==0)? "1%" :((i == 1) ? "79%" : "10%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
function Color_addItem(sPRowID, sColorID, sColorDescr, iRemoveFlag) {
    if (tblColor == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Color_Records;
    objRow = tblColor.insertRow(iRow);
    Color_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID)) sPRowID = 'New ' + (iRow - Component_Heading_Rows);

    for (i = 0; i < Color_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Color_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML +=    "<input type='hidden' id='hdColor_pRowID_" + iRow + "' name='hdColor_pRowID_" + iRow + "' value='" + sPRowID + "' />"
		                    + "<input type='hidden' id='hdColor_ColorID_" + iRow + "' name='hdColor_ColorID_" + iRow + "' value='" + sColorID + "' />";
                break;

            case 1:  // Color
                sHTML = "<input type='text' name='txtColor_Descr_" + iRow + "' id='txtColor_Descr_" + iRow + "' value='" + sColorDescr + "' readOnly class='InputNoBorder questext2' "
                        +"style='background-color:transparent;width:100%' />";
		                      
		        break;
		    case 2: // Default Color
		        sHTML = "<input type='radio' id='optColor_Default_" + iRow + "' name='optColor_Default' " + ((sColorID == Color_DefaultColor || iRow < 2) ? " checked " : " ") + " " + ((Color_Mode < 1) ? " disabled " : "")
                         + " value='" + sColorID + "' />";
                break;
            case 3: // Remove
                sHTML = "<input type='checkbox' id='ChkColor_Remove_" + iRow + "' name='ChkColor_Remove_" + iRow + "' style=width: 10px " + ((Color_Mode < 1) ? " disabled " : "")
                       + " " + ((iRemoveFlag == 1) ? " checked " : "") + " value='" + sPRowID + "' />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "1%" : ((i == 1) ? "79%" : "10%"));
        sAlign = ((i == 1) ? "left" : ((i >= 2) ? "center" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "Color_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function Color_Save() {
    var i, strColorDetail = '', jCnt = 0, jDefPOS = -1;
    if (Color_Applicable != 1) return;
    for (i = Color_Heading_Rows; i < Color_Records; i++) {
        if (!GetValueByID('ChkColor_Remove_' + (i), 'chk')) jCnt += 1;
        strColorDetail = strColorDetail + ((strColorDetail == '') ? "" : "~") +
				            GetValueByID('hdColor_pRowID_' + (i)) +
				            '|' + GetValueByID('hdColor_ColorID_' + (i)) + 
				            '|' + GetValueByID('txtColor_Descr_' + (i)) + 
				            '|' + GetValueByID('optColor_Default_' + (i),'nchk') + 
				            '|' + GetValueByID('ChkColor_Remove_' + (i), 'nchk');
    }
    if (jCnt < 1) {
        alert('Please define at least one color');
        return false;
    }

    SetValueByID('hdColor_Save', '', strColorDetail);
    return true; 	
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Color_HelpSelected() {
    var i, oTxt, strColorID, strColorDescr, sColor, sID;

    strColorDescr = GetValueByID('hdColor_AddRowDs');
    strColorID = GetValueByID('hdColor_AddRowID');
    if (IsBlank(strColorID)) return;

    SetValueByID('hdColor_AddRowID', '', ''); SetValueByID('hdColor_AddRowDs', '', '');

    arrHelp = strColorID.split('|');
    if (arrHelp.length < 2) return;
    sColor = arrHelp[0];
    sID = arrHelp[1];

    // --- Check If Duplicate --------------
    for (i = Color_Heading_Rows; i < Color_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdColor_ColorID_' + i) == sID) {
            Color_SetIndex(i);
            SetValueByID('ChkColor_Remove_' + i, 'chk', false);
            return;
        }        
    }

    // --- Insert Row ----------------------
    Color_addItem('', sID, sColor, 0);

    // --- Focus on New Row ----------------
    Color_SetIndex(Color_Records - 1);
//    oTxt = GetObjectByID('txtColor_ColorName_' + (getInteger(Color_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ===== Build Color List for BOM =================================================================
function ColorMatrix_BuildListOfSelectedColors() {
    var strVal = '';
    SetValueByID('hdSampleColorList', '', '');
    for (i = Color_Heading_Rows; i < Color_Records; i++) {
        if (GetValueByID('ChkColor_Remove_' + i, 'chk')) continue;
        //if (!GetValueByID('chkColorMatrix_Include_' + i, 'chk')) continue;
        strVal += ((strVal == '') ? "" : "|")
           + GetValueByID('txtColor_Descr_' + i, '')
           + '~' + GetValueByID('hdColor_ColorID_' + i)
    }
    SetValueByID('hdSampleColorList', '', strVal);
}
// ================================================================================================