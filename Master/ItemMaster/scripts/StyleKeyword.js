// ============= Constants ========================================================================
//------ Constants ------//
var tblStyleKeyword = null;
var StyleKeyword_Cols = 0;
var StyleKeyword_Heading_Rows = 0;
var StyleKeyword_Records = 0;

var StyleKeyword_ListIndex = -1;
var StyleKeyword_Mode = 0;

function StyleKeyword_setVars(iMode, iScreenType) {

    var sVal, sAnchor;

    StyleKeyword_Mode = iMode;

    tblStyleKeyword = GetObjectByID('StyleKeyword_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:StyleKeyword_Add()";

    sVal = "S. No."
            + "|<a class='AncHomePage' " + ((StyleKeyword_Mode > 0) ? "href=" + sAnchor + "" : "") + ">Keyword</a>";

    StyleKeyword_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function StyleKeyword_SetIndex(iNewIndex) {
    if (iNewIndex >= StyleKeyword_Records) return;
    if (iNewIndex == StyleKeyword_ListIndex) return;
    StyleKeyword_ListIndex = iNewIndex;
    jsTableSelectRow(tblStyleKeyword, iNewIndex, StyleKeyword_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StyleKeyword_putHeading(sHeading) {
    if (tblStyleKeyword == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblStyleKeyword.rows[0];
    if (objRow == undefined) {
        objRow = tblStyleKeyword.insertRow(StyleKeyword_Records);
        StyleKeyword_Records++;
    }
    StyleKeyword_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    StyleKeyword_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "1%" : "99%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 0) ? 1 : 0), 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function StyleKeyword_addItem(sRowID, sKeyword) {
    if (tblStyleKeyword == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = StyleKeyword_Records;
    objRow = tblStyleKeyword.insertRow(iRow);
    StyleKeyword_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - StyleKeyword_Heading_Rows);

    for (i = 0; i < StyleKeyword_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - StyleKeyword_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdStyleKeyword_pRowID_" + iRow + "' name='hdStyleKeyword_pRowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1: 			// Key Word
                sHTML = "<input type='text' id='txtStyleKeyword_Keyword_" + iRow + "' name='txtStyleKeyword_Keyword_" + iRow + "'  maxlength='100' "
                        + " value='" + sKeyword + "' class='InputNoBorder questext2' style='width:99%;background-color:transparent' />"
              break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "1%" : "99%");
        sAlign = ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 0) ? 1 : 0), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "StyleKeyword_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function StyleKeyword_Add() {
    StyleKeyword_addItem('', '');

    // --- Focus on New Row ----------------
    StyleKeyword_SetIndex(getInteger(StyleKeyword_Records) - 1);
    SetAttributeByID('txtStyleKeyword_Keyword_' + (getInteger(StyleKeyword_Records) - 1), '', 'focus', '');
}


function StyleKeyword_Save() {
    var k, str = '', allDate = '', oneDate = '', jFldSep = '|';
    for (i = StyleKeyword_Heading_Rows; i < StyleKeyword_Records; i++) {
        if (!IsBlank(GetValueByID('txtStyleKeyword_Keyword_' + i))) { //
            oneDate = '|' + GetValueByID('txtStyleKeyword_Keyword_' + i) + '|';
            if (allDate.indexOf(oneDate) >= 0) {
                alert("The Keyword " + GetValueByID('txtStyleKeyword_Keyword_' + i) + " is already defined.");
                SetAttributeByID('txtStyleKeyword_Keyword_' + i, '', 'select', '');
                StyleKeyword_SetIndex(i);
                return false;
            }
            allDate += oneDate;
        }
        str = str + ((str == '') ? "" : "~")
                    + GetValueByID('hdStyleKeyword_pRowID_' + i) 
                    + jFldSep + GetValueByID('txtStyleKeyword_Keyword_' + i);
    }
    SetValueByID('hdStyleKeyword_Save', '', str);
    return true;
}
// ================================================================================================
