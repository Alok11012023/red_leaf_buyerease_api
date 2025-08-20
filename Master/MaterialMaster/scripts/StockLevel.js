// ============= Constants ========================================================================
//------ Constants ------//
var tblStockLevel = null;
var StockLevel_Cols = 0;
var StockLevel_Heading_Rows = 0;
var StockLevel_Records = 0;
var StockLevel_IsColor = 0;
var StockLevel_IsWidth = 0;
var StockLevel_ContactType = 0;
var StockLevel_ScreenType = 0;
var StockLevel_IsRMStock = 0;

var StockLevel_ListIndex = -1;
var StockLevel_Mode = 0;

function StockLevel_setVars(iMode, iScreenType, iIsColor, iIsWidth, iContactType, iIsRMStock) {
    var sVal, sHelpAnchor = '';

    StockLevel_Mode = iMode;
    StockLevel_IsColor = iIsColor;
    StockLevel_IsWidth = iIsWidth;
    StockLevel_ContactType = iContactType;
    StockLevel_ScreenType = iScreenType;
    StockLevel_IsRMStock = iIsRMStock;

    tblStockLevel = GetObjectByID('StockLevel_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:jsCallMasterForm('" + ((StockLevel_ContactType > 0) ? "" : "010") + "')"; 
    sVal = "Sr. "
        + ((StockLevel_IsColor > 0) ? ((StockLevel_Mode > 0) ? "|<a class='AncHomePage XXSmall' href=" + sAnchor + ">" : "|")
        + "Color" + ((StockLevel_Mode > 0) ? "</a>" : "") : "")
        + ((StockLevel_IsWidth > 0) ? "|Width" : "")
        + "|Stock Level<sup>&nbsp;MIN&nbsp;</sup>";
  
    StockLevel_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function StockLevel_SetIndex(iNewIndex) {
    if (iNewIndex >= StockLevel_Records) return;
    if (iNewIndex == StockLevel_ListIndex) return;
    StockLevel_ListIndex = iNewIndex;
    jsTableSelectRow(tblStockLevel, iNewIndex, StockLevel_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StockLevel_putHeading(sHeading) {
if (tblStockLevel == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblStockLevel.rows[0];
    if (objRow == undefined) {
        objRow = tblStockLevel.insertRow(StockLevel_Records);
        StockLevel_Records++;
    }
    StockLevel_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    StockLevel_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0) ? "1%" :((i == 1) ? "49%" : "25%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small","center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function StockLevel_addItem(sPRowID, sColorID, sColorName, sWidth, sMinStock) {
if (tblStockLevel == null) return;

var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor;

    iRow = StockLevel_Records;
    objRow = tblStockLevel.insertRow(iRow);
    StockLevel_Records++;
    StockLevel_Cols = 4;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID))
        sPRowID = "New " + (iRow - StockLevel_Heading_Rows);

    for (i = 0, iCol = 0; i < StockLevel_Cols; i++) {
        if (i == 1 && StockLevel_IsColor <= 0) continue;
        if (i == 2 && StockLevel_IsWidth <= 0) continue;

        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - StockLevel_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='txtStockLevel_SLColor2_" + iRow + "' name='txtStockLevel_SLColor2_" + iRow + "' onfocus='checkColorSelected(" + (iRow) + ")' value='' style='width:0px; height:0px' />"
                        + "<input type='hidden' name='hdStockLevel_SLColorID_" + iRow + "' id='hdStockLevel_SLColorID_" + iRow + "' value='" + sColorID + "' />"
                        + "<input type='hidden' id='hdStockLevel_CpRowID_" + iRow + "' name='hdStockLevel_CpRowID_" + iRow + "' value='" + sPRowID + "' />"
                        + "<input type='button' name='btnStockLevel_AddRow_" + iRow + "' id='btnStockLevel_AddRow_" + iRow + "' onclick='StockLevel_HelpSelected(" + iRow + ")' style='width:0px;height:0px;visibility:hidden' />";
                break;

            case 1:  // Color Name  
                sHelpAnchor = "javascript:jsOpenHelp('252','hdStockLevel_AddRowDs','hdStockLevel_AddRowID','btnStockLevel_AddRow_" + iRow + "','',-1,6)";

                sHTML = "<input type='text' id='txtStockLevel_SLColor_" + iRow + "' name='txtStockLevel_SLColor_" + iRow + "' class='InputNoBorder questext2' " + ((StockLevel_Mode < 1) ? " readonly " : " "
                        + " onchange='StockLevel_ColorFed(" + (iRow) + ")' ") + " value='" + sColorName + "' style='width:80%;background-color:transparent' />";
                if (StockLevel_Mode > 0) sHTML += "<img name='imgStockLevel_SLColor_" + iRow + "' id='imgStockLevel_SLColor_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (StockLevel_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + " onclick=" + sHelpAnchor + " src='" + jRootPath + "/sysImages/help.gif' />";

                sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                + " " + ((StockLevel_Mode > 0) ? true : false) + ", 'imgStockLevel_SLColor_" + iRow + "', 'imgStockLevel_SLColor_" + iRow + "', ##SHOW##)";

                objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//

                break;
            case 2: // Width
                sHTML = "<input type='text' id='txtStockLevel_SLWidth_" + iRow + "' name='txtStockLevel_SLWidth_" + iRow + "' style='width:100%; text-align:right;background-color:transparent' onblur='checkNumeric(this,0)'  class='InputNoBorder questext2'  value='" + sWidth + "' />";
                break;

            case 3: // Min Stock
                sHTML = "<input type='text' name='txtStockLevel_SLMinStock_" + iRow + "' id='txtStockLevel_SLMinStock_" + iRow + "' maxlength=10 value='" + sMinStock + "' " + ((StockLevel_Mode < 1) ? " readOnly " : " onblur='checkNumeric(this,0)' ") + " class='InputNoBorder questext2' style='width:100%; text-align:right;background-color:transparent' />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "1%" : ((i == 1) ? "49%" : "25%"));
        sAlign = ((i == 1) ? "left" : ((i == 0) ? "center" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for


    objRow.setAttribute("onclick", "StockLevel_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function StockLevel_Save() {
    var i, str = '', jFldSep = '|', jColorWidthStringAll = '', jColorWidthString = '', jMsg, obj;

    if (StockLevel_IsRMStock == 0) return true;

    if ((StockLevel_IsColor + StockLevel_IsWidth) == 0) {
        str = '';
        str += GetValueByID('txtItemStockRowID');
        str += jFldSep + '' + jFldSep + '' + jFldSep + '' + jFldSep;
        str += GetValueByID('txtItemMinStock');
        SetValueByID('hdStockLevel', '', str);
        return true;
    }

    for (i = StockLevel_Heading_Rows; i < StockLevel_Records; i++) {
        // Check Duplicate
        if (getNumeric(GetValueByID('txtStockLevel_SLMinStock_' + i)) > 0) {
            jColorWidthString = '';
            jMsg = '';
            //txtStockLevel_SLColor_
            jMsg += 'Color: ' + (IsBlank(GetValueByID('txtStockLevel_SLColor_' + i)) ? 'NONE' : GetValueByID('txtStockLevel_SLColor_' + i));
            jColorWidthString += (IsBlank(GetValueByID('txtStockLevel_SLColor_' + i)) ? 'NONE' : GetValueByID('txtStockLevel_SLColor_' + i))
	                          + jFldSep + (IsBlank(GetValueByID('hdStockLevel_SLColorID_' + i)) ? 'NONE' : GetValueByID('hdStockLevel_SLColorID_' + i)); //hdStockLevel_SLColorID_
            obj = GetObjectByID('txtStockLevel_SLColor_' + i);


            //str += jFldSep;

            jColorWidthString += (IsBlank(GetValueByID('txtStockLevel_SLWidth_' + i)) ? 'Assorted' : GetValueByID('txtStockLevel_SLWidth_' + i)); //txtStockLevel_SLWidth_
            jMsg += (IsBlank(jMsg) ? '' : ' & ') + 'Width: ' + (IsBlank(GetValueByID('txtStockLevel_SLWidth_' + i)) ? 'NONE' : GetValueByID('txtStockLevel_SLWidth_' + i));
            obj = GetObjectByID('txtStockLevel_SLWidth_' + i);


            if (jColorWidthStringAll.indexOf(jColorWidthString) >= 0) {
                alert("The Stock Level for " + jMsg + " is already defined.\n\nCannot define the Stock level again.")
                obj.focus();
                return false;
            }
            jColorWidthStringAll += jColorWidthString + '|';
        }
        // Build String
        str += ((str == '') ? "" : "~") + GetValueByID('hdStockLevel_CpRowID_' + i); //
        str += jFldSep;
        str += GetValueByID('txtStockLevel_SLColor_' + i); //
        str += jFldSep;
        str += GetValueByID('hdStockLevel_SLColorID_' + i);
        str += jFldSep;
        str += GetValueByID('txtStockLevel_SLWidth_' + i);
        str += jFldSep + GetValueByID('txtStockLevel_SLMinStock_' + i);
    }
    SetValueByID('hdStockLevel', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function StockLevel_Add() {
var obj;
    StockLevel_addItem('', '', '', '0', '0');

    // --- Focus on New Row ----------------
    StockLevel_SetIndex(getInteger(StockLevel_Records) - 1);
    obj  = GetValueByID('txtStockLevel_SLColor_' + (getInteger(StockLevel_Records) - 1));
    if (obj != null) {
        SetAttributeByID('txtStockLevel_SLColor_' + (getInteger(StockLevel_Records) - 1), '', 'focus', '');
    }
    else {
        obj = GetValueByID('txtStockLevel_SLWidth_' + (getInteger(StockLevel_Records) - 1));
        if (obj != null) {
            SetAttributeByID('txtStockLevel_SLWidth_' + (getInteger(StockLevel_Records) - 1), '', 'focus', '');
        }
        else {
            SetAttributeByID('txtStockLevel_SLMinStock_' + (getInteger(StockLevel_Records) - 1), '', 'focus', '');
        }
    }
}

function StockLevel_HelpSelected(jIndex) {
    var i, oTxt, jColorID, jColorDescr;

    jColorDescr = GetValueByID('hdStockLevel_AddRowDs');
    jColorID = GetValueByID('hdStockLevel_AddRowID');
    if (IsBlank(jColorID)) return;
    
    SetValueByID('hdStockLevel_AddRowID', '', ''); SetValueByID('hdStockLevel_AddRowDs', '', '');

    SetValueByID('txtStockLevel_SLColor_' + (jIndex), '', jColorDescr);
    SetValueByID('hdStockLevel_SLColorID_' + (jIndex), '', jColorID);

    // --- Focus on New Row ----------------
    StockLevel_SetIndex(jIndex);
}

function StockLevel_ColorFed(jIdx) {
    if (AjaxObj == null) return;

    var jColorString = '';
    jColorString = AjaxObj.GetColorID(GetValueByID('txtStockLevel_SLColor_' + (jIdx)), "").value;
    arrColor = jColorString.split('|!|');
    if (arrColor.length > 1) {
        if (!IsBlank(arrColor[1])) SetValueByID('txtStockLevel_SLColor_' + (jIdx),'',arrColor[0]);
        SetValueByID('hdStockLevel_SLColorID_' + (jIdx),'',arrColor[1]);
        SetAttributeByID('txtStockLevel_SLColor_' + (jIdx), '', 'color', (IsBlank(arrColor[1]) ? 'red' : ''));
    }
}
// ================================================================================================
