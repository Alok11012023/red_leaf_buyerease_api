// ============= Constants ========================================================================
//------ Constants ------//
var tblVendorDetails = null;
var VendorDetails_Cols = 0;
var VendorDetails_Heading_Rows = 0;
var VendorDetails_Records = 0;

var VendorDetails_ListIndex = -1;
var VendorDetails_Mode = 0;

function VendorDetails_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    VendorDetails_Mode = iMode;
    tblVendorDetails = GetObjectByID('VendorDetails_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "S. No."
	    + "|<input type='checkBox' name='chkVendorDetails_SelectAll' id='chkVendorDetails_SelectAll' onclick='VendorDetails_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|Name|Turnover in US $|Year";

    VendorDetails_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function VendorDetails_SetIndex(iNewIndex) {
    if (iNewIndex >= VendorDetails_Records) return;
    if (iNewIndex == VendorDetails_ListIndex) return;
    VendorDetails_ListIndex = iNewIndex;
    jsTableSelectRow(tblVendorDetails, iNewIndex, VendorDetails_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function VendorDetails_putHeading(sHeading) {
    if (tblVendorDetails == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblVendorDetails.rows[0];
    if (objRow == undefined) {
        objRow = tblVendorDetails.insertRow(VendorDetails_Records);
        VendorDetails_Records++;
    }
    VendorDetails_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    VendorDetails_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i==1) ? "1%" : "33%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 4) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function VendorDetails_addItem(sRowID, sClientName, sUSTurnOver, iTurnOverYear, iSelected) {
    if (tblVendorDetails == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = VendorDetails_Records;
    objRow = tblVendorDetails.insertRow(iRow);
    VendorDetails_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - VendorDetails_Heading_Rows);

    for (i = 0; i < VendorDetails_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - VendorDetails_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdVendorDetails_pRowID_" + iRow + "' name='hdVendorDetails_pRowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkVendorDetails_Include_" + iRow + "' name='chkVendorDetails_Include_" + iRow + "' style=width: 10px " + ((VendorDetails_Mode < 1) ? " disabled " : "")
                        + " " + ((iSelected == 1) ? " checked " : "") + " value='" + sRowID + "') />";
                break;
            case 2:         // Name
                sHTML = "<input type='text' id='txtVendorDetails_Client_" + iRow + "' name='txtVendorDetails_Client_" + iRow + "' maxlength=100  "
                        +"value='" + sClientName + "' " + ((VendorDetails_Mode < 1) ? " ReadOnly " : "")
                        + " class='InputNoBorder questext2' style='background-color:transparent;width:99%' />";
                break;
         
            case 3: 			// Turn Over Year
                sHTML = "<input type='text' id='txtVendorDetails_USTurnover_" + iRow + "' name='txtVendorDetails_USTurnover_" + iRow + "' maxlength=100  "
                        + "value='" + sUSTurnOver + "' " + ((VendorDetails_Mode < 1) ? " ReadOnly " : "")
                        + " class='InputNoBorder questext2' style='background-color:transparent;width:99%' />";
                break; 
            case 4: 			// Turn Over Year
                sHTML = "<input type='text' id='txtVendorDetails_TYear_" + iRow + "' name='txtVendorDetails_TYear_" + iRow + "' maxlength=100  "
                        + "value='" + iTurnOverYear + "' " + ((VendorDetails_Mode < 1) ? " ReadOnly " : "")
                        + " class='InputNoBorder questext2' style='background-color:transparent;width:99%' onblur='checkInteger(this,0)' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : "33%");
        sAlign = ((i == 0) ? "center" : ((i == 1) ? "left" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 4) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "VendorDetails_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkVendorDetails_SelectAll', 'chk', 'visibility', (VendorDetails_Mode > 0 && VendorDetails_Records > VendorDetails_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function VendorDetails_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkVendorDetails_Include', 'chk', IsChecked, VendorDetails_Records, false);
}
function VendorDetails_Add() {
    VendorDetails_addItem('', '', '', '', 1);

    // --- Focus on New Row ----------------
    VendorDetails_SetIndex(getInteger(VendorDetails_Records) - 1);
    SetAttributeByID('txtVendorDetails_Client_' + (getInteger(VendorDetails_Records) - 1), '', 'focus', '');
}


function VendorDetails_Save() {
    var i, strVendorDetail = '';
    for (i = VendorDetails_Heading_Rows; i < VendorDetails_Records; i++) {
        strVendorDetail = strVendorDetail + ((strVendorDetail == '') ? "" : "~") +
				    GetValueByID('hdVendorDetails_pRowID_' + i) +
				    '|' + GetValueByID('txtVendorDetails_Client_' + i) +
				    '|' + GetValueByID('txtVendorDetails_USTurnover_' + i) +
				    '|' + GetValueByID('txtVendorDetails_TYear_' + i) +
				    '|' + GetValueByID('chkVendorDetails_Include_' + i, 'nchk');
    }
    SetValueByID('hdVendorDetails_Save', '', strVendorDetail);
    return true;
}
// ================================================================================================
