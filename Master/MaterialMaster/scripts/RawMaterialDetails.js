// ============= Constants ========================================================================
//------ Constants ------//
var tblRawMaterial = null;
var RawMaterial_Cols = 0;
var RawMaterial_Heading_Rows = 0;
var RawMaterial_Records = 0;
var RawMaterial_ListIndex = -1;
var RawMaterial_ItemData = new Array();

function RawMaterial_setVars(iMode, iScreenType) {
    var sVal;

    tblRawMaterial = GetObjectByID('RawMaterial_Table');

    // ------- Put Heading ---------------------------------------------
    RawMaterial_Cols = 8;
    sVal = "Sr.No.||Raw Materials|Add on Info|Rate|Qty(In)|Qty|Wastage";  // |Net Qty
    RawMaterial_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function RawMaterial_SetIndex(iNewIndex) {
    if (iNewIndex >= RawMaterial_Records) return;
    if (iNewIndex == RawMaterial_ListIndex) return;
    RawMaterial_ListIndex = iNewIndex;
    jsTableSelectRow(tblRawMaterial, iNewIndex, RawMaterial_Heading_Rows);
    
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function RawMaterial_putHeading(sHeading) {
    if (tblRawMaterial == null) return;

    var i, iWidth, objRow, objCell, aCells,check;

    jsTableClearRows(objRow);

    // ------- Header Row ---------------------------------------------------
    objRow = tblRawMaterial.rows[RawMaterial_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblRawMaterial.insertRow(RawMaterial_Records);
        RawMaterial_Records++;
    }
    RawMaterial_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "5%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    
    SetValueByID('hdDuplicateRawMaterial','', '__');
   
    // -----------------------------------------------------------------
}

function RawMaterial_addItem(sRawMaterialID, sRawMaterialDescr, sAddOnInfo, iRate,iQtyIn,iQty, iWastepage,sNetQty, iSelected) {
    if (tblRawMaterial == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, strRMaterialList, n, strcboChange;
    // Check Duplicate Raw Material...
    strRMaterialList = GetValueByID("hdDuplicateRawMaterial");
    n = strRMaterialList.indexOf(sRawMaterialID);
    if (n > -1) {
        alert("Duplicate Raw Material Not Allow..!!");
        return;
    }
    iRow = RawMaterial_Records;
    objRow = tblRawMaterial.insertRow(iRow);
    RawMaterial_Records++;

    objRow.setAttribute("id", "trRawMaterial_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < RawMaterial_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - RawMaterial_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdRawMaterial_Descr_" + (iRow) + "' id='hdRawMaterial_Descr_" + (iRow) + "' value='" + sRawMaterialDescr + "' />";
                sHTML += "<input type='hidden' name='hdRawMaterial_ID_" + (iRow) + "' id='hdRawMaterial_ID_" + (iRow) + "' value='" + sRawMaterialID + "' />";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' title='Include / Exclude' id='chkRawMaterial_Include_" + iRow + "' name='chkRawMaterial_Include_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // Process                
                sHTML = "<input type='text' name='txtRawMaterial_Descr_" + iRow + "' id='txtRawMaterial_Descr_" + iRow + "' "
                + " value='" + sRawMaterialDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' />";
                break;
            case 3:             // AddOn Info                
                sHTML = "<input type='text' name='txtRawMaterial_AddOnInfo_" + iRow + "' id='txtRawMaterial_AddOnInfo_" + iRow + "' "
                + " maxlength='500' value='" + sAddOnInfo + "' " + " "
                + " class='InputNoBorder questext2' style='text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 4:             // Rate                
                sHTML = "<input type='text' name='txtRawMaterial_Rate_" + iRow + "' id='txtRawMaterial_Rate_" + iRow + "' "
                + " maxlength=10 value='" + iRate + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 5:             // Qty in    
                sHTML = "<select id='cboQtyIn_" + iRow + "' name='cboQtyIn_" + iRow + "' class='InputBorder questext2' onchange='cboSelectChange("+iRow+ ")'> "
                + " <option value='0'>Value</option> "
                + " <option value='1'>Percent</option>"
                + " </select> "
                + " <input type='hidden' id='hdQtyIn_" + iRow + "' name='hdQtyIn_" + iRow + "' value='" + iQtyIn + "' /> ";
                break;
            case 6:             // Qty                
                sHTML = "<input type='text' name='txtRawMaterial_Qty_" + iRow + "' id='txtRawMaterial_Qty_" + iRow + "' "
                + " maxlength=10 value='" + iQty + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 7:             // Wastage                
                sHTML = "<input type='text' name='txtRawMaterial_Wastage_" + iRow + "' id='txtRawMaterial_Wastage_" + iRow + "' "
                + " maxlength=10 value='" + iWastepage + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
//            case 8:             // Net Qty                
//                sHTML = "<input type='text' name='txtRawMaterial_NetQty_" + iRow + "' id='txtRawMaterial_NetQty_" + iRow + "' "
//                + " maxlength=10 value='" + sNetQty + "' " + " "
//                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
//                break;
            default:
                continue;
                break;
               
                
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";

        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "RawMaterial_SetIndex(" + iRow + ");"); 	//-- assign listindex --//

    SetValueByID("hdDuplicateRawMaterial", '', GetValueByID("hdDuplicateRawMaterial") + sRawMaterialID + "__");
    SetComboValue(iRow);
}

// ============= Save Data ========================================================================
function RawMaterial_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = RawMaterial_Heading_Rows; i < RawMaterial_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdRawMaterial_ID_' + i)
		    + strFldSep + GetValueByID('hdRawMaterial_Descr_' + i)
		    + strFldSep + GetValueByID('txtRawMaterial_AddOnInfo_' + i)
            + strFldSep + GetValueByID('txtRawMaterial_Rate_' + i)
            + strFldSep + GetValueByID('hdQtyIn_' + i)
            + strFldSep + GetValueByID('txtRawMaterial_Qty_' + i)
            + strFldSep + GetValueByID('txtRawMaterial_Wastage_' + i)
            + "0" // for Net Qty
            + strFldSep + GetValueByID('chkRawMaterial_Include_' + i, 'nchk');
    }
    SetValueByID('hdRawMaterial_Save', '', str);
    return true;
}
function AddSelectedRawMaterial() {
    var sRawMaterial, sRawMaterialID, aVal;
    aVal = GetValueByID('hdRawMaterialID').split('|');
    sRawMaterialID = allTrim(aVal[0]);
    sRawMaterial = GetValueByID('txtRawMaterial');
    RawMaterial_addItem(sRawMaterialID, sRawMaterial, "", "0.00", "0", "0", "0","0", 1);
}
function cboSelectChange(iVal) {
    SetComboBoxByID('cboQtyIn_' + iVal, 'hdQtyIn_' + iVal, '')
    SetComboValue(iVal);
}
function SetComboValue(iVal) {
    var ocbo, ohd, hdValue;
    hdValue = GetValueByID('hdQtyIn_' + iVal);
    ocbo = GetObjectByID('cboQtyIn_' + iVal);
    ocbo.value = hdValue;
}