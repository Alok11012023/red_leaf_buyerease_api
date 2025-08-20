// ============= Constants ========================================================================
//------ Constants ------//
var tblItemSetMatrix = null;
var ItemSetMatrix_Cols = 0;
var ItemSetMatrix_Heading_Rows = 0;
var ItemSetMatrix_Records = 0;
var ItemSetMatrix_ScreenType = 0;
var ItemSetMatrix_OptionID = '';
var ItemSetMatrix_ItemID = '';
var ItemSetMatrix_SizeCount = 0;

var ItemSetMatrix_ListIndex = -1;
var ItemSetMatrix_Mode = 0;

function ItemSetMatrix_setVars(iMode, iScreenType, sOptionID, sItemID, iSizeCount) {

    var sVal, sAnchor;

    ItemSetMatrix_Mode = iMode;
    ItemSetMatrix_ScreenType = iScreenType;
    ItemSetMatrix_OptionID  = sOptionID;
    ItemSetMatrix_ItemID = sItemID;
    ItemSetMatrix_SizeCount = iSizeCount;

    tblItemSetMatrix = GetObjectByID('ItemSetMatrix_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = '&nbsp;'
           + "|<input type='checkBox' name='chkItemSetMatrix_SelectAll' id='chkItemSetMatrix_SelectAll' onclick='ItemSetMatrix_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
           + '|Item No.|Category|Sub Category|Product|Quantity';

    if (SetSizesArray != undefined && SetSizesArray != null) {
        ItemSetMatrix_SizeCount = SetSizesArray.length;
        for (i = 0; i < SetSizesArray.length; i++) {
            sVal += "|" + SetSizesArray[i].ds
            + "<input type='hidden' name='hdSetSizeID" + i + "' id='hdSetSizeID" + i + "' value='" + SetSizesArray[i].id + "' />"
        }
    }

    ItemSetMatrix_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ItemSetMatrix_SetIndex(iNewIndex) {
    if (iNewIndex >= ItemSetMatrix_Records) return;
    if (iNewIndex == ItemSetMatrix_ListIndex) return;
    ItemSetMatrix_ListIndex = iNewIndex;
    jsTableSelectRow(tblItemSetMatrix, iNewIndex, ItemSetMatrix_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ItemSetMatrix_putHeading(sHeading) {
    if (tblItemSetMatrix == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblItemSetMatrix.rows[0];
    if (objRow == undefined) {
        objRow = tblItemSetMatrix.insertRow(ItemSetMatrix_Records);
        ItemSetMatrix_Records++;
    }
    ItemSetMatrix_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ItemSetMatrix_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i == 1) ? "1%" : (i == 3 || i == 4 || i == 6) ? "20%" : "10%");
        sAlign = ((i == 2) ? "left" : "center");
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i > 2) ? 1 : 0), ((i < 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
function ItemSetMatrix_addItem(sRowID, sItemNo, sCatgDescr, sSubCat, sProduct, iQty, sSizeString, iSelected, sItemID, sSizeComboString) {
    if (tblItemSetMatrix == null) return;

    var i, iRow, sVal, sVal2, sHTML, sItemAnchor, sAlign, iWidth, objRow, objCell, aSzIDs;

    ItemSetMatrix_Cols = 7 + ItemSetMatrix_SizeCount;

    iRow = ItemSetMatrix_Records;
    objRow = tblItemSetMatrix.insertRow(iRow);
    ItemSetMatrix_Records++;


    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
    { sRowID = 'New' + (iRow - ItemSetMatrix_Heading_Rows); }

    aSzIDs = sSizeString.split('|');

    sItemAnchor = "jsCallMasterForm('ITEM','" + sItemID + "')";

    for (i = 0; i < ItemSetMatrix_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ItemSetMatrix_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdItemSetMatrix_RowID_" + iRow + "' name='hdItemSetMatrix_RowID_" + iRow + "' value='" + sRowID + "' />"
			          + "<input type='hidden' id='hdItemSetMatrix_ItemNo_" + iRow + "' name='hdItemSetMatrix_ItemNo_" + iRow + "' value='" + sItemNo + "' />"
                      + "<input type='hidden' id='hdItemSetMatrix_Category_" + iRow + "' name='hdItemSetMatrix_Category_" + iRow + "' value='" + sCatgDescr + "' />"
                      + "<input type='hidden' id='hdItemSetMatrix_SubCat_" + iRow + "' name='hdItemSetMatrix_SubCat_" + iRow + "' value='" + sSubCat + "' />"
                      + "<input type='hidden' id='hdItemSetMatrix_Product_" + iRow + "' name='hdItemSetMatrix_Product_" + iRow + "' value='" + sProduct + "' />"
                      + "<input type='hidden' id='hdItemSetMatrix_ItemID_" + iRow + "' name='hdItemSetMatrix_ItemID_" + iRow + "' value='" + sItemID + "'/>";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkItemSetMatrix_Include_" + iRow + "' name='chkItemSetMatrix_Include_" + iRow + "' " + ((ItemSetMatrix_Mode < 1) ? " disabled " : "")
                    + " " + ((iSelected == 1) ? " checked " : "") + " value='1' />";
                break;
            case 2:         // Item No
                sHTML = "<a id='ancItemSetMatrix_ItemNo_" + iRow + "' name='ancItemSetMatrix_ItemNo_" + iRow + "' "
                    + " class='questext2' " + (ItemSetMatrix_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:" + sItemAnchor + " >" + sItemNo + "</a>&nbsp;";
                break;
            case 3:         // Category
                sHTML = "<a id='ancItemSetMatrix_Category_" + iRow + "' name='ancItemSetMatrix_Category_" + iRow + "' "
                    + " class='questext2' " + (ItemSetMatrix_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:" + sItemAnchor + " >" + sCatgDescr + "</a>&nbsp;";
                break;
            case 4:         // Sub Category
                sHTML = "<a id='ancItemSetMatrix_SubCategory_" + iRow + "' name='ancItemSetMatrix_SubCategory_" + iRow + "' "
                    + " class='questext2' " + (ItemSetMatrix_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:" + sItemAnchor + " >" + sSubCat + "</a>&nbsp;";
                break;
            case 5:         // Product
                sHTML = "<a id='ancItemSetMatrix_Product_" + iRow + "' name='ancItemSetMatrix_Product_" + iRow + "' "
                    + " class='questext2' " + (ItemSetMatrix_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:" + sItemAnchor + " >" + sProduct + "</a>&nbsp;";
                break;
            case 6: 			//Qty  
                sHTML = "<input type='text'  id='txtItemSetMatrix_Qty_" + iRow + "'  name='txtItemSetMatrix_Qty_" + iRow + "' value='" + iQty + "'"
                        +  ((ItemSetMatrix_Mode>0) ? " onblur='checkInteger(this,0)' " : " readOnly " )
                        + " class='InputNoBorder questext2' style='background-color:transparent;width:99%;text-align:right' />";
                break;
            default:         // 
                sVal = ""; sHTML = "";
                if (IsBlank(sSizeComboString)) sHTML += "-";
                else {
                    sVal = ""; sVal2 = "ItemSetMatrix_ItemSizeID_" + (i - 7) + "_" + (iRow - 1) + "";
                    if (ItemSetMatrix_Mode > 0)
                        sVal = "onchange=SetComboBoxByID('cbo" + sVal2 + "','hd" + sVal2 + "')";
                    sHTML += jsBuildComboString('cbo' + sVal2, sSizeComboString, ((aSzIDs.length > i - 6) ? aSzIDs[i - 6] : ""), ItemSetMatrix_Mode, '50px', true, sVal);
                }
                sHTML += "<input type='hidden' id='hd" + sVal2 + "' name='hd" + sVal2 + "' value='" + ((aSzIDs.length > i - 6) ? aSzIDs[i - 6] : "") + "' />";
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : (i == 3 || i == 4 || i == 6) ? "20%" : "10%");
        sAlign = ((i == 2) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i > 2) ? 1 : 0), ((i < 1) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "ItemSetMatrix_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkItemSetMatrix_SelectAll', 'chk', 'visibility', (ItemSetMatrix_Mode > 0 && ItemSetMatrix_Records > ItemSetMatrix_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Add via Help =====================================================================
function ItemSetMatrix_OpenHelp() {
    var sParam = "IdField=hdItemMarixItemID&TextField=hdItemMarixItemDs&CallingRef=" + ItemSetMatrix_OptionID + "|" + ItemSetMatrix_ItemID + "";
    OpenFormParamEx(jRootPath + "/Helps/ItemHelp.aspx", sParam, '', '', 0);
}
function ItemSetMatrix_HelpSelected() {
    var ii, ItemName, ItemDtl, arrT, jValueString = '';

    if (IsBlank(GetValueByID('hdItemMarixItemID'))) return;

    ItemName = GetValueByID('hdItemMarixItemDs');
    ItemDtl = GetValueByID('hdItemMarixItemID');
    SetValueByID('hdItemMarixItemID', '', ''); SetValueByID('hdItemMarixItemDs', '', '');

    arrT = ItemName.split("|");

    for (i = ItemSetMatrix_Heading_Rows; i < ItemSetMatrix_Records; i++) {
        if (allTrim(GetValueByID('hdItemSetMatrix_ItemID_' + i)) == ItemDtl) {
            alert('You have already added this Item.Please check');
            ItemSetMatrix_SetIndex(i);
            SetValueByID('chkItemSetMatrix_Include_' + i, 'chk', true);
            return;
        }
    }
    // --- Insert Row ----------------------
    ItemSetMatrix_addItem('', allTrim(arrT[0]), strTrans(strTrans(arrT[1], "'", "&#39;"), String.fromCharCode(251), '"'),
        strTrans(strTrans(arrT[2], "'", "&#39;"), String.fromCharCode(251), '"'), strTrans(strTrans(arrT[3], "'", "&#39;"), String.fromCharCode(251), '"'),
        0, '', 1, ItemDtl, '');

    SetAttributeByID('txtItemSetMatrix_Qty_' + (ItemSetMatrix_Records - 1), '', 'select', '');
    // --- Focus on New Row ----------------

    ItemSetMatrix_SetIndex(ItemSetMatrix_Records - 1);
}

function ItemSetMatrix_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkItemSetMatrix_Include', 'chk', IsChecked, ItemSetMatrix_Records, false);
}
// ================================================================================================

// ============= Save Data ========================================================================
function ItemSetMatrix_Save() {
    var i, str = '', jFldSep = '!~|';
    for (i = ItemSetMatrix_Heading_Rows; i < ItemSetMatrix_Records; i++) {
        str += ((str == '') ? "" : "|~!")
            + GetValueByID('hdItemSetMatrix_ItemID_' + i)
            + jFldSep + GetValueByID('hdItemSetMatrix_RowID_' + i) 
            + jFldSep + GetValueByID('hdItemSetMatrix_ItemNo_' + i)
            + jFldSep + GetValueByID('hdItemSetMatrix_Category_' + i)
            + jFldSep + GetValueByID('hdItemSetMatrix_SubCat_' + i) 
            + jFldSep + GetValueByID('hdItemSetMatrix_Product_' + i)
            + jFldSep + GetValueByID('txtItemSetMatrix_Qty_' + i)
            + jFldSep + GetValueByID('chkItemSetMatrix_Include_' + i, 'nchk');
    }
    SetValueByID('hdItemSetMatrix_Save', '', str);
    return true;
}
// ================================================================================================
