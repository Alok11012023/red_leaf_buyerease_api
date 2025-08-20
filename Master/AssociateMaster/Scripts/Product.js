// ============= Constants ========================================================================
//------ Constants ------//
var tblProduct = null;
var Product_Cols = 0;
var Product_Heading_Rows = 0;
var Product_Records = 0;
var Product_ScreenType = 0;

var Product_ListIndex = -1;
var Product_Mode = 0;

function Product_setVars(iMode, iScreenType) {

    var sVal, sAnchor;

    Product_Mode = iMode;
    Product_ScreenType = iScreenType;

    tblProduct = GetObjectByID('Product_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:EditGenDef('##ID##')";
    
    sVal = "S. No."
            + "|<input type='checkBox' name='chkProduct_SelectAll' id='chkProduct_SelectAll' onclick='Product_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
            + "|<a class='AncHomePage' href=" + strTrans(sAnchor,'##ID##', '035') + ">Product</a>"
            + "|<a class='AncHomePage' href=" + strTrans(sAnchor,'##ID##', '020') + ">Sub Category</a>" 
            + "|<a class='AncHomePage' href=" + strTrans(sAnchor,'##ID##', '015') + ">Category</a>";
    Product_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Product_SetIndex(iNewIndex) {
    if (iNewIndex >= Product_Records) return;
    if (iNewIndex == Product_ListIndex) return;
    Product_ListIndex = iNewIndex;
    jsTableSelectRow(tblProduct, iNewIndex, Product_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Product_putHeading(sHeading) {
    if (tblProduct == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblProduct.rows[0];
    if (objRow == undefined) {
        objRow = tblProduct.insertRow(Product_Records);
        Product_Records++;
    }
    Product_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Product_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i==1) ? "1%" : "33%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i > 2) ? 1 : 0), ((i < 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
function Product_addItem(sRowID, sProductID, sProductDescr, sSubCategoryID, sSubCategoryDescr, sCategoryID, sCategoryDescr, iSelected) {
    if (tblProduct == null) return;

    var i, iRow, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = Product_Records;
    objRow = tblProduct.insertRow(iRow);
    Product_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) 
    { sRowID = 'New ' + (iRow - Product_Heading_Rows); }

    for (i = 0; i < Product_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Product_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdProduct_pRowID_" + iRow + "' name='hdProduct_pRowID_" + iRow + "' value='" + sRowID + "' />"
			          + "<input type='hidden' id='hdProduct_ProductID_" + iRow + "' name='hdProduct_ProductID_" + iRow + "' value='" + sProductID + "' />"
                      + "<input type='hidden' id='hdProduct_SubCatID_" + iRow + "' name='hdProduct_SubCatID_" + iRow + "' value='" + sSubCategoryID + "' />"
                      + "<input type='hidden' id='hdProduct_CategoryID_" + iRow + "' name='hdProduct_CategoryID_" + iRow + "' value='" + sCategoryID + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkProduct_Include_" + iRow + "' name='chkProduct_Include_" + iRow + "' " + ((Product_Mode < 1) ? " disabled " : "")
                    + " " + ((iSelected == 1) ? " checked " : "") + " value='1' />";
                break;
            case 2:         // Product Description
                sHTML = "<a id='ancProduct_ProductDescr_" + iRow + "' name='ancProduct_ProductDescr_" + iRow + "' "
                    + " class='questext2' " + (Product_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkProduct_Include_" + iRow + "') >" + sProductDescr + "</a>&nbsp;";
                break;
            case 3: 			//  
                sHTML = "<input type='text'  id='txtProduct_SubCatDescr_" + iRow + "'  name='txtProduct_SubCatDescr_" + iRow + "' value='" + sSubCategoryDescr + "'"
                        + " readonly class='InputNoBorder questext2' style='background-color:transparent;width:99%' />";
                break;
            case 4: 			//  
                sHTML = "<input type='text' name='txtProduct_CategoryDescr_" + iRow + "' id='txtProduct_CategoryDescr_" + iRow + "' value='" + sCategoryDescr + "'"
                        + " ReadOnly class='InputNoBorder questext2' style='background-color:transparent;width:99%' />";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : "33%");
        sAlign = ((i == 2) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i > 2) ? 1 : 0), ((i < 1) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Product_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkProduct_SelectAll', 'chk', 'visibility', (Product_Mode > 0 && Product_Records > Product_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function Product_Add() {
    jsOpenHelp('8', 'hdProduct_AddRowDs', 'hdProduct_AddRowID', 'btnProduct_AddRow', '', -1, 6);
}

function Product_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('hdProduct_AddRowDs');
    sID = GetValueByID('hdProduct_AddRowID');
    SetValueByID('hdProduct_AddRowID', '', ''); SetValueByID('hdProduct_AddRowDs', '', '');
    if (IsBlank(sID)) return;

    aVal = sID.split('|');
    if (aVal.length < 6) return;

    // --- Check If Duplicate --------------
    for (i = Product_Heading_Rows; i < Product_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdProduct_ProductID_' + i)) == allTrim(aVal[1])) {
            Product_SetIndex(i);
            SetValueByID('chkProduct_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    Product_addItem('', allTrim(aVal[1]), strTrans(allTrim(aVal[0]), "'", "&#39;"), allTrim(aVal[3]), strTrans(allTrim(aVal[2]), "'", "&#39;"), allTrim(aVal[5]), strTrans(allTrim(aVal[4]), "'", "&#39;"), 1);

    // --- Focus on New Row ----------------
    Product_SetIndex(Product_Records - 1);
}

function Product_Save() {
    var i, strPrdDetail = '';
    for (i = Product_Heading_Rows; i < Product_Records; i++) {
        strPrdDetail = strPrdDetail + ((strPrdDetail == '') ? "" : "~") +
					GetValueByID('hdProduct_pRowID_' + i) +
					'|' + GetValueByID('hdProduct_ProductID_' + i) +
				    '|' + GetValueByID('ancProduct_ProductDescr_' + i, 'html') +
				    '|' + GetValueByID('hdProduct_SubCatID_' + i) +
				    '|' + GetValueByID('txtProduct_SubCatDescr_' + i) +
				    '|' + GetValueByID('hdProduct_CategoryID_' + i) +
				    '|' + GetValueByID('txtProduct_CategoryDescr_' + i) +
					'|' + GetValueByID('chkProduct_Include_' + i, 'nchk');
    }
    SetValueByID('hdProduct_Save', '', strPrdDetail);
    return true;
}

function Product_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkProduct_Include', 'chk', IsChecked, Product_Records, false);
}
// ================================================================================================
