// ============= Constants ========================================================================
//------ Constants ------//
var tblItemDescription = null;
var ItemDescription_Cols = 0;
var ItemDescription_Heading_Rows = 0;
var ItemDescription_Records = 0;

var ItemDescription_ListIndex = -1;
var ItemDescription_Mode = 0;

function ItemDescription_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    ItemDescription_Mode = iMode;

    tblItemDescription = GetObjectByID('ItemDescription_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.No|Order No"
        + "|Ref No"
        + "|Item Description|Quantity|Unit|Price|Total Amount|Remove<br/><input type='checkbox' name='chkRemoveAll' id = 'chkRemoveAll' onclick='SelectAllItem();' />";

    ItemDescription_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================
// ============= INTERNAL =========================================================================
function ItemDescription_SetIndex(iNewIndex) {
    if (iNewIndex >= ItemDescription_Records) return;
    if (iNewIndex == ItemDescription_ListIndex) return;
    ItemDescription_ListIndex = iNewIndex;
    jsTableSelectRow(tblItemDescription, iNewIndex, ItemDescription_Heading_Rows);
   // ItemDescription_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ItemDescription_putHeading(sHeading) {
    if (tblItemDescription == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblItemDescription.rows[0];
    if (objRow == undefined) {
        objRow = tblItemDescription.insertRow(ItemDescription_Records);
        ItemDescription_Records++;
    }
    ItemDescription_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ItemDescription_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i > 0 && i < 4) ? "15%" : "5%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        //jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ItemDescription_addItem(strProwID, sPorderNo, sItemDescr, sRefNo, sItemQuantity, sItemPrice, sTotalPrice, chkValue, strUnitID, StrUnitDescr, sRefID, sRefType) {
    if (tblItemDescription == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;
    iRow = ItemDescription_Records;
    objRow = tblItemDescription.insertRow(iRow);
    ItemDescription_Records++;   
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (strProwID == undefined || strProwID == null || IsBlank(strProwID)) strProwID = 'New' + (iRow - ItemDescription_Heading_Rows);

    for (i = 0; i < ItemDescription_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:         // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ItemDescription_Heading_Rows + 1) + ".&nbsp;</span>"
                + "<input type=hidden name='hdpRowId_" + iRow + "' id='hdpRowId_" + iRow + "' value='" + strProwID + "' />";
                break;
            case 1:         // Purchase Order No
                sHTML = "<input type='text' name='txtPorderNo_" + (iRow) + "' id='txtPorderNo_" + (iRow) + "' "
                        + " value = '" + sPorderNo + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";
                break;

            case 2:         // Order Referance No 

                sHTML = "<a href=javascript:OpenForm('" + sRefID + "'," + sRefType + ")> <input type='text' name='txtsRefNo_" + (iRow) + "' id='txtsRefNo_" + (iRow) + "' "
                        + " value = '" + sRefNo + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:90%;' /></a>"
                        + " <input type='button' id='btnRefID_" + (iRow) + "' name='btnRefID_" + (iRow) + "' onclick='SetSelectedHelpValue(" + iRow + ");' style='display:none;' />"
                        + " <input type='hidden' id='hdRefID_" + (iRow) + "' name='hdRefID_" + (iRow) + "' value='" + sRefID + "' />"
                        + " <input type='hidden' id='hdRefType_" + (iRow) + "' name='hdRefType_" + (iRow) + "' value='" + sRefType + "' />";
                sHTML = sHTML + "<img title='Add New' style='cursor: pointer' onclick=javascript:jsOpenHelp('1049','txtsRefNo_" + (iRow) + "','hdRefID_" + (iRow) + "','btnRefID_" + (iRow) + "') src='../sysImages/help.gif' alt='Select Reference Type' name='imgHelp'/>";
               
                
                
                break;
            case 3:         // Item Description

                sHTML = "<input type='text' name='txtiDescr_" + (iRow) + "' id='txtiDescr_" + (iRow) + "' "
                        + " value = '" + sItemDescr + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";

                break;
            case 4:         // Item Quantity
                sHTML = "<input type='text' name='txtIquantity_" + (iRow) + "' id='txtIquantity_" + (iRow) + "' "
                        + " value = '" + sItemQuantity + "' onblur='jsCalculateFabConsumption(" + iRow + ")' class='InputNoBorder questext2' style='background-color: transparent; text-align: center; width:99%;' />";
                break;

            case 5:         // Unit Help
                sHTML = "<input type='text' name='txtunit_" + (iRow) + "' id='txtunit_" + (iRow) + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: center; width:60%;' readonly "
                        + "value='" + StrUnitDescr + "' /> <input type='hidden' id='hdUnitID_" + (iRow) + "' name='hdUnitID_" + (iRow) + "' value='" + strUnitID + "' />"
                sHTML = sHTML + "<img title='Add New' style='cursor: pointer' onclick=javascript:jsOpenHelp('269','txtunit_" + (iRow) + "','hdUnitID_" + (iRow) + "','btnSelected_" + (iRow) + "') src='../sysImages/help.gif' alt='Select Unit Type' name='imgHelp'/>";
                break;

            case 6:         // Item Price
                sHTML = "<input type='text' name='txtIPrice_" + (iRow) + "' id='txtIPrice_" + (iRow) + "' "
                        + " value = '" + sItemPrice + "' onblur='jsCalculateFabConsumption(" + iRow + ")' class='InputNoBorder questext2' style='background-color: transparent; text-align: center; width:99%;' />";
                break;
            case 7:         // Total Item Price = Itemquantity * ItemPrice
                sHTML = "<input type='text' name='txtTPrice_" + (iRow) + "' id='txtTPrice_" + (iRow) + "' "
                        + " value = '" + sTotalPrice + "' class='InputNoBorder questext2' readonly style='background-color: transparent; text-align: center; width:99%;' />";
                break;
            case 8:           // Remove CheckBox
                // sHTML = "<input type='checkbox' name='chkRemove_" + (iRow) + "' id = 'chkRemove_" + (iRow) + "'  value='" + chkValue + "'/>";
                sHTML = "<input type='checkbox' name='chkRemove' id = 'chkRemove'  value='" + chkValue + "'/>";
                break;
            default: 
               // sHTML = sHTML + "<input type='hidden' id='hdpRowId_" + (iRow) + "' name='hdpRowId_" + (iRow) + "' value='" + strProwID + "' />"; // For PRowID
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i > 0 && i < 4) ? "15%" : "5%");
        sAlign = ((i == 1) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        // jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    CalculateAmount(); // For CalCulate Grand Total of Amount
//    objRow.setAttribute("onclick", "ItemDescription_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
//    SetAttributeByID('chkItemDescription_SelectAll', 'chk', 'visibility', (ItemDescription_Mode > 0 && ItemDescription_Records > ItemDescription_Heading_Rows + 1 ? "visible" : "hidden"));

}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ItemDescription_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkItemDescription_IsEnable', 'chk', IsChecked, ItemDescription_Records, false);
}

//Adding New Row 

function ItemDescription_AddRows() {
    ItemDescription_addItem('', '', '', '', 0, 0, 0, '', '', '', '', 0);

    // --- Focus on New Row ----------------
    ItemDescription_SetIndex(getInteger(ItemDescription_Records) - 1);
    var oTxt = GetObjectByID('txtItemDescription_Specification_' + (getInteger(ItemDescription_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

//For Concatnate item Value
function ItemDescription_Save() {
    var i, str = '', strFldSep = "!~|", sAllKey = '', sKey = '';
    for (i = ItemDescription_Heading_Rows; i < ItemDescription_Records; i++) {

        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdpRowId_' + i) // pRowID
            + strFldSep + GetValueByID('txtPorderNo_' + i) // Purchasec Order No
		    + strFldSep + GetValueByID('txtiDescr_' + i) // Item description
		    + strFldSep + GetValueByID('hdRefID_' + i) // Ref No
		    + strFldSep + GetValueByID('txtIquantity_' + i) //Item Quantity
            + strFldSep + GetValueByID('txtIPrice_' + i) //Item Price
            + strFldSep + GetValueByID('txtTPrice_' + i)  //Total Price
            + strFldSep + GetValueByID('hdUnitID_' + i) //UnitID
            + strFldSep + GetValueByID('hdRefType_' + i) // Ref No
              
    }
    SetValueByID('hdSaveItemDtl', '', str);
    return true;
}

//Calculate Amount on Blur

// Calculate Fabric Consumption
function jsCalculateFabConsumption(iRow) {
    var orderQty, sorderQty, pieceWt, spieceWt, fabConsumption, fabConsumptionID;
    var Price = 0;

    sorderQty = GetValueByID('txtIquantity_' + iRow);
    orderQty = sorderQty.replace(',', '');
    spieceWt = GetValueByID('txtIPrice_' + iRow);
    pieceWt = spieceWt.replace(',', '');
    fabConsumption = orderQty * pieceWt;
    fabConsumptionID = 'txtTPrice_' + iRow
    SetValueByID(fabConsumptionID, '', fabConsumption.toFixed(2));
    CalculateAmount();
    CommonCalculation('TaxesCalculation');
}
//For Grand Total
function CalculateAmount() {
    var amt = 0;
    var i, str = '', Amount = 0, NetAmt;

    for (i = ItemDescription_Heading_Rows; i < ItemDescription_Records; i++) {

        str = GetValueByID('txtTPrice_' + i);
        amt = parseFloat(str.replace(',', ''));
        // str = parseInt(str) + parseInt(str);
        Amount = Amount + getNumeric(amt);
    }
    SetValueByID('txtTotalCost', '', getNumeric(Amount.toFixed(2)));
    NetAmt = getNumeric(GetValueByID('txtVPOTotalTax'));
    SetValueByID('txtValueTotalAmount', '', roundfloat(NetAmt + getNumeric(Amount.toFixed(2)), 0));
    return true;
}
function SetSelectedHelpValue(iRow) {
    var sSelectedValue, sRefNo, sRefType,arValues;

    sSelectedValue = GetValueByID('hdRefID_' + iRow);
    arValues = sSelectedValue.split('|');
    if (arValues[0] == null || arValues[0]==undefined)
        sRefNo = '';
    else
        sRefNo = arValues[0];
    if (arValues[1] == null || arValues[1] == undefined)
        sRefType = 0;
    else
       sRefType = arValues[1];
    SetValueByID('hdRefID_' + iRow, '', sRefNo);
    SetValueByID('hdRefType_' + iRow, '', sRefType);
}
function OpenForm(jpRowID, FormType) {

    var POID = '', POItemID = '', POItemDtlID = '', arrData;
    if (FormType == 1) {
        arrData = jpRowID.split('|');
        window.open("../PO/POItemEntry.aspx?OptionID=301015000&mode=2&POID=" + arrData[0] + "&DtlID=" + arrData[1] + "&ItemID=");
    }
    else
        jsCallMasterForm('SRE', jpRowID);
}
//function checkall(obj) {
//    for (i = 1; i < ItemDescription_Records; i++) {
//            if (obj.checked) {
//                SetArrayValueByID('chkRemove', 'chk', true, 0, false);
//            }
//            else {
//                SetArrayValueByID('chkRemove', 'chk', false, 0, false);
//            }
//    }

//    if (obj.checked) {
//        SetArrayValueByID('chkRemove', 'chk', true, ItemDescription_Records, false);
//    }
//    else {
//        SetArrayValueByID('chkRemove', 'chk', false, ItemDescription_Records, false);
//    }

//}

function checkAll(objCheck, Value2Set, EnabledOnly) {
    // alert(objCheck);
    var Chk = objCheck;
    if (Chk == null) return;
    var I;
    if (Chk.length == undefined) {
        if (!EnabledOnly || !Chk.disabled)
            Chk.checked = Value2Set;
    }
    else
        for (I = 0; I < Chk.length; I++) {
            // if (!EnabledOnly || !Chk(I).disabled)
            alert(Chk(I));
             Chk(I).checked = Value2Set;

            SetValueByID('chkRemove', 'chk', true);
        }
}

// ================================================================================================
