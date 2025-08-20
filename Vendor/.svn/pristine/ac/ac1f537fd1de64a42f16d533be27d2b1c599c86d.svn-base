// ============= Constants ========================================================================
//------ Constants ------//
var tblRequisition = null;
var Enquiry_Cols = 0;
var Reference_Cols = 4;
var Enquiry_Heading_Rows = 0;
var Enquiry_Records = 0;
var Reference_Records = 0;
var Enquiry_ListIndex = -1;
var Enquiry_ItemData = new Array();

function Enquiry_setVars(iMode, iScreenType) {
    var sVal;

    tblRequisition = GetObjectByID('Enquiry_Table');

    // ------- Put Heading ---------------------------------------------
    Enquiry_Cols = 8;
    sVal = "Sr.No.||Item|Qty|Material|Size|Color|Vendor";
    Enquiry_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Enquiry_SetIndex(iNewIndex) {
    if (iNewIndex >= Enquiry_Records) return;
    if (iNewIndex == Enquiry_ListIndex) return;
    Enquiry_ListIndex = iNewIndex;
    jsTableSelectRow(tblRequisition, iNewIndex, Enquiry_Heading_Rows);
    
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Enquiry_putHeading(sHeading) {
    if (tblRequisition == null) return;

    var i, iWidth, objRow, objCell, aCells,check;

    jsTableClearRows(objRow);

    // ------- Header Row ---------------------------------------------------
    objRow = tblRequisition.rows[Enquiry_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblRequisition.insertRow(Enquiry_Records);
        Enquiry_Records++;
    }
    Enquiry_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

//        iWidth = ((i == 2 || i == 7) ? "20%" : ((i == 1 || i == 0) ? "1%" : "15%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    
    SetValueByID('hdDuplicateRequisition','', '__');
   
    // -----------------------------------------------------------------
}

function Enquiry_addItem(pRowID, sItemDescr, iQty, sMaterial, sSize, sColor, iSelected, sItemID, Type) {
    if (tblRequisition == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, strRMaterialList, n, strcboChange;

    iRow = Enquiry_Records;
    objRow = tblRequisition.insertRow(iRow);
    Enquiry_Records++;

    objRow.setAttribute("id", "trEnquiry_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (IsBlank(pRowID)) {
        pRowID = 'New' + iRow;
    }
    for (i = 0; i < Enquiry_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - Enquiry_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdEnquiry_ItemID_" + (iRow) + "' id='hdEnquiry_ItemID_" + (iRow) + "' value='" + sItemID + "' />";
                sHTML += "<input type='hidden' name='hdEnquiry_ID_" + (iRow) + "' id='hdEnquiry_ID_" + (iRow) + "' value='" + pRowID + "' />";
                sHTML += "<input type='hidden' name='hdEnquiry_Type_" + (iRow) + "' id='hdEnquiry_Type_" + (iRow) + "' value='" + Type + "' />";
                sHTML += "<input type='hidden' name='hdEnquiry_VendorList_" + (iRow) + "' id='hdEnquiry_VendorList_" + (iRow) + "' value='' />";
                iWidth = "1%";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' title='Include / Exclude' id='chkEnquiry_Include_" + iRow + "' name='chkEnquiry_Include_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                iWidth = "1%";
                break;
            case 2:             // Item Descr
                //                sHTML = "<input type='text' name='txtEnquiry_Descr_" + iRow + "' id='txtEnquiry_Descr_" + iRow + "' "
                //                + " value='" + sItemDescr + "' " + " "
                //                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;width:98%;' />";
                sHTML = "<a class='questext2 XXSmall'  href=javascript:jsCallMasterForm('SET','" + sItemID + "')><span class='questext2' style='cursor:pointer;line-height:18px' name='txtEnquiry_Descr_" + iRow + "' id='txtEnquiry_Descr_" + iRow + "' >" + sItemDescr + "</span></a>";
                iWidth = "25%";
                break;
            case 3:             // Qty
                sHTML = "<input type='text' name='txtEnquiry_Qty_" + iRow + "' id='txtEnquiry_Qty_" + iRow + "' "
                + " maxlength=10 value='" + iQty + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkQty(this)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                iWidth = "10%";
                break;              
            case 4:             // Material                
                sHTML = "<input type='text' name='txtEnquiry_Material_" + iRow + "' id='txtEnquiry_Material_" + iRow + "' "
                + " value='" + sMaterial + "' " + " "
                + " class='InputNoBorder questext2' style='width:100px;" + "; background-Color: transparent;' />";
                iWidth = "13%";
                break;
            case 5:             // Size  
                sHTML = "<input type='text' name='txtEnquiry_Size_" + iRow + "' id='txtEnquiry_Size_" + iRow + "' "
                + " maxlength=10 value='" + sSize + "' " + " "
                + " class='InputNoBorder questext2' style='width:100px;" + "; background-Color: transparent;' />";
                iWidth = "10%";
                break;
            case 6:             // Color
                sHTML = "<input type='text' name='txtEnquiry_Color_" + iRow + "' id='txtEnquiry_Color_" + iRow + "' "
                + " maxlength='500' value='" + sColor + "' " + " "
                + " class='InputNoBorder questext2' style='" + "; background-Color: transparent;' />";
                iWidth = "15%";
                break;
            case 7:             // Reference              
                sHTML = "<img name='imgEnquiry_" + iRow + "' id='imgEnquiry_" + iRow + "' "
                            + "style='cursor:pointer;  visibility:" + (true ? "visible" : "hidden") + "'"
                            + " onclick=javascript:OpenVendorHelp(" + iRow + ") src='" + jRootPath + "/sysImages/help.gif' />";

                sHTML += "<table style='display:none;' cellspacing='0' id='Ref_Table_" + iRow + "' name='Ref_Table_" + iRow + "'><tr style='background-color:silver; '><td>SNo.</td><td></td><td>Vendor</td><td align='center'>Email Sent On</td></tr></table>";

                sHTML += "<input type='button' id='btnAddVendor_" + iRow + "' name='btnAddVendor_" + iRow + "' onclick=javascript:AddSelectedVendor(" + iRow + ") style='display:none;' />";
                iWidth = "25%";
                break;
            default:
                continue;
                break;
               
                
        } // switch

        objCell.innerHTML = sHTML;
        //objCell.noWrap = "nowrap";

//        iWidth = ((i == 2 || i == 7) ? "20%" : ((i == 1 || i ==0) ? "1%" : "15%"));
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : (i == 7?"right":"center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "Enquiry_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}

// ============= Save Data ========================================================================
function ItemList_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = Enquiry_Heading_Rows; i < Enquiry_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdEnquiry_ID_' + i)
		    + strFldSep + GetValueByID('hdEnquiry_ItemID_' + i)
		    + strFldSep + GetValueByID('txtEnquiry_Color_' + i)
            + strFldSep + GetValueByID('txtEnquiry_Material_' + i)
            + strFldSep + GetValueByID('txtEnquiry_Size_' + i)
            + strFldSep + GetValueByID('txtEnquiry_Qty_' + i)
            + strFldSep + getRefString(i)
            + strFldSep + GetValueByID('chkEnquiry_Include_' + i, 'nchk')
            + strFldSep + GetValueByID('txtEnquiry_Descr_' + i,'html')
            + strFldSep + GetValueByID('hdEnquiry_Type_' + i);
    }
    SetValueByID('hdEnquiry_Save', '', str);
    return true;
}

function AddFromItem() {
    var itemID = GetValueByID('hdItemID').split('|')[0];
    if (IsBlank(itemID)) return;
    var ItemDescr = GetValueByID('hdItemText').split('|')[1].split('~')[1];
    Enquiry_addItem("", ItemDescr, "0", "", "", "", 1, itemID,"I");
    SetValueByID('hdItemID', '', '');
    SetValueByID('hdItemText', '', '');
    SetValueByID('hdMatText', '', '');
}

function AddFromMaterial() {
    var itemID = GetValueByID('hdItemID').split('|')[0];
    if (IsBlank(itemID)) return;
    var ItemDescr = GetValueByID('hdMatText');
    Enquiry_addItem("", ItemDescr, "0", "", "", "", 1, itemID,"M");
    SetValueByID('hdItemID', '', '');
    SetValueByID('hdItemText', '', '');
    SetValueByID('hdMatText', '', '');
}

function OpenItemHelp() {
    window.open(jRootPath + "/PO/MadeUpHelpList.aspx?HelpNo=70&IdField=hdItemID&TextField=hdItemText&ProdID=&TextAlso=T&FieldIndex=-1");
}

function OpenMaterialHelp() {
    var sParam = "OptionID=301068000&IdField=hdItemID&TextField=hdMatText&ItemTypeID=&ItemCatgID=&SearchOn=&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}






// =================== Reference Table =================================//
function Reference_addItem(iParentRow, pRowID, ItemDtlID, VendorID, RefDescr, EmailDate, iSelected) {
    if (tblRequisition == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, tblRef;

    tblRef = GetObjectByID('Ref_Table_' + iParentRow);
    tblRef.style.display = '';

    iRow = tblRef.rows.length;
    objRow = tblRef.insertRow(iRow);
    debugger;
    var VendorList = GetValueByID('hdEnquiry_VendorList_' + iParentRow);
    if (VendorList.indexOf(',' + VendorID) != -1)
        return;
    else {
        SetValueByID('hdEnquiry_VendorList_' + iParentRow, '', VendorList + ',' + VendorID);
    }

    objRow.setAttribute("id", "trRef_" + iParentRow + "_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Reference_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdRef_pRowID_" + iParentRow + "_" + (iRow) + "' id='hdRef_pRowID_" + iParentRow + "_" + (iRow) + "' value='" + pRowID + "' />";
                sHTML += "<input type='hidden' name='hdRef_ItemDtlID_" + iParentRow + "_" + (iRow) + "' id='hdRef_ItemDtlID_" + iParentRow + "_" + (iRow) + "' value='" + ItemDtlID + "' />";
                sHTML += "<input type='hidden' name='hdRef_VendorID_" + iParentRow + "_" + (iRow) + "' id='hdRef_VendorID_" + iParentRow + "_" + (iRow) + "' value='" + VendorID + "' />";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' title='Include / Exclude' id='chkRef_Include_" + iParentRow + "_" + iRow + "' name='chkRef_Include_" + iParentRow + "_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + (IsBlank(EmailDate) == false? " disabled " :"") + "/>";
                break;
            case 2:             // Vendor
                sHTML = "<input type='text' name='txtRef_Descr_" + iParentRow + "_" + iRow + "' id='txtRef_Descr_" + iParentRow + "_" + iRow + "' "
                + " value='" + RefDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' />";
                break;
            case 3:             // Email Date
                sHTML = "" + EmailDate + "";

                break;                
            default:
                continue;
                break;

        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";

        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, (i == 0 ? 1 :0), ((i == 1) ? 0 : 1), 0, 1);

    }   // for

    // Disable item if mail sent
    if (!IsBlank(EmailDate)) {
        SetAttributeByID('chkEnquiry_Include_' + iParentRow, '', 'disabled', true);
    }
}

function OpenVendorHelp(iRow) {
    jsOpenHelp('1065', 'txtVendor', 'hdVendorID', 'btnAddVendor_' + iRow, ' itm.pRowID = \'' + GetValueByID('hdEnquiry_ItemID_' + iRow) + '\'', -1, 6);
}

function AddSelectedVendor(iParentRow) {
    var arr = GetValueByID('hdVendorID').split('|');
    if (IsBlank(arr[0])) return;
    var Descr = GetValueByID('txtVendor');
    Reference_addItem(iParentRow, "","", arr[0],arr[1], "", 1);
    SetValueByID('hdVendorID', '', '');
    SetValueByID('txtVendor', '', '');
}

function getRefString(iRow) {
    var s = '';
    var tbl = GetObjectByID('Ref_Table_' + iRow);
    for (var i = 1; i < tbl.rows.length; i++) {
        s += (i > 1 ? '^' : '')
            + GetValueByID('hdRef_pRowID_' + iRow + '_' + i)
            + '|' + GetValueByID('hdRef_VendorID_' + iRow + '_' + i)
            + '|' + GetValueByID('chkRef_Include_' + iRow + '_' + i, 'nchk')
            + '|' + GetValueByID('hdEnquiry_ID_' + iRow)
            + '|' + GetValueByID('txtRef_Descr_' + iRow + '_' + i);
    }
    return s;
}

function checkQty(txt) {
    checkMoney(txt, 0);
    if (txt.value < 0)
        txt.value = 0;
}

function validateQty() {
    var i;
    for (i = Enquiry_Heading_Rows; i < Enquiry_Records; i++) {
        if (GetValueByID('txtEnquiry_Qty_' + i) < 1)
            break;
    }
    if (i < Enquiry_Records) {
        alert('Qty must be greater than Zero.');
        GetObjectByID('txtEnquiry_Qty_' + i).focus();
        return false;
    }
    return true;
}
