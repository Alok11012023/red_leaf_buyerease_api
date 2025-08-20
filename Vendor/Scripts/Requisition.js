// ============= Constants ========================================================================
//------ Constants ------//
var tblRequisition = null;
var Requisition_Cols = 0;
var Reference_Cols = 4;
var Requisition_Heading_Rows = 0;
var Requisition_Records = 0;
var Reference_Records = 0;
var Requisition_ListIndex = -1;
var Requisition_ItemData = new Array();

function Requisition_setVars(iMode, iScreenType) {
    var sVal;

    tblRequisition = GetObjectByID('Requisition_Table');

    // ------- Put Heading ---------------------------------------------
    Requisition_Cols = 8;
    sVal = "Sr.No.||Item|Qty|Material|Size|Color|Reference";
    Requisition_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Requisition_SetIndex(iNewIndex) {
    if (iNewIndex >= Requisition_Records) return;
    if (iNewIndex == Requisition_ListIndex) return;
    Requisition_ListIndex = iNewIndex;
    jsTableSelectRow(tblRequisition, iNewIndex, Requisition_Heading_Rows);
    
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Requisition_putHeading(sHeading) {
    if (tblRequisition == null) return;

    var i, iWidth, objRow, objCell, aCells,check;

    jsTableClearRows(objRow);

    // ------- Header Row ---------------------------------------------------
    objRow = tblRequisition.rows[Requisition_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblRequisition.insertRow(Requisition_Records);
        Requisition_Records++;
    }
    Requisition_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

//        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "5%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    
    SetValueByID('hdDuplicateRequisition','', '__');
   
    // -----------------------------------------------------------------
}

function Requisition_addItem(pRowID, sItemDescr, iQty, sMaterial, sSize, sColor, iSelected, sItemID, Type) {
    if (tblRequisition == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, strRMaterialList, n, strcboChange;

    iRow = Requisition_Records;
    objRow = tblRequisition.insertRow(iRow);
    Requisition_Records++;

    objRow.setAttribute("id", "trRequisition_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (IsBlank(pRowID)) {
        pRowID = 'New' + iRow;
    }
    for (i = 0; i < Requisition_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - Requisition_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdRequisition_ItemID_" + (iRow) + "' id='hdRequisition_ItemID_" + (iRow) + "' value='" + sItemID + "' />";
                sHTML += "<input type='hidden' name='hdRequisition_ID_" + (iRow) + "' id='hdRequisition_ID_" + (iRow) + "' value='" + pRowID + "' />";
                sHTML += "<input type='hidden' name='hdRequisition_Type_" + (iRow) + "' id='hdRequisition_Type_" + (iRow) + "' value='" + Type + "' />";
                iWidth = "1%";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' title='Include / Exclude' id='chkRequisition_Include_" + iRow + "' name='chkRequisition_Include_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                iWidth = "1%";
                break;
            case 2:             // Item                
//                sHTML = "<input type='text' name='txtRequisition_Descr_" + iRow + "' id='txtRequisition_Descr_" + iRow + "' "
//                + " value='" + sItemDescr + "' " + " "
//                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent; width:98%;' />";
                sHTML = "<span class='questext2' style='line-height:18px;' name='txtRequisition_Descr_" + iRow + "' id='txtRequisition_Descr_" + iRow + "'>"+ sItemDescr +"</span>";
                iWidth = "25%";
                break;
            case 3:             // Qty
                sHTML = "<input type='text' name='txtRequisition_Qty_" + iRow + "' id='txtRequisition_Qty_" + iRow + "' "
                + " maxlength=10 value='" + iQty + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkQty(this)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                iWidth = "10%";
                break;              
            case 4:             // Material                
                sHTML = "<input type='text' name='txtRequisition_Material_" + iRow + "' id='txtRequisition_Material_" + iRow + "' "
                + " value='" + sMaterial + "' " + " "
                + " class='InputNoBorder questext2' style='width:100px;" + "; background-Color: transparent;' />";
                iWidth = "15%";
                break;
            case 5:             // Size  
                sHTML = "<input type='text' name='txtRequisition_Size_" + iRow + "' id='txtRequisition_Size_" + iRow + "' "
                + " maxlength=10 value='" + sSize + "' " + " "
                + " class='InputNoBorder questext2' style='width:100px;" + "; background-Color: transparent;' />";
                iWidth = "10%";
                break;
            case 6:             // Color
                sHTML = "<input type='text' name='txtRequisition_Color_" + iRow + "' id='txtRequisition_Color_" + iRow + "' "
                + " maxlength='500' value='" + sColor + "' " + " "
                + " class='InputNoBorder questext2' style='" + "; background-Color: transparent;' />";
                iWidth = "13%";
                break;
            case 7:             // Reference              
                sHTML = "<img name='imgRequisition_" + iRow + "' id='imgRequisition_" + iRow + "' "
                            + "style='cursor:pointer;  visibility:" + (true ? "visible" : "hidden") + "'"
                            + " onclick=javascript:OpenPOItemHelp(" + iRow + ") src='" + jRootPath + "/sysImages/help.gif' />";

                sHTML += "<table style='display:none;' cellspacing='0' id='Ref_Table_" + iRow + "' name='Ref_Table_" + iRow + "'><tr style='background-color:silver; '><td>SNo.</td><td></td><td>BuyerPO No.</td><td align='center'>Qty</td></tr></table>";

                sHTML += "<input type='button' id='btnAddRef_" + iRow + "' name='btnAddRef_" + iRow + "' onclick=javascript:AddSelectedRef(" + iRow + ") style='display:none;' />";
                iWidth = "25%";
                break;
            default:
                continue;
                break;
               
                
        } // switch

        objCell.innerHTML = sHTML;
//        objCell.noWrap = "nowrap";

//        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : (i == 7?"right":"center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 1) ? 0 : 1), 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "Requisition_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}

// ============= Save Data ========================================================================
function ItemList_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = Requisition_Heading_Rows; i < Requisition_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdRequisition_ID_' + i)
		    + strFldSep + GetValueByID('hdRequisition_ItemID_' + i)
		    + strFldSep + GetValueByID('txtRequisition_Color_' + i)
            + strFldSep + GetValueByID('txtRequisition_Material_' + i)
            + strFldSep + GetValueByID('txtRequisition_Size_' + i)
            + strFldSep + GetValueByID('txtRequisition_Qty_' + i)
            + strFldSep + getRefString(i)
            + strFldSep + GetValueByID('chkRequisition_Include_' + i, 'nchk')
            + strFldSep + GetValueByID('txtRequisition_Descr_' + i,'html')
            + strFldSep + GetValueByID('hdRequisition_Type_' + i);
    }
    SetValueByID('hdRequisition_Save', '', str);
    return true;
}

function AddFromItem() {
    var itemID = GetValueByID('hdItemID').split('|')[0];
    if (IsBlank(itemID)) return;
    var ItemDescr = GetValueByID('hdItemText').split('|')[1].split('~')[1];
    Requisition_addItem("", ItemDescr, "0", "", "", "", 1, itemID,"I");
    SetValueByID('hdItemID', '', '');
    SetValueByID('hdItemText', '', '');
    SetValueByID('hdMatText', '', '');
}

function AddFromMaterial() {
    var itemID = GetValueByID('hdItemID').split('|')[0];
    if (IsBlank(itemID)) return;
    var ItemDescr = GetValueByID('hdMatText');
    Requisition_addItem("", ItemDescr, "0", "", "", "", 1, itemID,"M");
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
function Reference_addItem(iParentRow, pRowID, RefID, RefDescr, iQty, iSelected) {
    if (tblRequisition == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, tblRef;

    tblRef = GetObjectByID('Ref_Table_' + iParentRow);
    tblRef.style.display = '';

    iRow = tblRef.rows.length;
    objRow = tblRef.insertRow(iRow);

    objRow.setAttribute("id", "trRef_" + iParentRow + "_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < Reference_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdRef_pRowID_" + iParentRow + "_" + (iRow) + "' id='hdRef_pRowID_" + iParentRow + "_" + (iRow) + "' value='" + pRowID + "' />";
                sHTML += "<input type='hidden' name='hdRef_POID_" + iParentRow + "_" + (iRow) + "' id='hdRef_POID_" + iParentRow + "_" + (iRow) + "' value='" + RefID + "' />";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' title='Include / Exclude' id='chkRef_Include_" + iParentRow + "_" + iRow + "' name='chkRef_Include_" + iParentRow + "_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // Reference No                
                sHTML = "<input type='text' name='txtRef_Descr_" + iParentRow + "_" + iRow + "' id='txtRef_Descr_" + iParentRow + "_" + iRow + "' "
                + " value='" + RefDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' />";
                break;
            case 3:             // Qty
                sHTML = "<input type='text' name='txtRef_Qty_" + iParentRow + "_" + iRow + "' id='txtRef_Qty_" + iParentRow + "_" + iRow + "' "
                + " maxlength=10 value='" + iQty + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;           
            default:
                continue;
                break;

        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";

        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, (i == 0 ? 1 :0), ((i == 1) ? 0 : 1), 0, 1);

    }   // for
}

function OpenPOItemHelp(iRow) {
    jsOpenHelp('1063', 'txtRef', 'hdRefID', 'btnAddRef_' + iRow, ' t.ItemID = \'' + GetValueByID('hdRequisition_ItemID_' + iRow) + '\'', -1, 6);
}

function AddSelectedRef(iParentRow) {
    var arr = GetValueByID('hdRefID').split('|');
    if (IsBlank(arr[0])) return;
    var Descr = GetValueByID('txtRef');
    Reference_addItem(iParentRow, "",arr[0],arr[1],arr[2],1);
    SetValueByID('hdRefID', '', '');
    SetValueByID('txtRef', '', '');
}

function getRefString(iRow) {
    var s = '';
    var tbl = GetObjectByID('Ref_Table_' + iRow);
    for (var i = 1; i < tbl.rows.length; i++) {
        s += (i > 1 ? '^' : '')
            + GetValueByID('hdRef_pRowID_' + iRow + '_' + i)
            + '|' + GetValueByID('hdRef_POID_' + iRow + '_' + i)
            + '|' + GetValueByID('chkRef_Include_' + iRow + '_' + i, 'nchk')
            + '|' + GetValueByID('txtRef_Qty_' + iRow + '_' + i)
            + '|' + GetValueByID('hdRequisition_ID_' + iRow);
    }
    return s;
}

function checkQty(txt) {
    checkMoney(txt, 0);
    if (txt.value < 0)
        txt.value = 0;
}
