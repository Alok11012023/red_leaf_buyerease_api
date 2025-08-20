var sMatTypestring = "";
var MRPListArray_Not = [];
var MRPListArray_Yes = [];
var MRPListArray_Release = [];
var iAStatus = 0;
function CommonParam(sMatString,Status) {
    sMatTypestring = sMatString;
    iAStatus = Status;
   
}
function POOpenHelp() {
    var Search = " PoHdr.pRowID Not In (Select PoHdrID from POMaterialAllocationHdr Where recEnable=1) ";
    jsOpenHelp('642', 'txtPOName', 'hdPOID', 'btnPOSelected', Search);
}


function PO_HelpSelected() {
    var sPOID = GetValueByID('hdPOID');
    arrIDs = sPOID.split('|');
    var POID = arrIDs[0];
    if (POID == "") { return; }
    SetValueByID('hdPOID', '', POID);
    var sPOstring = POMaterialAllocationEntry.GetPODetail(POID).value;
    arrIDs = sPOstring.split('|');

    var sCompany = "", sCompanyID = "", sCustomerID = "", sCustomer = "", sMR = "", sVendor="", sVendorID="", sMRID = "", sLR = "", sLRID = "", sDiv = "", sDivID = "", sPOTempNo = "", sReceiptDate = "", sPOBuyerDate = "", sPOBuyerNo = "";
    if(arrIDs.length<1){ return; }

    sPOTempNo = arrIDs[1];
    sReceiptDate = arrIDs[2];

    sPOBuyerNo = arrIDs[3];
    sPOBuyerDate = arrIDs[4];

    sCompany = arrIDs[5];
    sCompanyID = arrIDs[6];

    sCustomerID = arrIDs[10];
    sCustomer = arrIDs[9];

    sMR = arrIDs[13];
    sMRID = arrIDs[14];

    sLR = arrIDs[15];
    sLRID = arrIDs[16];

    sVendor = arrIDs[11];
    sVendorID = arrIDs[12];
    sDiv = arrIDs[17];

    SetValueByID('hdCompanyID', '', sCompanyID);

    SetValueByID('POTempNo_TD', 'html', sPOTempNo);
    SetValueByID('BuyerPO_TD', 'html', sPOBuyerNo);
    SetValueByID('Customer_TD', 'html', sCustomer);
    SetValueByID('Company_TD', 'html', sCompany);
    SetValueByID('Vendor_TD', 'html', sVendor);
    SetValueByID('Buyer_TD', 'html', sVendor);

    SetValueByID('Division_TD', 'html', sDiv);
    SetValueByID('MR_TD', 'html', sMR);
    SetValueByID('LR_TD', 'html', sLR);

   
    SetValueByID('txtBuyerPODate', '', sPOBuyerDate);
    SetValueByID('hdBuyerPODate', '', sPOBuyerDate);

    SetValueByID('txtReciptDate', '', sReceiptDate);
    SetValueByID('hdReciptDate', '', sReceiptDate);

    
}


function POMatAfterHeader(pRowID, OptionID, intMode, intRefresh) {
    if (intRefresh == 1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null)
        window.opener.document.Form1.btnRefresh.click();
    parent.location = 'POMaterialAllocationEntry.aspx?OptionID=' + OptionID + '&intMode=' + intMode + '&pRowID=' + pRowID + '';
    return;
}

function OpenMaterialHelp(txtID, txtText, sItemTypeID, sItemCatgID) {
    var sURL, sParam, sSearchOn;
    if (sItemTypeID == undefined) {
        sItemTypeID = '';
    }
    sItemCatgID = '';
    sParam = "OptionID=301068000&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=" + sItemTypeID + "&ItemCatgID=" + sItemCatgID + "&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}

function MatType_HelpSelected(sMatType) {
    var sMatID = "", sMatNo = "", sMatDescr = "",InHandStock=0,RequiredQty=0,MatTypeID="",IsColor,IsWidth,sMat_CatID,sMat_CUnitID,sMat_CUnitDS;
    var sMatString = GetValueByID('hdMatTypeID_' + sMatType);

    SetValueByID('hdMatTypeID_' + sMatType, '', '');

    if (IsBlank(sMatString) || IsBlank(sMatString)) return;
    arrIDs = sMatString.split("|");
    var jComponentID = arrIDs[0];
    var sMaterialReturn = POMaterialAllocationEntry.GetMaterialString(jComponentID).value;
    arrIDs = sMaterialReturn.split("|");
    if (arrIDs.length < 10) return;
    sMatID = arrIDs[0];
    InHandStock = arrIDs[1];
    sMatNo = arrIDs[2];
    sMatDescr = arrIDs[3];
    sMat_CatID = arrIDs[5];

    MatTypeID = arrIDs[4];
    IsColor = arrIDs[11];
    IsWidth = arrIDs[12];

    sMat_CUnitID = arrIDs[7];
    sMat_CUnitDS = arrIDs[8];

    var TblObj_Valid = GetObjectByID('Tbl_' + sMatType);
    if (TblObj_Valid == null) return;
    var Tr_index_Valid = TblObj_Valid.rows.length;
    for (var Y = 1; Y < Tr_index_Valid; Y++) {
        var MRPMatID = GetValueByID('hdMatID_' + sMatType + '_' + Y);
        var MRPCSID = GetValueByID('hdMRPCSID_' + sMatType + '_' + Y);
        var MatAddType = getInteger(GetValueByID('hdMatType_' + sMatType + '_' + Y));
        if (MatAddType == 2 && MRPCSID == "" && MRPMatID == sMatID) {
            return;
        }

    }
    
    MatType_AddItem(sMatType, "N", "", "", "", "", "", "Select Item", "", "", sMatID, sMat_CatID, sMatNo, sMatDescr, MatTypeID, RequiredQty, sMat_CUnitID, 0, sMat_CUnitID, IsColor, IsWidth, "", "", "", InHandStock, sMat_CUnitID, sMat_CUnitDS, 2, 0, 0, 1);
}

//--------------------------------------------------------------Dynamic Table Creation and Bind Start--------------------------------------------//
//--------------------------------------------------------------Dynamic Table Creation and Bind Start--------------------------------------------//
function MatType_setVars(sMatType) {
    var sVal;
    sVal = "Sr.|<input type='checkBox' name='chkMat_SelectAll_" + sMatType + "' id='chkMat_SelectAll_" + sMatType + "' onclick=javaSCRIPT:Mat_SetArrayValueByID(this.checked,'" + sMatType + "') style='visibility:hidden' />"
           + "|MRP No|Item Name|Item Order Qty|Mat Particulars|Mat Required Qty|In Hand Stock|Allocated Qty|Rate|Status";
    var TblObj = GetObjectByID('Tbl_' + sMatType);
    MatType_putHeading(sVal, TblObj, sMatType);
   
}

function MatType_putHeading(sHeading, TblObj, TblTypeID) {
    if (TblObj == null) return;

    var i, iWidth, objRow, objCell, aCells, ColLenght;

    // --- Focus on New Row ----------------
    objRow = TblObj.rows[0];
    if (objRow == undefined) {
        objRow = TblObj.insertRow(0);
    }


    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ColLenght = aCells.length;

    for (i = 0; i < ColLenght; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 6 || i == 7 || i == 8) { objCell.setAttribute("colspan", "2"); }
         iWidth = ((i == 3) ? "10%" : "5%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function MatType_AddItem(sMatType, sRowID, sItemMRPCSID, sPOMRPRWID, sPOItemDtlID, sMRPNo, sItemID, sItemNo, sItemName, sItemQty, sMatID, sMat_CatID, sMatNo, sMatDescr, sMatTypeID, iReqQty, sReqQtyCUnitID, AllocateQty, sQtyAllocateUnitID, IsColor, IsWidth, sColorID, sColorDS, sWidth, iInHandStock, StockUnitID, StockUnitDS, iMatAddMode, MatStatus, MRPStatus, iIsIncluded, MatRate) {
     //31 Variable
    var sHTML = "", iWidth, sAlign, IColorFlag = 0,iReadOnly=0;
    IColorFlag = (sRowID == "N" || sRowID == "" ? 1 : 0);
    iReadOnly = (iAStatus == 70 || iAStatus == 80 || iAStatus == 85 || iAStatus == 50 ? 1 : 0);
   
    var TblObj = GetObjectByID('Tbl_' + sMatType);
    if (TblObj == null) return;
    
    var Tr_index = TblObj.rows.length;
    var objRow = TblObj.insertRow(Tr_index);
    objRow.setAttribute("id", Tr_index); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (i = 0; i < 14; i++) {
        var objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2' >" + (Tr_index) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdRowID_" + sMatType + "_" + Tr_index + "' name='hdRowID_" + sMatType + "_" + Tr_index + "' value='" + sRowID + "' />";

                sHTML += "<input type='hidden' id='hdMRPCSID_" + sMatType + "_" + Tr_index + "' name='hdMRPCSID_" + sMatType + "_" + Tr_index + "' value='" + sItemMRPCSID + "' />";
                sHTML += "<input type='hidden' id='hdMRPRWID_" + sMatType + "_" + Tr_index + "' name='hdMRPRWID_" + sMatType + "_" + Tr_index + "' value='" + sPOMRPRWID + "' />";
                sHTML += "<input type='hidden' id='hdPOItemDtlID_" + sMatType + "_" + Tr_index + "' name='hdPOItemDtlID_" + sMatType + "_" + Tr_index + "' value='" + sPOItemDtlID + "' />";
                sHTML += "<input type='hidden' id='hdMRPID_" + sMatType + "_" + Tr_index + "' name='hdMRPID_" + sMatType + "_" + Tr_index + "' value='" + sMRPNo + "' />";

                sHTML += "<input type='hidden' id='hdItemID_" + sMatType + "_" + Tr_index + "' name='hdItemID_" + sMatType + "_" + Tr_index + "' value='" + sItemID + "' />";
                sHTML += "<input type='hidden' id='hdMatID_" + sMatType + "_" + Tr_index + "' name='hdMatID_" + sMatType + "_" + Tr_index + "' value='" + sMatID + "' />";
                sHTML += "<input type='hidden' id='hdMatType_" + sMatType + "_" + Tr_index + "' name='hdMatType_" + sMatType + "_" + Tr_index + "' value='" + sMatTypeID + "' />";
                sHTML += "<input type='hidden' id='hdMatAddMode_" + sMatType + "_" + Tr_index + "' name='hdMatAddMode_" + sMatType + "_" + Tr_index + "' value='" + iMatAddMode + "' />";
                sHTML += "<input type='hidden' id='hdMatReqQtyCUnit_" + sMatType + "_" + Tr_index + "' name='hdMatReqQtyCUnit_" + sMatType + "_" + Tr_index + "' value='" + sReqQtyCUnitID + "' />";
                sHTML += "<input type='hidden' id='hdMatAllocateQtyCUnit_" + sMatType + "_" + Tr_index + "' name='hdMatAllocateQtyCUnit_" + sMatType + "_" + Tr_index + "' value='" + sQtyAllocateUnitID + "' />";
                sHTML += "<input type='hidden' id='hdMatStockUnitID_" + sMatType + "_" + Tr_index + "' name='hdMatStockUnitID_" + sMatType + "_" + Tr_index + "' value='" + StockUnitID + "' />";

                sHTML += "<input type='hidden' id='hdMatIsColor_" + sMatType + "_" + Tr_index + "' name='hdMatIsColor_" + sMatType + "_" + Tr_index + "' value='" + IsColor + "' />";
                sHTML += "<input type='hidden' id='hdMatIsWidth_" + sMatType + "_" + Tr_index + "' name='hdMatIsWidth_" + sMatType + "_" + Tr_index + "' value='" + IsWidth + "' />";
                sHTML += "<input type='hidden' id='hdMatColorID_" + sMatType + "_" + Tr_index + "' name='hdMatColorID_" + sMatType + "_" + Tr_index + "' value='" + sColorID + "' />";

                sHTML += "<input type='hidden' id='hdMatStatus_" + sMatType + "_" + Tr_index + "' name='hdMatStatus_" + sMatType + "_" + Tr_index + "' value='" + MatStatus + "' />";
                sHTML += "<input type='hidden' id='hdMRPStatus_" + sMatType + "_" + Tr_index + "' name='hdMRPStatus_" + sMatType + "_" + Tr_index + "' value='" + MRPStatus + "' />";

                break;
            case 1://Checkbox
                sHTML = "<input type='checkbox' id='chkInclude_" + sMatType + "_" + Tr_index + "' name='chkInclude_" + sMatType + "_" + Tr_index + "'  " + ((iReadOnly>0) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  />";
                break;
            case 2:
                sHTML = "<a id='ancItemSetCode_" + sMatType + "_" + Tr_index + "' name='ancItemSetCode_" + sMatType + "_" + Tr_index + "' href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',1,'" + sMRPNo + "')  "
                    + " class='questions Bold SmallCaps' alt='MRP No' Title='MRP No'>" + sMRPNo + "</a>&nbsp;";
             
                break;
            case 3:
                sHTML = "<table width='100%' cellspacing='0' cellpadding='0' border='0'><tr>";
                sHTML += "<td valign='top'><a id='ancItemNo_" + sMatType + "_" + Tr_index + "' name='ancItemNo_" + sMatType + "_" + Tr_index + "' class='questext' " + (sRowID == "N" ? "style='color:red;'" : "") + " >" + sItemNo + "</a>&nbsp;</td>";
                sHTML += "<td align='right' valign='top'>";
                if (sRowID == "N" || sRowID == "") {
                    sHTML += "<img name='ImgItemHelp_" + sMatType + "_" + Tr_index + "' id='ImgItemHelp_" + sMatType + "_" + Tr_index + "' "
                                                + "style='cursor:pointer;  visibility:" + (iReadOnly<1 ? "visible" : "hidden") + "'"
                                                + "  src='../../sysImages/help.gif' title='Select Item' onclick=javascript:ItemHelp(" + Tr_index + ",'" + sMatType + "'); />";
                }
                sHTML += "</td></tr></table>";
                break;
            case 4:
                sHTML = "<input type='text' name='txtItemOQty_" + sMatType + "_" + Tr_index + "' id='txtItemOQty_" + sMatType + "_" + Tr_index + "' "
        		    + " value='" + sItemQty + "' maxlength='10' class='InputNoBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: center' readonly />";
                break;
            case 5:
                sHTML = "<a id='ancItemNo_" + sMatType + "_" + sMatType + "' name='ancItemNo_" + sMatType + "_" + sMatType + "' class='questions Bold SmallCaps'  href=javascript:jsCallMasterForm('MATERIALENT','" + sMatTypeID + "','" + sMat_CatID + "','" + sMatID + "') "
                    + " class='questext' title='Material Name'>" + sMatDescr + "</a>&nbsp;";
                sHTML += "<br><br><table  width='100%' cellspacing='0' cellpadding='0' border='0'>";
                sHTML += "<tr style='" + (IsColor < 1 ? "display:none;" : "") + "'>";
                sHTML += "<td>Color:</td>";
                sHTML += "<td><input type='text' name='txtColorDS_" + sMatType + "_" + Tr_index + "' id='txtColorDS_" + sMatType + "_" + Tr_index + "' class='InputNoBorder questext2' style='width:60px; background-color: transparent; text-align: center' readonly value='" + sColorDS + "' /></td>";
                sHTML += "<td>";

                if (IsColor > 0 && iMatAddMode==2) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtColorDS_" + (sMatType) + "_" + Tr_index + "','hdMatColorID_" + (sMatType) + "_" + Tr_index + "') alt='Select Color' Title='Select Color'  src='../../sysImages/file.gif'  />";
                }
                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += "<tr style='" + (IsWidth < 1 ? "display:none;" : "") + "'>";
                sHTML += "<td>Width:</td>";
                sHTML += "<td><input type='text' name='txtWidthDS_" + sMatType + "_" + Tr_index + "' id='txtWidthDS_" + sMatType + "_" + Tr_index + "' class='" + (iMatAddMode == 2 ? "InputBorder" : "InputNoBorder") + " questext2' style='width:60px; background-color: transparent; text-align: center'  " + (iMatAddMode == 2 && iReadOnly<1 ? "" : "readonly") + "  value='" + sWidth + "' /></td>";
                sHTML += "<td></td>";
                sHTML += "</tr>";
                sHTML += "</table><br>";
                break;
            case 6:
                sHTML = "<input type='text' name='txtReqQty_" + sMatType + "_" + Tr_index + "' id='txtReqQty_" + sMatType + "_" + Tr_index + "' "
        			+ " value='" + iReqQty + "' maxlength='10' class='questext2 " + (iMatAddMode == 2 ? "InputBorder" : "InputNoBorder") + "' "
        			+ " style='width:60px; background-color: transparent; text-align: center'  " + (iMatAddMode == 2 ? "" : "readonly") + " />";
                break;
            case 7:
                sHTML = "<select id='cboReqQty_CUnit_" + sMatType + "_" + Tr_index + "' name='cboReqQty_CUnit_" + sMatType + "_" + Tr_index + "' "
                sHTML += " class='InputBorder questext2' style='width:95%;font-size:x-small;' " + ((sReqQtyCUnitID == "" || iMatAddMode == 2) && iReadOnly<1 ? "" : "disabled") + "  ></select>";
                break;

            case 8:
                sHTML = "<input type='text' name='txtInhandStock_" + sMatType + "_" + Tr_index + "' id='txtInhandStock_" + sMatType + "_" + Tr_index + "' "
        			+ " value='" + iInHandStock + "' maxlength='10' class='InputNoBorder questext2' readonly "
        			+ " style='width:60px; background-color: transparent; text-align: center' />";
                break;
            case 9:
                sHTML = StockUnitDS;
                break;
            case 10:
                sHTML = "<input type='text' name='txtReqQtyAfterConversion_" + sMatType + "_" + Tr_index + "' id='txtReqQtyAfterConversion_" + sMatType + "_" + Tr_index + "'  "
        			+ " value='' maxlength='10'  "
        			+ " style='width:50px; background-color: transparent; text-align: center' disabled  class='InputNoBorder questext2' />";

                sHTML += "<input type='text' name='txtAllocateQty_" + sMatType + "_" + Tr_index + "' id='txtAllocateQty_" + sMatType + "_" + Tr_index + "'  "
        			+ " value='" + AllocateQty + "' maxlength='10'  "
        			+ " style='width:60px; background-color: transparent; text-align: center' " + ((iReadOnly > 0) ? " disabled  class='InputNoBorder questext2'" : " class='InputBorder questext2' ") + " />";
                break;
            case 11:
                sHTML = "<select id='cboAllocateQty_Unit_" + sMatType + "_" + Tr_index + "' name='cboAllocateQty_Unit_" + sMatType + "_" + Tr_index + "' "
                sHTML += " class='InputBorder questext2' style='width:95%;font-size:x-small;' " + ((iReadOnly > 0) ? " disabled " : "disabled") + "></select>"
                break;
            case 12:
                sHTML = "<input type='text' name='txtRate_" + sMatType + "_" + Tr_index + "' id='txtRate_" + sMatType + "_" + Tr_index + "'  "
        			+ " value='" + MatRate + "' maxlength='10' onblur='checkMoney(this, 0)' "
        			+ " style='width:60px; background-color: transparent; text-align: center' " + ((iReadOnly > 0) ? " disabled  class='InputNoBorder questext2'" : " class='InputBorder questext2' ") + " />";
                break;
            case 13:

                if (iAStatus > 20) {
                    sHTML = "<span class='ErrorMessage'>" + (MatStatus == 1 ? "Allocated" : (MatStatus == 2 ? "Released" : (MatStatus == 3 ? "Deallocated" : "<span style='color:gray;'>Not Allocated</span>"))) + "</span>";
                }
                else {
                    sHTML = "<span class='ErrorMessage'>" + (MatStatus == 1 ? "Allocated" : (MatStatus == 2 ? "Released" : (MatStatus == 3 ? "Deallocated" : "Pending"))) + "</span>";
                }
              
                break;
            case 14:
                sHTML = "";
                if (iAStatus == 70 && MatStatus == 1) {
                    sHTML += "<table>";
                    sHTML += "<tr>";
                    sHTML += "<td valign='middle'><input type='radio' id='rdMatStatus_" + sMatType + "_" + Tr_index + "_1' name='rdMatStatus_" + sMatType + "_" + Tr_index + "' value='1' onclick=javascript:MatStatusChange('" + sMatType + "'," + Tr_index + ",1) " + (MatStatus == 1 ? "checked" : "") + " />Allocate</td>";
                    sHTML += "<td valign='middle'><input type='radio' id='rdMatStatus_" + sMatType + "_" + Tr_index + "_2' name='rdMatStatus_" + sMatType + "_" + Tr_index + "' value='2' onclick=javascript:MatStatusChange('" + sMatType + "'," + Tr_index + ",2) " + (MatStatus == 2 ? "checked" : "") + " />Release</td>";
                    sHTML += "<td valign='middle'><input type='radio' id='rdMatStatus_" + sMatType + "_" + Tr_index + "_3' name='rdMatStatus_" + sMatType + "_" + Tr_index + "' value='3' onclick=javascript:MatStatusChange('" + sMatType + "'," + Tr_index + ",3) " + (MatStatus == 3 ? "checked" : "") + " />Deallocate</td>";
                    sHTML += "</tr>";
                    sHTML += "</table>";
                }
                break;
            default:         // 
                continue;
                break;
                
        } //End Switch
        if (IColorFlag > 0) {
            objCell.setAttribute('class', 'yellow');
        }
        iWidth = ((i == 3) ? "10%" : "5%");
        sAlign = ((i == 0 || i == 1 || i == 2 || i == 4 || i == 12) ? "center" : ((i == 6 || i == 8 || i == 10) ? "right" : "left"));
        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, ((i == 3) ? "top" : "top"), iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0),1, 0, 1);
    }
    var DivCount = GetObjectByID('MatCount_' + sMatType);
    if (IColorFlag > 0) {

        Mat_SetIndex(sMatType, Tr_index);
        DivCount.setAttribute('style','color:red');
        
    }
    FillComboFromArray('cboReqQty_CUnit_' + sMatType + '_' + Tr_index, UnitArray, 'hdMatReqQtyCUnit_' + sMatType + '_' + Tr_index, "Select Unit", "Select Unit");
    FillComboFromArray('cboAllocateQty_Unit_' + sMatType + '_' + Tr_index, UnitArray, 'hdMatAllocateQtyCUnit_' + sMatType + '_' + Tr_index, "Select Unit", "Select Unit");
    SetAttributeByID('chkMat_SelectAll_' + sMatType, 'chk', 'visibility', (Tr_index > 0 && iReadOnly==0 ? "visible" : "hidden"));
    objRow.setAttribute("onclick", "Mat_SetIndex('" + sMatType + "','" + Tr_index + "');"); 	//-- assign listindex --//
   
    DivCount.innerHTML = "("+ Tr_index +")";
}
function MatStatusChange(sMatType, iRow, RDNType) {
    SetRadioLabelByID('rdMatStatus_' + sMatType + '_' + iRow, 'hdMatStatus_' + sMatType + '_' + iRow, RDNType);
}
function Mat_SetIndex(sMatTypeID, iNewIndex) {
    var TblObj = GetObjectByID('Tbl_' + sMatTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    if (iNewIndex >= Tr_index) return;
    if (iNewIndex == Tr_index) return;
    jsTableSelectRow(TblObj, iNewIndex, 1);
}

function ItemHelp(IRow, MatType) {
    SetValueByID('hdRowNo', '', '');
    SetValueByID('hdMatType', '', '');
    SetValueByID('hdRowNo', '', IRow);
    SetValueByID('hdMatType', '', MatType);
    DynamicHelp(0);
    //jsC1Window_ShowWithOutUrl("c1WinControl1", "", "Select Item From PO", 1, false, false, 400, 200);
}
function ItemSelected(iRowNo) {
    var sMRPID = "", ItemDtlID = "", ItemID = "", IOrderQty = 0, ItemDescr = "", ItemNo = "", TR_Index, sMatType;
    TR_Index = GetValueByID('hdRowNo');
    sMatType = GetValueByID('hdMatType');

    sMRPID = GetValueByID('HdMRPRow_ID_' + iRowNo);
    ItemDtlID = GetValueByID('HdPoItemDtlID_' + iRowNo);
    ItemID = GetValueByID('HdItemID_' + iRowNo);
    IOrderQty = GetValueByID('HdItemOQty_' + iRowNo);
    ItemDescr = GetValueByID('HdItemDescr_' + iRowNo);
    ItemNo = GetValueByID('HdItemNo_' + iRowNo);

    var CurrentMat = GetValueByID('hdMatID_' + sMatType + '_' + TR_Index);

    var TblObj = GetObjectByID('Tbl_' + sMatType);
    if (TblObj == null) return;
    var TrIndex = TblObj.rows.length;

    for (var R = 1; R < TrIndex; R++) {
        if (R != TR_Index) {
            var AItemID = GetValueByID('hdItemID_' + sMatType + '_' + R);
            var APOItemDtlID = GetValueByID('hdPOItemDtlID_' + sMatType + '_' + R);
            var AMaterialID = GetValueByID('hdMatID_' + sMatType + '_' + R);
            if (CurrentMat == AMaterialID && APOItemDtlID == ItemDtlID && ItemID == AItemID)
            { alert('Please select different Item because material already exits in this MRP!');return; }
            
        }
        
    }

    SetValueByID('ancItemSetCode_' + sMatType + '_' + TR_Index, 'html', sMRPID);
    SetValueByID('ancItemNo_' + sMatType + '_' + TR_Index, 'html', ItemNo);
    SetValueByID('txtItemOQty_' + sMatType + '_' + TR_Index, '', IOrderQty);

    SetValueByID('hdMRPID_' + sMatType + '_' + TR_Index, '', sMRPID);
    SetValueByID('hdPOItemDtlID_' + sMatType + '_' + TR_Index, '', ItemDtlID);
    SetValueByID('hdItemID_' + sMatType + '_' + TR_Index, '', ItemID);

    SetValueByID('hdRowNo', '', '');
    SetValueByID('hdMatType', '', '');

    SetAttributeByID('ancItemNo_' + sMatType + '_' + TR_Index, '', 'color', '');
    jsC1Window_Hide("c1WinControl1");

}

function SaveMaterialDetail(sMatTypeID) {
    var str = "",MRPStatus,MatStatus;
    var RowID = "", MRPCSID = "", MRPID = "", ItemDtlID = "", ItemID = "", MRPPRWID = "", ItemQty = 0, MatID = "", Mat_ColorID = "", Mat_Width="", MatRQty = 0, MatAQty = 0, IsSelect = 0, iMatAddMode = 0, sColorID, sWidth, sReqQtyUnitID, sAQtyUnitID, Mat_Rate = 0;
    var TblObj = GetObjectByID('Tbl_' + sMatTypeID);
    if (TblObj == null) return; 
    var Tr_index = TblObj.rows.length;
    for (i = 1; i < Tr_index; i++) {
        RowID = GetValueByID('hdRowID_' + sMatTypeID + '_' + i);
        MRPID = GetValueByID('hdMRPID_' + sMatTypeID + '_' + i);
        MRPCSID = GetValueByID('hdMRPCSID_' + sMatTypeID + '_' + i);
        MRPPRWID = GetValueByID('hdMRPRWID_' + sMatTypeID + '_' + i);

        ItemDtlID = GetValueByID('hdPOItemDtlID_' + sMatTypeID + '_' + i);
        ItemID = GetValueByID('hdItemID_' + sMatTypeID + '_' + i);
        ItemQty = GetValueByID('txtItemOQty_' + sMatTypeID + '_' + i);
        
        MatID = GetValueByID('hdMatID_' + sMatTypeID + '_' + i);
        MatRQty = GetValueByID('txtReqQty_' + sMatTypeID + '_' + i);
        sReqQtyUnitID = GetValueByID('cboReqQty_CUnit_' + sMatTypeID + "_" + i, 'vcbo');
        MatAQty = GetValueByID('txtAllocateQty_' + sMatTypeID + '_' + i);
        sAQtyUnitID = GetValueByID('cboAllocateQty_Unit_' + sMatTypeID + "_" + i, 'vcbo');
        iMatAddMode = getInteger(GetValueByID('hdMatAddMode_' + sMatTypeID + '_' + i));
        Mat_Rate = GetValueByID('txtRate_' + sMatTypeID + '_' + i);
        IsSelect = getInteger(GetValueByID('chkInclude_' + sMatTypeID + '_' + i, 'nchk'));

        MatStatus = getInteger(GetValueByID('hdMatStatus_' + sMatTypeID + '_' + i));
        MRPStatus = getInteger(GetValueByID('hdMRPStatus_' + sMatTypeID + '_' + i));

        sColorID = GetValueByID('hdMatColorID_' + sMatTypeID + '_' + i);
        sWidth = GetValueByID('txtWidthDS_' + sMatTypeID + '_' + i);

        str += ((str == '') ? "" : "|");
        str += RowID; //RowID  0
        str += "~" + MRPID; //RowID  1
        str += "~" + MRPCSID; //RowID  2
        str += "~" + ItemDtlID; //RowID  3
        str += "~" + ItemID; //RowID  4
        str += "~" + ItemQty; //RowID  5
        str += "~" + MatID; //RowID  6
        str += "~" + sColorID; //RowID  7
        str += "~" + sWidth; //RowID  8
        str += "~" + MatRQty; //RowID  9
        str += "~" + sReqQtyUnitID; //RowID  10
        str += "~" + MatAQty; //RowID  11
        str += "~" + sAQtyUnitID; //RowID  12
        str += "~" + iMatAddMode; //RowID  13
        str += "~" + MRPPRWID; //RowID  14
        str += "~" + MatStatus; //RowID  15
        str += "~" + MRPStatus; //RowID  16
        str += "~" + IsSelect; //RowID 17
        str += "~" + Mat_Rate; //RowID 18

    }
  
    SetValueByID('hdMatTypeSave_' + sMatTypeID, '', str);
    return true;
}


function Mat_SetArrayValueByID(IsChecked, sMatType) {

    var TblObj = GetObjectByID('Tbl_' + sMatType);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    SetArrayValueByID('chkInclude_' + sMatType, 'chk', IsChecked, Tr_index, false);
   
}

//--------------------------------------------------------------Dynamic Table Creation and Bind End--------------------------------------------//
//--------------------------------------------------------------Dynamic Table Creation and Bind End--------------------------------------------//


//--------------------------------------------------------------MRPList Ref--------------------------------------------//
function DynamicHelp(Type) {
    var sVal = "";
    var TblObj = GetObjectByID('Tbl_Help');
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    if (Type == 1) {
        sVal = "S.No|Item No|MRP No|Qty|Material|MRP Status";
    } else if (Type == 0) {
        sVal = "S.No|MRP No|Item No|Qty";
    }
    else {
        sVal = "S.No|MRP No|Item No|Total Material|";
    }

    for (var x = Tr_index - 1; x > 0; x--) {
        TblObj.deleteRow(x);
    }

    AddDynamicHelpHdr(TblObj, sVal, Type);
    if (Type == 1) {
        for (var i = 0; i < MRPListArray_Not.length; i++) {
            AddNotExistsMRP(TblObj, MRPListArray_Not[i]["POItemDtlID"], MRPListArray_Not[i]["MRPID"], MRPListArray_Not[i]["MRPStatus"], MRPListArray_Not[i]["D_ItemID"], MRPListArray_Not[i]["I_ItemNo"], MRPListArray_Not[i]["D_OrderQty"], MRPListArray_Not[i]["I_Particulars"], MRPListArray_Not[i]["sMaterialString"]);
        }


        jsC1Window_ShowWithOutUrl("c1WinControl1", "", "Import Material From MRP", 1, false, false, 650, 400);
    }
    else if (Type == 0) {

        for (var i = 0; i < MRPListArray_Yes.length; i++) {
            AddExistsMRP(TblObj, MRPListArray_Yes[i]["MRPID"], MRPListArray_Yes[i]["POItemDtlID"], MRPListArray_Yes[i]["I_ItemID"], MRPListArray_Yes[i]["I_ItemNo"], MRPListArray_Yes[i]["I_OrderQty"], MRPListArray_Yes[i]["I_Particulars"]);
        }

        jsC1Window_ShowWithOutUrl("c1WinControl1", "", "Select Item From PO", 1, false, false, 400, 200);
    }
    else {
        
        for (var i = 0; i < MRPListArray_Release.length; i++) {
            AddCommonEvent(TblObj, MRPListArray_Release[i]["MRPID"], MRPListArray_Release[i]["ItemNo"], MRPListArray_Release[i]["TotalMaterial"], MRPListArray_Release[i]["MaterialList"], Type);
        }
        jsC1Window_ShowWithOutUrl("c1WinControl1", "", (Type == 2 ? "Release Material Against MRP" : "Deallocate Material Against MRP"), 1, false, false, 650, 400);
    }
}

function AddExistsMRP(TblObj, MRP_RowID, POItemDtlID, I_ItemID, I_ItemNo, I_OrderQty, I_Particulars) {
    var objCell, sHTML;
    var Tr_index = TblObj.rows.length;
    var objRow = TblObj.insertRow(Tr_index);
    objRow.setAttribute("id", Tr_index); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (var i = 0; i < 4; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {

            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + Tr_index + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='HdPoItemDtlID_" + Tr_index + "' name='HdPoItemDtlID_" + Tr_index + "'  value='" + POItemDtlID + "'/>";
                sHTML += "<input type='hidden' id='HdMRPRow_ID_" + Tr_index + "' name='HdMRPRow_ID_" + Tr_index + "'  value='" + MRP_RowID + "'/>";
                sHTML += "<input type='hidden' id='HdItemID_" + Tr_index + "' name='HdItemID_" + Tr_index + "'  value='" + I_ItemID + "'/>";
                sHTML += "<input type='hidden' id='HdItemNo_" + Tr_index + "' name='HdItemNo_" + Tr_index + "'  value='" + I_ItemNo + "'/>";
                sHTML += "<input type='hidden' id='HdItemOQty_" + Tr_index + "' name='HdItemOQty_" + Tr_index + "'  value='" + I_OrderQty + "'/>";
                sHTML += "<input type='hidden' id='HdItemDescr_" + Tr_index + "' name='HdItemDescr_" + Tr_index + "'  value='" + I_Particulars + "'/>";
                break;
            case 1: // Sr. No.
                sHTML = "<a id='ancMRPRowID_" + Tr_index + "' name='ancMRPRowID_" + Tr_index + "' onclick='javascript:ItemSelected(" + Tr_index + ")' "
                    + " class='questions SmallCaps' style='cursor:pointer;'>" + MRP_RowID + "</a>&nbsp;";
                break;
            case 2: // Sr. No.
                sHTML = "<a id='ancItemNo_" + Tr_index + "' name='ancItemNo_" + Tr_index + "' onclick='javascript:ItemSelected(" + Tr_index + ")' "
                    + " class='questions SmallCaps' style='cursor:pointer;'>" + I_ItemNo + "</a>&nbsp;";
                break;
            case 3: // Sr. No.
                sHTML = "<a id='ancItemQty_" + Tr_index + "' name='ancItemQty_" + Tr_index + "' onclick='javascript:ItemSelected(" + Tr_index + ")' "
                    + " class='questions SmallCaps' style='cursor:pointer;'>" + I_OrderQty + "</a>&nbsp;";
                break;
        }
        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", ((i == 3) ? "middle" : "top"), "");
        jsTableSetCellBorder(objCell, 1, 1, 1, 1);
    }

}
function AddNotExistsMRP(TblObj, POItemDtlID, MRPID, MRPStatus, D_ItemID, I_ItemNo, D_OrderQty, I_Particulars,sMaterialString) {
    var objCell, sHTML, iValid = 0;
    iValid = (MRPStatus == 70 ? 1 : 0);
    var Tr_index = TblObj.rows.length;
    var objRow = TblObj.insertRow(Tr_index);
    objRow.setAttribute("id", Tr_index); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (var i = 0; i < 6; i++) {
      objCell = objRow.insertCell(i);
      switch (i) {
          case 0: // Sr. No.
              sHTML = "<span class='questext2'>" + Tr_index + ".&nbsp;</span>";
              sHTML += "<input id='hdPOItemDtlID_" + Tr_index + "' name='hdPOItemDtlID_" + Tr_index + "' type='hidden' value='" + POItemDtlID + "' />";
              sHTML += "<input id='hdMRPID_" + Tr_index + "' name='hdMRPID_" + Tr_index + "' type='hidden' value='" + MRPID + "' />";
              sHTML += "<input id='hdItemQty_" + Tr_index + "' name='hdItemQty_" + Tr_index + "' type='hidden' value='" + D_OrderQty + "' />";
              sHTML += "<input id='hdItemID_" + Tr_index + "' name='hdItemID_" + Tr_index + "' type='hidden' value='" + D_ItemID + "' />";
              sHTML += "<input id='hdItemNo_" + Tr_index + "' name='hdItemNo_" + Tr_index + "' type='hidden' value='" + I_ItemNo + "' />";
              sHTML += "<input id='hdItemDescr_" + Tr_index + "' name='hdItemDescr_" + Tr_index + "' type='hidden' value='" + I_Particulars + "' />";
              break;
//          case 1: // Sr. No.
//              sHTML = "<input type='checkbox' id='chkInclude_" + Tr_index + "' name='chkInclude_" + Tr_index + "' value='1' " + (MRPID==""?"style='visibility:hidden;'":"") + " />";
//              break;
          case 1: // Sr. No.
              sHTML = "<a id='ancItemSetCode_" + Tr_index + "' name='ancItemSetCode_" + Tr_index + "'   "
                    + " class='questext'>" + I_ItemNo + "</a>&nbsp;";
              break;
          case 2: // MRP No
              sHTML = "<a id='ancItemSetCode_" + Tr_index + "' name='ancItemSetCode_" + Tr_index + "' > " + MRPID + "</a>  ";
              break;
          case 3: // Sr. No.
              sHTML = "<a id='ancItemSetCode_" + Tr_index + "' name='ancItemSetCode_" + Tr_index + "'  "
                    + " class='questext'>" + D_OrderQty + "</a>&nbsp;";
              break;
          case 4: // Sr. No.
              sHTML = "<table id='TBLITEMMAT_" + Tr_index + "' name='TBLITEMMAT_" + Tr_index + "' width='100%' cellspacing='0' cellpadding='0' border='0'>";
              sHTML += "<tr height='22' class='silver' " + (sMaterialString == "" ? "style='visibility:hidden;'" : "") + ">";
              sHTML += "<td align='center' width='1%' class='BorderRightSilver BorderBottomSilver'>S.No</td>";
              sHTML += "<td align='center' width='1%' class='BorderRightSilver BorderBottomSilver'><input type='checkbox' id='chkAllSelected_" + Tr_index + "' name='chkAllSelected_" + Tr_index + "' onclick=javascript:ChkSetArrayValueByID('TBLITEMMAT_" + Tr_index + "',this.checked,'chkMatSelected_" + Tr_index + "')  " + (iValid > 0 ? "" : "disabled") + " /></td>";
              sHTML += "<td class='BorderRightSilver BorderBottomSilver'>Mat Name</td>";
              sHTML += "<td width='5%' align='center' class='BorderBottomSilver'>";
              if (iValid > 0) {
                  sHTML += "<a id='ancItemSetCode_" + Tr_index + "' name='ancItemSetCode_" + Tr_index + "'class='SmallCaps Bold' title='Import MRP' style='cursor:pointer;color:blue;' onclick=javascript:MRP_HelpSelected(" + Tr_index + ") >Import Material</a> ";
              }
              sHTML += "</td>";
              sHTML += "</tr>";

              sHTML += Add_MaterialInList(sMaterialString, Tr_index, iValid);
              sHTML += "</table><br>";
            
              break;
          case 5: // Sr. No.
              sHTML = "<a id='ancItemSetCode_" + Tr_index + "' name='ancItemSetCode_" + Tr_index + "'  "
                    + " class='ErrorMessage'>" + (MRPID == "" ? "MRP Not Generate" : (MRPStatus == 0 ? "In Progress" : (MRPStatus == 75 ? "Verified" : (MRPStatus == 70 ? "Approved" : (MRPStatus == 20 ? "On Hold" : (MRPStatus == 50 ? "Canceled" : "In Progress")))))) + "</a>&nbsp;";
              break;
          default:
              break;
      }
      objCell.innerHTML = sHTML;
      jsTableSetCellFormat(objCell, "lighter", "xx-small", ((i == 3 || i == 4) ? "left" : "center"), ((i == 3) ? "top" : "top"), "");
      jsTableSetCellBorder(objCell, 1, 0, 0, 1);
  }

}
function ChkSetArrayValueByID(TBLITEMMAT, IsChecked, chkArray) {
    var TblObj = GetObjectByID(TBLITEMMAT);
    if (TblObj == null) return;
    var Trindex = TblObj.rows.length;
    SetArrayValueByID(chkArray, 'chk', IsChecked, Trindex, false);

}

function Add_MaterialInList(sStringMat, Tr_index,Valid) {
    var sHT = "", MainA, SubA,IsColor=0,IsWidth=0;
    MainA = sStringMat.split("!");
    if (MainA.length < 1) { return ""; }
    for (var M = 0; M < MainA.length; M++) {
        if (MainA[M] == "") { continue; }
        SubA = MainA[M].split("^");
        if (SubA.length < 3) { continue; }
        IsColor = SubA[9];
        IsWidth = SubA[10];
        sHT += "<tr height='22'>";

        sHT += "<td class='BorderRightSilver BorderBottomSilver' align='center'>" + (M + 1) + "";

        sHT += "<input id='hdCS_MatType_" + Tr_index + "_" + (M + 1) + "' name='hdCS_MatType_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[1] + "' />";

        sHT += "<input id='hdItemTypeID_" + Tr_index + "_" + (M + 1) + "' name='hdItemTypeID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[2] + "' />";
        sHT += "<input id='hdCS_RowID_" + Tr_index + "_" + (M + 1) + "' name='hdCS_RowID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[3] + "' />";
       
        sHT += "<input id='hdRW_RowID_" + Tr_index + "_" + (M + 1) + "' name='hdRW_RowID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[4] + "' />";

        sHT += "<input id='hd_MatID_" + Tr_index + "_" + (M + 1) + "' name='hd_MatID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[5] + "' />";
        sHT += "<input id='hd_MatCatID_" + Tr_index + "_" + (M + 1) + "' name='hd_MatCatID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[6] + "' />";
        sHT += "<input id='hd_MatDescr_" + Tr_index + "_" + (M + 1) + "' name='hd_MatDescr_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[7] + "' />";
        sHT += "<input id='hd_MatQty_" + Tr_index + "_" + (M + 1) + "' name='hd_MatQty_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[8] + "' />";

        sHT += "<input id='hd_MatIsColor_" + Tr_index + "_" + (M + 1) + "' name='hd_MatIsColor_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[9] + "' />";
        sHT += "<input id='hd_MatIsWidth_" + Tr_index + "_" + (M + 1) + "' name='hd_MatIsWidth_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[10] + "' />";

       
        sHT += "<input id='hd_MatColorID_" + Tr_index + "_" + (M + 1) + "' name='hd_MatColorID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[11] + "' />";
        sHT += "<input id='hd_MatColorDS_" + Tr_index + "_" + (M + 1) + "' name='hd_MatColorDS_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[12] + "' />";
        sHT += "<input id='hd_MatWidth_" + Tr_index + "_" + (M + 1) + "' name='hd_MatWidth_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[13] + "' />";


        sHT += "<input id='hd_MatQtyCUnit_" + Tr_index + "_" + (M + 1) + "' name='hd_MatQtyCUnit_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[14] + "' />";
        sHT += "<input id='hd_MatAUnit_" + Tr_index + "_" + (M + 1) + "' name='hd_MatAUnit_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[14] + "' />";

        sHT += "<input id='hd_MatInHandStock_" + Tr_index + "_" + (M + 1) + "' name='hd_MatInHandStock_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[15] + "' />";
        sHT += "<input id='hd_MatStockUnitID_" + Tr_index + "_" + (M + 1) + "' name='hd_MatStockUnitID_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[16] + "' />";
        sHT += "<input id='hd_MatStockUnitDS_" + Tr_index + "_" + (M + 1) + "' name='hd_MatStockUnitDS_" + Tr_index + "_" + (M + 1) + "' type='hidden' value='" + SubA[17] + "' />";
        sHT += "";
        sHT += "</td>";
        sHT += "<td class='BorderRightSilver BorderBottomSilver' align='center'><input type='checkbox' id='chkMatSelected_" + Tr_index + "_" + (M + 1) + "' name='id='chkMatSelected_" + Tr_index + "_" + (M + 1) + "'' " + (Valid > 0 ? "" : "disabled") + " /></td>";
        sHT += "<td class='BorderRightSilver BorderBottomSilver'>" + SubA[7] + "";
        sHT += "</td>";
        sHT += "<td class='BorderBottomSilver' width='30%'>";
        sHT += "<table width='100%' cellspacing='0' cellpadding='0' border='0'>";
        sHT += "<tr height='20' " + (IsColor < 1 ? "style='display:none'" : "") + ">";
        sHT += "<td align='left' class='BorderBottom'>Color:</td>";
        sHT += "<td class='BorderBottom' align='right'>" + SubA[12] + "</td>";
        sHT += "</tr>";

        sHT += "<tr height='20' " + (IsWidth < 1 ? "style='display:none'" : "") + ">";
        sHT += "<td align='left' class='BorderBottom'>Width:</td>";
        sHT += "<td class='BorderBottom' align='right'>" + SubA[13] + "</td>";
        sHT += "</tr>";

        sHT += "<tr height='20'>";
        sHT += "<td align='left'>Qty:</td>";
        sHT += "<td align='right'>" + SubA[8] + "</td>";
        sHT += "</tr>";

        sHT += "</table>";
        sHT += "</td>";
        sHT += "</tr>";
    }
    return sHT;
}

function AddDynamicHelpHdr(TblObj, sVal,Type) {
   

    var i, iWidth, objRow, objCell, aCells, ColLenght;

    // --- Focus on New Row ----------------
    objRow = TblObj.rows[0];
    if (objRow == undefined) {
        objRow = TblObj.insertRow(0);
    }


    jsTableClearRows(objRow);

    aCells = sVal.split("|");
    ColLenght = aCells.length;

    for (i = 0; i < ColLenght; i++) {

        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (Type == 1) { iWidth = ((i == 4) ? "10%" : "1%"); } else if (Type == 2 || Type == 3) { iWidth = ((i == 4) ? "10%" : "1%"); } else { iWidth = ((i == 3) ? "10%" : "15%"); }
       
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function MRP_HelpSelected(TBL_INDEX) {
    var iExistsFlag,sMatRQty = 0, ItemTypeID,IsSelectedFlag=0;
    var Mat_ID,Mat_CatID, Mat_CSID, Mat_RWID, Mat_Type, Mat_Descr, sMat_ColorDs, sMat_ColorID, sMat_Width, Mat_IsColor, Mat_IsWidth, M_RQty, M_RQtyCUnitID, M_AUnitID, InHandStock, InHandStockUnitID, InHandStockUnitDS;
    

    var MRP_ID, PO_ItemDtlID, PO_ItemID, PO_ItemNo, PO_ItemDesc, PO_ItemQty;
    MRP_ID = GetValueByID('hdMRPID_' + TBL_INDEX);
    PO_ItemDtlID = GetValueByID('hdPOItemDtlID_' + TBL_INDEX);
    PO_ItemID = GetValueByID('hdItemID_' + TBL_INDEX);
    PO_ItemNo = GetValueByID('hdItemNo_' + TBL_INDEX);
    PO_ItemDesc = GetValueByID('hdItemDescr_' + TBL_INDEX);
    PO_ItemQty = GetValueByID('hdItemQty_' + TBL_INDEX);
    var TBL_MT_OBJ = GetObjectByID('TBLITEMMAT_' + TBL_INDEX);
    if (TBL_MT_OBJ == null) return;
    var TBL_MT_OBJ_Index = TBL_MT_OBJ.rows.length;
  
    if (TBL_MT_OBJ_Index < 2) return;

    for (var E = 1; E < TBL_MT_OBJ_Index; E++) {
        if (getInteger(GetValueByID('chkMatSelected_' + TBL_INDEX + '_' + E, 'nchk')) == 1) {
            IsSelectedFlag = 1;
            iExistsFlag = 0;
            ItemTypeID = GetValueByID('hdItemTypeID_' + TBL_INDEX + '_' + E);
            Mat_Type = getInteger(GetValueByID('hdCS_MatType_' + TBL_INDEX + '_' + E));
            Mat_CSID = GetValueByID('hdCS_RowID_' + TBL_INDEX + '_' + E);
            Mat_RWID = GetValueByID('hdRW_RowID_' + TBL_INDEX + '_' + E);
            Mat_ID = GetValueByID('hd_MatID_' + TBL_INDEX + '_' + E);

            Mat_CatID = GetValueByID('hd_MatCatID_' + TBL_INDEX + '_' + E);
            Mat_Descr = GetValueByID('hd_MatDescr_' + TBL_INDEX + '_' + E);
            M_RQty = getNumeric(GetValueByID('hd_MatQty_' + TBL_INDEX + '_' + E));

            sMat_ColorDs = GetValueByID('hd_MatColorDS_' + TBL_INDEX + '_' + E);
            sMat_ColorID = GetValueByID('hd_MatColorID_' + TBL_INDEX + '_' + E);
            sMat_Width = GetValueByID('hd_MatWidth_' + TBL_INDEX + '_' + E);


            Mat_IsColor = getInteger(GetValueByID('hd_MatIsColor_' + TBL_INDEX + '_' + E));
            Mat_IsWidth = getInteger(GetValueByID('hd_MatIsWidth_' + TBL_INDEX + '_' + E));

            InHandStock = getNumeric(GetValueByID('hd_MatInHandStock_' + TBL_INDEX + '_' + E));

            M_RQtyCUnitID = GetValueByID('hd_MatQtyCUnit_' + TBL_INDEX + '_' + E);

            M_AUnitID = GetValueByID('hd_MatAUnit_' + TBL_INDEX + '_' + E);
            InHandStockUnitID = GetValueByID('hd_MatStockUnitID_' + TBL_INDEX + '_' + E);
            InHandStockUnitDS = GetValueByID('hd_MatStockUnitDS_' + TBL_INDEX + '_' + E);
            //Validation Already Exists
            var TblObj_Valid = GetObjectByID('Tbl_' + ItemTypeID);
            if (TblObj_Valid == null) continue;
            var Tr_index_Valid = TblObj_Valid.rows.length;
            for (var Y = 1; Y < Tr_index_Valid; Y++) {
                var MRPCSID = GetValueByID('hdMRPCSID_' + ItemTypeID + '_' + Y);
                var MRPRWID = GetValueByID('hdMRPRWID_' + ItemTypeID + '_' + Y);
                var MatAddType = getInteger(GetValueByID('hdMatType_' + ItemTypeID + '_' + Y));
                if (MRPCSID == Mat_CSID && MRPRWID == Mat_RWID) { iExistsFlag = 1; break; }

            }
            //Validation Already Exists
            if (iExistsFlag < 1) {
                //function MatType_AddItem(sMatType, sRowID, sItemMRPCSID, sPOMRPRWID, sPOItemDtlID, sMRPNo, sItemID, sItemNo, sItemName, sItemQty, sMatID, sMat_CatID, sMatNo, sMatDescr, sMatTypeID, iReqQty, sReqQtyCUnitID, AllocateQty, sQtyAllocateUnitID, IsColor, IsWidth, sColorID, sColorDS, sWidth, iInHandStock, StockUnitID, StockUnitDS, iMatAddMode, MatStatus, MRPStatus, iIsIncluded) {
                MatType_AddItem(ItemTypeID, "N", Mat_CSID, Mat_RWID, PO_ItemDtlID, MRP_ID, PO_ItemID, PO_ItemNo, PO_ItemDesc, PO_ItemQty, Mat_ID, Mat_CatID, Mat_Descr, Mat_Descr, ItemTypeID, M_RQty, M_RQtyCUnitID, 0, M_AUnitID, Mat_IsColor, Mat_IsWidth, sMat_ColorID, sMat_ColorDs, sMat_Width, InHandStock, InHandStockUnitID, InHandStockUnitDS, Mat_Type, 0, 0, 1);
            }
        }
    }

    if (IsSelectedFlag == 0) {
        alert('Select any Material!');
     }

}

function MRPNotExistsArrayBind(Flag,POItemDtlID, MRPID, MRPStatus, D_ItemID, I_ItemNo, D_OrderQty, I_Particulars, sMaterialString) {
    MRPListArray_Not.push({ Flag: Flag, POItemDtlID: POItemDtlID, MRPID: MRPID, MRPStatus: MRPStatus, D_ItemID: D_ItemID, I_ItemNo: I_ItemNo, I_Particulars: I_Particulars, D_OrderQty: D_OrderQty, sMaterialString: sMaterialString });
}
function MRPExistsArrayBind(Flag, MRP_RowID, POItemDtlID, I_ItemID, I_ItemNo, I_OrderQty, I_Particulars) {
    MRPListArray_Yes.push({ Flag: Flag, MRPID: MRP_RowID, POItemDtlID: POItemDtlID, I_ItemID: I_ItemID, I_ItemNo: I_ItemNo, I_OrderQty: I_OrderQty, I_Particulars: I_Particulars });
}
function MRP_ReleaseArray(MRP_No,ItemNo, TotalMaterial,sMaterialList) {
    MRPListArray_Release.push({ MRPID: MRP_No, ItemNo: ItemNo, TotalMaterial: TotalMaterial, MaterialList: sMaterialList });
}
//--------------------------------------------------------------MRPList Ref--------------------------------------------//


function AddCommonEvent(TblObj, MRP_ID, ItemNo, TotalMaterial, sMaterialList, Type) {
    var objCell, sHTML;
    var Tr_index = TblObj.rows.length;
    var objRow = TblObj.insertRow(Tr_index);
    objRow.setAttribute("id", Tr_index); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (var i = 0; i < 5; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + Tr_index + ".&nbsp;</span>";
                break;
            case 1:
                sHTML = "<a id='ancMRPRowID_" + Tr_index + "' name='ancMRPRowID_" + Tr_index + "'  "
                    + " class='SmallCaps' >" + MRP_ID + "</a>&nbsp;";
                break;
            case 2:
                sHTML = "<a id='ancMRPRowID_" + Tr_index + "' name='ancMRPRowID_" + Tr_index + "' "
                    + " class='SmallCaps' >" + ItemNo + "</a>&nbsp;";
                break;
            case 3:
                sHTML = "<a id='ancMRPRowID_" + Tr_index + "' name='ancMRPRowID_" + Tr_index + "' "
                    + " class='SmallCaps' >" + TotalMaterial + "</a>&nbsp;";
                break;
            case 4:
                sHTML = "<table cellspacing='0' cellpadding='0' border='0' width='100%'>";
                sHTML += "<tr class='silver' height='22'>";
                sHTML += "<td align='center' class='BorderRightSilver'>S.No</td>";
                sHTML += "<td align='center' class='BorderRightSilver'>Material</td>";
                sHTML += "<td align='center' class='BorderRightSilver'>Qty</td>";
                sHTML += "<td align='center'>";
                sHTML += "<a onclick=javascript:ReleaseAndDeallocate(" + Type + ",1,'" + MRP_ID + "','') class='questions SmallCaps' style='cursor:pointer;color:blue;' title='" + (Type == 2 ? "Release all MRP" : "Deallocate all MRP") + " Material' >" + (Type == 2 ? "Release MRP" : "Deallocate MRP") + "</a>";
                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += ReturnMaterialHTML(sMaterialList, Type);
                sHTML += "</table>";
                sHTML += "<br>";
                //                sHTML = "<a id='_" + Tr_index + "' name='ancMRPRowID_" + Tr_index + "' onclick=javascript:MatReleaseAndDeallocate(" + Type + ",'" + MRP_ID + "') "
                //                    + " class='questions SmallCaps' style='cursor:pointer;color:blue;' title='" + (Type == 2 ? "Release" : "Deallocate") + " Material' >" + (Type == 2 ? "Release" : "Deallocate") + "</a>&nbsp;";
                break;
            default:
                sHTML = "";
                break;
        }
        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", "center", ((i == 3) ? "middle" : "top"), "");
        jsTableSetCellBorder(objCell, 1, 1, 1, 1);

    }
    objRow.setAttribute('height', '22');
}
function ReturnMaterialHTML(sMatString, Type) {
    var Str = "", SLArray, MLArray,ADTL_RowID="";
    if (sMatString == "") { return Str; }
    MLArray = sMatString.split("!");
    if (MLArray.length < 1) { return Str; }

    for (var O = 0; O < MLArray.length; O++) { //For Loop Start
        SLArray = MLArray[O].split("^");
        ADTL_RowID = SLArray[0];
        Str += "<tr  height='22'>";
        Str += "<td align='center' class='BorderRightSilver BorderBottomSilver'>" + (O + 1) + ".</td>";
        Str += "<td align='left' class='BorderRightSilver BorderBottomSilver'>" + SLArray[7] + "</td>";
        Str += "<td align='center' class='BorderRightSilver BorderBottomSilver'>" + SLArray[8] + "</td>";
        Str += "<td align='center' class='BorderRightSilver BorderBottomSilver'>";
        Str += "<a onclick=javascript:ReleaseAndDeallocate(" + Type + ",2,'" + SLArray[1] + "','" + ADTL_RowID + "') class='questions SmallCaps' style='cursor:pointer;color:blue;' title='" + (Type == 2 ? "Release" : "Deallocate") + " Material' >" + (Type == 2 ? "Release" : "Deallocate") + "</a>"
        Str += "</td>";
        Str += "<tr>";
    } //For Loop End

    return Str;
}

function ReleaseAndDeallocate(Type, Value, MRPID, ADtlID) {
    var strValue = "";
    //hdReleaseAndDeallocate
    strValue = Type + "|" + Value + "|" + MRPID + "|" + ADtlID;
    if (strValue != "") {
        SetValueByID('hdReleaseAndDeallocate', '', strValue);
        ClickServerSizeButton('btnReleaseAndDeallocate');
    }
}


//:::::::::::::::::::::::::::::::::::Validation Start::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::Validation Start::::::::::::::::::::::::::::::::::::::::::::://
function UpdateValidation(ValidationType) {
    var TotalAllocateQty = 0;
    var POID = GetValueByID('hdPOID');
    var AllocationDate = GetValueByID('hdAllocationDate');
    if (IsBlank(POID)) { alert('Select any PO Ref first!'); return false; }
    if (IsBlank(AllocationDate)) { alert('Select material allocation date!'); return false; }

    arrIDs = sMatTypestring.split('~');
    if (arrIDs.length > 0) {
        for (var t = 0; t < arrIDs.length; t++) {
            if (arrIDs[t] != "") {

                if (ValidationType < 1) {

                    if (!MaterialValidation(arrIDs[t])) { return false; }

                    SaveMaterialDetail(arrIDs[t]);
                }
                else {
                    TotalAllocateQty += MatApprovalValidation(arrIDs[t]);
                    
                }

            }
        }
    }

    if (ValidationType >0) {
        if (TotalAllocateQty == 0) {alert('Allocate any Material Qty.');return false; }
    }
    return true;
}

function SaveValidation() {
    var POID = GetValueByID('hdPOID');
    var AllocationDate = GetValueByID('hdAllocationDate');
    if (IsBlank(POID)) { alert('Select any PO Ref first!'); return false; }
    //if (IsBlank(AllocationDate)) { alert('Select material allocation date!'); return false; }
    return true;
}
function MatApprovalValidation(sMatType) {
    var F = 0, Msg1 = "", Msg2 = "", Msg = "", YFOR = 0, TAll = 0;
        var TRObj, TblObj = GetObjectByID('Tbl_' + sMatType);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    for (var R = 1; R < Tr_index; R++) {
        var ReqQty = getNumeric(GetValueByID('txtReqQty_' + sMatType + '_' + R));
        var AllocatedQty = getNumeric(GetValueByID('txtAllocateQty_' + sMatType + '_' + R));
        TAll += AllocatedQty;
    }

    return TAll;
}
function MaterialValidation(sMatType) {
    var F = 0, Msg1 = "", Msg2 = "", Msg = "", YFOR = 0;
    var TRObj, TblObj = GetObjectByID('Tbl_' + sMatType);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    for (var R = 1; R < Tr_index; R++) {
        TRObj = TblObj.rows[R];
        var D_ItemID = GetValueByID('hdItemID_' + sMatType + '_' + R);
        YFOR = 0;
        var ReqQty = getNumeric(GetValueByID('txtReqQty_' + sMatType + '_' + R));
        var AllocatedQty = getNumeric(GetValueByID('txtAllocateQty_' + sMatType + '_' + R));
        var StockQty = getNumeric(GetValueByID('txtInhandStock_' + sMatType + '_' + R));
        var Mat_AddType = getInteger(GetValueByID('hdMatAddMode_' + sMatType + '_' + R));
        var Mat_IsColor = getInteger(GetValueByID('hdMatIsColor_' + sMatType + '_' + R));
        var Mat_ColorID = GetValueByID('hdMatColorID_' + sMatType + '_' + R);
        var Chk = getInteger(GetValueByID('chkInclude_' + sMatType + '_' + R, 'nchk'));
        if (IsBlank(Mat_ColorID) && Chk > 0 && Mat_AddType == 2 && Mat_IsColor > 0) {
            Mat_SetIndex(sMatType, R);
            alert('Please Select Material Color!');
            return false;
        }
        if (IsBlank(D_ItemID) && Chk > 0 && Mat_AddType==2) {
            Mat_SetIndex(sMatType, R);
            alert('Please Select Item Name!');
            return false;
        }

        if (AllocatedQty > ReqQty)
        { F = 1; Msg1 = "Material allocated Qty can not greater then required Qty"; YFOR = 1; }


        if (AllocatedQty > StockQty)
        { F = 1; Msg2 = "Material allocated Qty can not greater then In hand stock Qty"; YFOR = 1; }

        if (YFOR > 0) {
            SetAttributeByID('txtAllocateQty_' + sMatType + '_' + R, '', 'color', 'Red');
        }
        else {
            SetAttributeByID('txtAllocateQty_' + sMatType + '_' + R, '', 'color', '');
        }

    }


    if (F > 0 || Msg1 != "" || Msg2 != "") {
        if (Msg1 != "" && Msg2 != "") {
            Msg = Msg1 + " and also " + Msg2;
        }
        else {
            Msg = (Msg1 != "" ? Msg1 : Msg2);
        }

        alert(Msg);

        return false;
    }

    return true
}
//:::::::::::::::::::::::::::::::::::Validation End::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::Validation End::::::::::::::::::::::::::::::::::::::::::::::://


//----------------------------------Unit Conversion-------------------------------------------------------
function UnitConversion(TblType, iRow, Type) {

    var Unit_1 = "", Unit_2 = "", CQTY = 0, PQTY = 0, sConstr = "", numval = 0, ConsumQTY = 0;
    var UnitArray = new Array();
    Unit_1 = GetValueByID('cboReqQty_CUnit_' + TblType + '_' + iRow);
    Unit_2 = GetValueByID('cboAllocateQty_Unit_' + TblType + '_' + iRow);
    QTY_1 = getNumeric(GetValueByID('txtReqQty_' + TblType + '_' + iRow));
    QTY_2 = getNumeric(GetValueByID('txtAllocateQty_' + TblType + '_' + iRow));
    if (Unit_1 == Unit_2) {
        SetValueByID('txtReqQtyAfterConversion_' + TblType + '_' + iRow, '', QTY_1);
        //   document.getElementById("UCImg_" + Row).style.visibility = "hidden";
    }
    else {
        sConstr = POMaterialAllocationEntry.GetUnitConversion(Unit_1, Unit_2).value;
        if (sConstr != "") {

            UnitArray = sConstr.split("|");

            if (UnitArray.length > 1) {
                numval = getNumeric(UnitArray[1]);
                //Main Method

                //In This Part Find Consum Qty
                if (UnitArray[0] == "F") {
                    ConsumQTY = QTY_1 * numval;
                }
                else {
                    ConsumQTY = QTY_1 / numval;
                }
                //In This Part Find Consum Qty
                SetValueByID('txtReqQtyAfterConversion_' + TblType + '_' + iRow, '', roundfloat(ConsumQTY,2));


            }
          

        }
        // document.getElementById("UCImg_" + Row).style.visibility = "hidden";

    }


}

//----------------------------------Unit Conversion-------------------------------------------------------

