// ============= Constants ========================================================================
//------ Constants ------//
var tblShipmentTracking = null;
var ShipmentTracking_Cols = 30;
var ShipmentTracking_Heading_Rows = 1;
var ShipmentTracking_Records = 1;
var ShipmentTracking_ListIndex = -1;
var ShipmentTracking_ItemData = new Array();
var ShipmentTracking_StageCombo = '';
ShipmentTracking_ContainerCombo = '';

function ShipmentTracking_setVars(iMode, iScreenType, StageCombo, ContainerCombo) {
    tblShipmentTracking = GetObjectByID('ShipmentTracking_Table');
    ShipmentTracking_StageCombo = StageCombo;
    ShipmentTracking_ContainerCombo = ContainerCombo;

}
// ================================================================================================

// ============= INTERNAL =========================================================================
function ShipmentTracking_SetIndex(iNewIndex) {
    if (iNewIndex >= ShipmentTracking_Records) return;
    if (iNewIndex == ShipmentTracking_ListIndex) return;
    ShipmentTracking_ListIndex = iNewIndex;
    jsTableSelectRow(tblShipmentTracking, iNewIndex, ShipmentTracking_Heading_Rows);    
}
// ================================================================================================


function ShipmentTracking_addItem(sID, sCustomerID, sCusotmerName, sVendorID, sVendorName, sSrNo, sInvoiceID, sInvoiceNo, sPOList, dblInvoiceAmt,
    dDocRecDt, sInspDt, dExFactoryDt, dCargoRecDt, dStuffingDt, sPortOfLoading, bIsActualETD, dETD, sBL, bIsActualETA, dETA, sInvToBilling, sCustomerDocs,
    dPaymentRecDt, sDocsCourierNo, sCourierCompany, sStageID, bIsProcessed, sAWBNo, sVesselName, sPortOfLoadingID, vGoodsValue, sRemarks, sPlanningNo, sSample) {
    
    if (tblShipmentTracking == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, strRMaterialList, n, strcboChange;
    
    iRow = ShipmentTracking_Records;
    objRow = tblShipmentTracking.insertRow(iRow);
    ShipmentTracking_Records++;

    objRow.setAttribute("id", "trShipmentTracking_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < ShipmentTracking_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {

            case 0:             // Select
                sHTML = "<input type='checkbox' id='chkST_Select_" + iRow + "' name='chkST_Select_" + iRow + "' value='1'/>";
                break;

            case 1:             // Select
                sHTML = "<span id='sp_Msg_" + iRow + "' name='sp_Msg_" + iRow + "'></span>";
                break;

            case 2:             // Planning No.
                sHTML = "<input type='text' name='txtST_PlanningNo_" + iRow + "' id='txtST_PlanningNo_" + iRow + "' value='" + sPlanningNo + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;
                
            case 3: 	        // Sr. No.		                
                sHTML = "&nbsp;<input type='text' class='InputNoBorder1 questext2' style='width:50px; height:20px;' name='txtSrNo_" + (iRow) + "' id='txtSrNo_" + (iRow) + "' value='" + sSrNo + "' />";

                sHTML += "<input type='hidden' name='hd_ID_" + (iRow) + "' id='hd_ID_" + (iRow) + "' value='" + sID + "' />";
                sHTML += "<input type='hidden' name='hd_CustomerID_" + (iRow) + "' id='hd_CustomerID_" + (iRow) + "' value='" + sCustomerID + "' />";
                sHTML += "<input type='hidden' name='hd_VendorID_" + (iRow) + "' id='hd_VendorID_" + (iRow) + "' value='" + sVendorID + "' />";
                sHTML += "<input type='hidden' name='hd_InvoiceID_" + (iRow) + "' id='hd_InvoiceID_" + (iRow) + "' value='" + sInvoiceID + "' />";
                sHTML += "<input type='hidden' name='hd_InvoiceNo_" + (iRow) + "' id='hd_InvoiceNo_" + (iRow) + "' value='" + sInvoiceNo + "' />";
                sHTML += "<input type='hidden' name='hd_PortOfLoadingID_" + (iRow) + "' id='hd_PortOfLoadingID_" + (iRow) + "' value='" + sPortOfLoadingID + "' />";
                sHTML += "<input type='hidden' name='hd_POList_" + (iRow) + "' id='hd_POList_" + (iRow) + "' value='" + sPortOfLoadingID + "' />";
                break;

            case 4:             // Customer
                sHTML = "<input type='text' name='txtST_CustomerName_" + iRow + "' id='txtST_CustomerName_" + iRow + "' value='" + sCusotmerName + "' "
                + " class='InputNoBorder1 questext2' readonly style='height:20px;background-Color: transparent;' />";
                
                if (sID == '') {
                    sHTML += "<input type='button' id='btnCustomerSelect_" + iRow + "' name='btnCustomerSelect_" + iRow + "' onclick='OnCustomerHelpSelected(" + iRow + ")' style='display:none;' />";

                    sVal = "javascript:OpenHelp(\"230\",\"hd_CustomerID_" + (iRow) + "\", \"txtST_CustomerName_" + iRow + "\", \"btnCustomerSelect_" + iRow + "\")";
                    sHTML += "<img style='cursor: pointer' alt='Select Customer' onclick='" + sVal + "' src='" + jRootPath + "/sysImages/file.gif' />&nbsp;";
                }
                break;

            case 5:             // Vendor                
                sHTML = "<input type='text' name='txtST_VendorName_" + iRow + "' id='txtST_VendorName_" + iRow + "' value='" + sVendorName + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px; background-Color: transparent;' readonly />";
                
                if (sID == '') {
                    sVal = "javascript:OpenHelp(\"209\",\"hd_VendorID_" + (iRow) + "\", \"txtST_VendorName_" + iRow + "\", \"btnCustomerSelect_" + iRow + "\")";
                    sHTML += "<img style='cursor: pointer' alt='Select Vendor' onclick='" + sVal + "' src='" + jRootPath + "/sysImages/file.gif' />&nbsp;";
                }
                break;

            case 6:             // Invoice
                sHTML = "<input type='text' name='txtST_InvoiceNo_" + iRow + "' id='txtST_InvoiceNo_" + iRow + "' value='" + sInvoiceNo + "' " + (bIsProcessed == 'True'?'readonly':'')
                + " onblur=javascript:OnInvoiceChange(" + iRow + ") style='background-Color: transparent;text-align:left; height:20px; width:150px;color:" + (IsBlank(sInvoiceID) ? 'red' : 'black') + "; display:" + (!IsBlank(sInvoiceID)? 'none' : '') + ";'"
                + " class='InputNoBorder1 questext2 ui-autocomplete-input' autocomplete='off' role='textbox' aria-autocomplete='list' aria-haspopup='true'/>";

                if (!IsBlank(sInvoiceID))
                    sHTML += "&nbsp;<a class='questions' href=javascript:OpenInvoice('" + sInvoiceID + "')>" + sInvoiceNo + "</a>";
                break;

            case 7:             // Sample
//                sHTML = "<input type='text' name='txtST_Sample_" + iRow + "' id='txtST_Sample_" + iRow + "' value='" + sSample + "' " + (bIsProcessed == 'True' ? 'readonly' : '')
//                + " style='background-Color:transparent; text-align:left; height:20px; width:150px;'"
//                + " class='InputNoBorder1 questext2'/>";
                sHTML = "<textarea id='txtST_Sample_" + iRow + "' name='txtST_Sample_" + iRow + "'" + (bIsProcessed == 'True' ? 'readonly' : '') + " style='height:100%' class='InputNoBorder1 questext2'>" + sSample + "</textarea>";
                break;

            case 8:             // POs
                sHTML = "<input type='text' name='txtST_POList_" + iRow + "' id='txtST_POList_" + iRow + "' value='" + sPOList + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; width:0px; height:0px;" + "; background-Color: transparent;' />";

                sHTML += "<input type='hidden' name='hd_PO_" + (iRow) + "' id='hd_PO_" + (iRow) + "' value='' />";

                sHTML += "<br/><span class='questext2' id='spPOs" + iRow + "' name='spPOs" + iRow + "'>" + sPOList.replace(/^\,|\,$/g, '').split(',').join('<br>') + "</span>"
                                
                sVal = "javascript:OpenPOHelp("+ iRow +")";
                sHTML += "<br/><a id='ancAddPO_" + iRow + "' name='ancAddPO_" + iRow + "' style='color:#0582b6;display:" + (GetValueByID('hd_CustomerID_' + iRow) != '' || GetValueByID('hd_VendorID_' + iRow) != '' ? '' : 'none') + "' href='" + sVal + "'/>Add PO</a>";
                sHTML += "<input type='button' id='btnAddPO" + iRow + "' style='display:none;' name='btnAddPO" + iRow + "' onclick=javascript:OnPOSelect(" + iRow + ")>";

                break;
                  
            case 9:             // Invoice Amt
                sHTML = "<input type='text' name='txtST_InvoiceAmt_" + iRow + "' id='txtST_InvoiceAmt_" + iRow + "' value='" + dblInvoiceAmt + "' "
                + " class='InputNoBorder1 questext2' style='text-align:right; height:20px; width:90px; color:" + ((dblInvoiceAmt != vGoodsValue) ? 'red':'black') + "; background-Color: transparent;' />";
                break;

            case 10:             // Document Received Date
                sHTML = JSGetC1DateTextHTML("txtST_DocRDt_" + iRow, "hdST_DocRDt_" + iRow, dDocRecDt, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 11:             // Inspection Date
                sHTML = "<input type='text' name='txtST_InspDt_" + iRow + "' id='txtST_InspDt_" + iRow + "' value='" + sInspDt + "' readonly "
                + " class='InputNoBorder1 questext2' style='text-align:left; width:100px; height:20px;" + "; background-Color: transparent;' />";
                break;

            case 12:             // Ex-Factory Date
                sHTML = JSGetC1DateTextHTML("txtST_ExFactoryDt_" + iRow, "hdST_ExFactoryDt_" + iRow, dExFactoryDt, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 13:             // Cargo Received Date
                sHTML = JSGetC1DateTextHTML("txtST_CargoRecDt_" + iRow, "hdST_CargoRecDt_" + iRow, dCargoRecDt, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 14:             // Stuffing Date
                sHTML = JSGetC1DateTextHTML("txtST_StuffingDt_" + iRow, "hdST_StuffingDt_" + iRow, dStuffingDt, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;
            
            case 15:             // Invoice Packing Details
                sHTML = "<table id='tblInvPacking_" + iRow + "' cellspacing='0' border='0' width='100%'><tr class='silver'>"
                    + "<td class='' align='center'>CBM</td>"
                    + "<td align='center' class='BorderLeftSilver'>Carton Count</td>"
                    + "<td align='center' class='BorderLeftSilver'>AIR LCL/FCL</td>"
                    + "<td align='center' class='BorderLeftSilver'>Container No.</td>"
                    + "<td width='20px' align='center' class='BorderLeftSilver'><a class='lnkAdd' href='javascript:AddPackingRow(" + iRow + ")' title='Add new row'>+</a></td>"
                    + "</tr></table>";
                break;

            case 16:             // Remarks
                sHTML = "<textarea id='txtST_Remarks_" + iRow + "' name='txtST_Remarks_" + iRow + "' style='height:100%' class='InputNoBorder1 questext2'>" + sRemarks + "</textarea>";
                break;

            case 17:             // Port Of Loading
                sHTML = "<input type='text' name='txtST_PortOfLoading_" + iRow + "' readonly id='txtST_PortOfLoading_" + iRow + "' value='" + sPortOfLoading + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";

                if (sInvoiceID == '') {
                    sVal = "javascript:OpenHelp(\"240\",\"hd_PortOfLoadingID_" + (iRow) + "\", \"txtST_PortOfLoading_" + iRow + "\")";
                    sHTML += "<img style='cursor: pointer' alt='Select Port Of Loading' onclick='" + sVal + "' src='" + jRootPath + "/sysImages/file.gif' />&nbsp;";
                }
                break;

            case 18:             // BL No.
                sHTML = "<input type='text' name='txtST_BLNo_" + iRow + "' id='txtST_BLNo_" + iRow + "' value='" + sBL + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;
                
            case 19:             // AWB No.
                sHTML = "<input type='text' name='txtST_AWBNo_" + iRow + "' id='txtST_AWBNo_" + iRow + "' value='" + sAWBNo + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;
                
            case 20:             // Vessel Name
                sHTML = "<input type='text' name='txtST_Vessel_" + iRow + "' id='txtST_Vessel_" + iRow + "' value='" + sVesselName + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;
                
            case 21:             // Actual ETD
                sHTML = "<table><tr><td><input type='checkbox' title='Is Actual ETD' id='chkST_ActualETD_" + iRow + "' name='chkST_ActualETD_" + iRow + "' "+ (bIsActualETD?'checked':'') +" value='1'/></td>";
                sHTML += "<td>" + JSGetC1DateTextHTML("txtST_ActualETD_" + iRow, "hdST_ActualETD_" + iRow, dETD, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "") + "</td></tr></table>";
                break;

            case 22:             // Actual ETA
                sHTML = "<table><tr><td><input type='checkbox' title='Is Actual ETA' id='chkST_ActualETA_" + iRow + "' name='chkST_ActualETA_" + iRow + "' "+ (bIsActualETA?'checked':'') +" value='1'/></td>";
                sHTML += "<td>" + JSGetC1DateTextHTML("txtST_ActualETA_" + iRow, "hdST_ActualETA_" + iRow, dETA, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "") + "</td></tr></table>";
                break;

            case 23:             // Invoice To Billing A/C
                sHTML = JSGetC1DateTextHTML("txtST_InvToBilling_" + iRow, "hdST_InvToBilling_" + iRow, sInvToBilling, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 24:             // Documents Sent to Customer
                sHTML = JSGetC1DateTextHTML("txtST_CusDocs_" + iRow, "hdST_CusDocs_" + iRow, sCustomerDocs, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 25:             // Vendor Payment Received Date                
                sHTML = JSGetC1DateTextHTML("txtST_PaymentRecDt_" + iRow, "hdST_PaymentRecDt_" + iRow, dPaymentRecDt, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 26:             // Document Courier No.
                sHTML = "<input type='text' name='txtST_DocsCourierNo_" + iRow + "' id='txtST_DocsCourierNo_" + iRow + "' value='" + sDocsCourierNo + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;

            case 27:             // Courier Company Name
                sHTML = "<input type='text' name='txtST_CourierCompany_" + iRow + "' id='txtST_CourierCompany_" + iRow + "' value='" + sCourierCompany + "' "
                + " class='InputNoBorder1 questext2' style='text-align:left; height:20px;" + "; background-Color: transparent;' />";
                break;

            case 28:             // Stage
                sHTML = jsBuildComboString("cboST_Stage_" + iRow + "", ShipmentTracking_StageCombo, sStageID, 1, "120px", true, "");
                break;

            default:
                continue;
                break;               
                
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        if (i == 8) { 
            objCell.style.padding = '2px';
        }

        iWidth = ((i == 3 || i == 4) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = ((i == 0) ? "center" : ((i == 6 || i == 8) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, (i == 15)?"top":"middle", iWidth);
        jsTableSetCellBorder(objCell, 1, ((i == ShipmentTracking_Cols) ? 1 : 0), 0, 1);

    }   // for
    SearchInvoice(iRow, '#txtST_InvoiceNo_' + iRow, '#hd_InvoiceID_' + iRow, '#hd_CustomerID_' + iRow, '#hd_VendorID_' + iRow, '#txtST_POList_' + iRow, '#txtST_InvoiceAmt_' + iRow, '#txtST_DocRDt_' + iRow, '#txtST_ExFactoryDt_' + iRow, '#txtST_PortOfLoading_' + iRow);
    //BindInvoiceSearch('#txtST_InvoiceNo_' + iRow, '#hd_InvoiceID_' + iRow, 'hd_CustomerID_' + iRow,'hd_VendorID_' + iRow);   
    //objRow.setAttribute("onclick", "ShipmentTracking_SetIndex(" + iRow + ");"); 	//-- assign listindex --//

//    SetValueByID("hdDuplicateShipmentTracking", '', GetValueByID("hdDuplicateShipmentTracking") + sShipmentTrackingID + "__");
//    SetComboValue(iRow);
}

// ============= Save Data ========================================================================
function ShipmentTracking_Save() {
    var i, str = '', strFldSep = "~";

    for (i = ShipmentTracking_Heading_Rows; i < ShipmentTracking_Records - 1 ; i++) {
        str += (IsBlank(str) ? "" : "|")
		    + GetValueByID('hd_ID_' + i)
            + strFldSep + GetValueByID('txtSrNo_' + i)
		    + strFldSep + GetValueByID('hd_CustomerID_' + i)
		    + strFldSep + GetValueByID('hd_VendorID_' + i)
            + strFldSep + GetValueByID('hd_InvoiceID_' + i)
            + strFldSep + GetValueByID('txtST_InvoiceNo_' + i)
            + strFldSep + GetValueByID('spPOs' + i, 'html').split('<br>').join(',')
            + strFldSep + GetValueByID('txtST_InvoiceAmt_' + i)

            + strFldSep + GetValueByID('txtST_DocRDt_' + i)
            + strFldSep + GetValueByID('txtST_ExFactoryDt_' + i)
            + strFldSep + GetValueByID('txtST_CargoRecDt_' + i)
            + strFldSep + GetValueByID('txtST_StuffingDt_' + i)

            + strFldSep + GetValueByID('hd_PortOfLoadingID_' + i)

            + strFldSep + GetValueByID('chkST_ActualETD_' + i, 'nchk')
            + strFldSep + GetValueByID('txtST_ActualETD_' + i)
            + strFldSep + GetValueByID('chkST_ActualETA_' + i, 'nchk')
            + strFldSep + GetValueByID('txtST_ActualETA_' + i)

            + strFldSep + GetValueByID('txtST_BLNo_' + i)
            + strFldSep + GetValueByID('txtST_InvToBilling_' + i)
            + strFldSep + GetValueByID('txtST_CusDocs_' + i)
            + strFldSep + GetValueByID('txtST_PaymentRecDt_' + i)
            + strFldSep + GetValueByID('txtST_DocsCourierNo_' + i)
            + strFldSep + GetValueByID('txtST_CourierCompany_' + i)

            + strFldSep + GetValueByID('cboST_Stage_' + i, 'vcbo')

            + strFldSep + GetValueByID('chkST_Select_' + i, 'nchk')

            + strFldSep + Save_PackingRow(i)

            + strFldSep + GetValueByID('txtST_AWBNo_' + i)
            + strFldSep + GetValueByID('txtST_Vessel_' + i)
            + strFldSep + GetValueByID('txtST_Remarks_' + i)
            + strFldSep + GetValueByID('txtST_PlanningNo_' + i)
            + strFldSep + GetValueByID('txtST_Sample_' + i);
    }
    SetValueByID('hdSaveString', '', str);
    return true;
}
function AddSelectedShipmentTracking() {
    var sShipmentTracking, sShipmentTrackingID, aVal;
    aVal = GetValueByID('hdShipmentTrackingID').split('|');
    sShipmentTrackingID = allTrim(aVal[0]);
    sShipmentTracking = GetValueByID('txtShipmentTracking');
    ShipmentTracking_addItem(sShipmentTrackingID, sShipmentTracking, "", "", "", "", "","", "", "0", "","","","","","",false,"","",false,"","","","","","","",false,"","","",0,"","","");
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

function OpenHelp(helpID, hdVendorID, txtVendorName, btn, IsMultiple, MoreCriteria) {
    if (btn == undefined || btn == null)
        btn = '';
    if (IsMultiple == undefined)
        IsMultiple = false;
    window.open("../helps/HelpForm.aspx?HelpNo=" + helpID + "&IdField=" + hdVendorID + "&TextField=" + txtVendorName + "&TextAlso=T&ButtonOnSelction=" + btn + (IsMultiple ? '&SelectionType=6' : '') + "&MoreCriteria=" + MoreCriteria, "_blank", "toolbars=no, scrollbars, status=no, width=450, height=360");
}

function OpenInvoice(InvoiceID) {
    //InvoiceID = GetValueByID(InvoiceID);
    if (InvoiceID == '') return;
    jsCallMasterForm('INVE', InvoiceID);
}
function OnInvoiceChange(iRow) {
    if (GetValueByID('txtST_InvoiceNo_' + iRow) != GetValueByID('hd_InvoiceNo_' + iRow))
        SetValueByID('hd_InvoiceID_' + iRow, '', '');
    SetAttributeByID('txtST_InvoiceNo_' + iRow, '', 'color', (IsBlank(GetValueByID('hd_InvoiceID_' + iRow)) ? 'red' : 'black'));
    SetAttributeByID('txtST_InvoiceAmt_' + iRow, '', 'color', (IsBlank(GetValueByID('hd_InvoiceID_' + iRow)) ? 'red' : 'black'));   

    BindPO(iRow);
}

function OnCustomerHelpSelected(iRow) {
    debugger;
    ResetRow(iRow);
    AddRow();
}

function AddRow() {
    if (GetValueByID('hd_CustomerID_' + (ShipmentTracking_Records - 1)) != '' || GetValueByID('hd_VendorID_' + (ShipmentTracking_Records - 1)) != '') {
        ShipmentTracking_addItem('','','','','','','','','',0,'','','','','','','','','','','','','','','','','',false,'','','',0,'','','');
        AddPackingRow(ShipmentTracking_Records - 1);
    }
}

function ResetRow(iRow) {
    SetValueByID('hd_InvoiceID_' + iRow, '', '');
    SetValueByID('hd_InvoiceNo_' + iRow, '', '');
    SetValueByID('txtST_InvoiceNo_' + iRow, '', '');
    SetValueByID('txtST_POList_' + iRow, '', '');
    SetValueByID('spPOs' + iRow, '', '');
    SetAttributeByID('ancAddPO_' + iRow, '', 'display', '');
    SetValueByID('txtST_InvoiceAmt_' + iRow, '', '0');
    SetValueByID('txtST_DocRDt_' + iRow, '', '');
    SetValueByID('txtST_InspDt_' + iRow, '', '');
    SetValueByID('txtST_ExFactoryDt_' + iRow, '', '');
    SetValueByID('txtST_CargoRecDt_' + iRow, '', '');
    SetValueByID('txtST_StuffingDt_' + iRow, '', '');

    SetValueByID('txtST_ActualETD_' + iRow, '', '');
    SetValueByID('txtST_ActualETA_' + iRow, '', '');

    SetValueByID('chkST_ActualETD_' + iRow, 'chk', false);
    SetValueByID('chkST_ActualETA_' + iRow, 'chk', false);

    SetValueByID('txtST_PortOfLoading_' + iRow, '', '');
    SetValueByID('txtST_BLNo_' + iRow, '', '');
    SetValueByID('txtST_InvToBilling_' + iRow, '', '');
    SetValueByID('txtST_CusDocs_' + iRow, '', '');
    SetValueByID('txtST_PaymentRecDt_' + iRow, '', '');
    SetValueByID('txtST_DocsCourierNo_' + iRow, '', '');
    SetValueByID('txtST_CourierCompany_' + iRow, '', '');
    SetValueByID('cboST_Stage_' + iRow, 'cboidx', 0);
}

function ST_Process() {
    var count = 0;
    for (i = ShipmentTracking_Heading_Rows; i < ShipmentTracking_Records - 1; i++) {
        if (GetValueByID('chkST_Select_' + i, 'chk')) {
            count++;
            SetValueByID('sp_Msg_' + i, 'html', "&nbsp;<img src='../sysImages/loading.gif'/>&nbsp;");
            PageMethods.Process(GetValueByID('hd_ID_' + i, ''), i, ST_OnSuccess, ST_OnError);
        }
    }
    if (count == 0) {
        alert('Please select atleast one invoice');
    }
}

function ST_OnSuccess(result) {
    var arr = result.split('|');
    
    if (!IsBlank(arr[1])) {
        SetValueByID('sp_Msg_' + arr[0], 'html', "&nbsp;<img src='../sysImages/inactive.gif' title='" + arr[1] + "'/>&nbsp;");
    }
    else {
        SetValueByID('sp_Msg_' + arr[0], 'html', "&nbsp;<img src='../sysImages/accept.gif' title='Successfully Processed.'/>&nbsp;");
    }    
}

function ST_OnError(result)
{ }

function ST_Close() {
    var count = 0;
    for (i = ShipmentTracking_Heading_Rows; i < ShipmentTracking_Records - 1; i++) {
        if (GetValueByID('chkST_Select_' + i, 'chk')) {
            count++;
            SetValueByID('sp_Msg_' + i, 'html', "&nbsp;<img src='../sysImages/loading.gif'/>&nbsp;");
            PageMethods.Close(GetValueByID('hd_ID_' + i, ''), i, ST_OnSuccess, ST_OnError);
        }
    }
    if (count == 0) {
        alert('Please select atleast one invoice');
    }
}

function sendMail() {
    var count = 0, strVal = "";
    for (i = ShipmentTracking_Heading_Rows; i < ShipmentTracking_Records - 1; i++) {
        if (GetValueByID('chkST_Select_' + i, 'chk')) {
            count++;
            strVal += (!IsBlank(strVal) ? ",":"") + "'" + GetValueByID('hd_ID_' + i) + "'";            
        }
    }    

    if (count == 0) {
        alert('Please select atleast one invoice');
        return;
    }

    SetValueByID('hdSaveString', '', strVal);
    SetAttributeByID('btnSendMail', '', 'click');
}

function OnPOSelect(iRow) {    
    var sVal = GetValueByID('txtST_POList_' + iRow);
    var sVal2 = GetValueByID('hd_PO_' + iRow);
    var POListDs = GetValueByID('spPOs' + iRow, 'html');
    var POListIDs = GetValueByID('hd_POList_' + iRow);

    if (POListDs.includes(sVal)) return;

    POListDs += (POListDs != '' ? '<br>' : '') + sVal;
    SetValueByID('spPOs' + iRow, 'html', POListDs);

    POListIDs += (POListIDs != '' ? ',' : '') + sVal2;
    SetValueByID('hd_POList_' + iRow, '', POListIDs);
}

function BindPO(iRow) {
    var sVal = GetValueByID('txtST_POList_' + iRow);
    SetValueByID('spPOs' + iRow, 'html', sVal.split(',').join('<br>'));
}

function getPOWhere(iRow) {
    var ven =  '^' + GetValueByID('hd_VendorID_' + iRow).trim() + '^';
    var cust = '^' + GetValueByID('hd_CustomerID_' + iRow).trim() + '^';

    if(ven.length < 5)
        ven = 'VendorID';
    if(cust.length < 5)
        cust = 'CustomerID';

    var where = " And CustomerID =" + cust + " And VendorID=" + ven;
    return where;
}

function OpenPOHelp(iRow) {
    OpenHelp('1069', 'hd_PO_' + iRow, 'txtST_POList_' + iRow, 'btnAddPO' + iRow, true, getPOWhere(iRow));
}

// ************ Invoice Packing *************************************
function AddInvoicePackingRow(iParentRow, sID, sShipmentTrackingID, sInvoicePackID, dCBM, iCartonCount, sContainerType, sContainer) {
    var tbl = GetObjectByID('tblInvPacking_' + iParentRow);
    var iRow = tbl.rows.length;
    var objRow = tbl.insertRow(iRow);
   
    var sHTML = '';

    for (var i = 0; i < 4; i++) {
        var objCell = objRow.insertCell(i);
        switch (i) {
            
            case 0:
                sHTML = "<input type='text' class='InputNoBorder1 questext2' id='txtCBM_" + iParentRow + "_" + iRow + "' name='txtCBM_" + iParentRow + "_" + iRow + "' style='width:40px;text-align:right;' value='" + dCBM + "' />";
                sHTML += "<input type='hidden' id='hdSTP_ID_" + iParentRow + "_" + iRow + "' name='hdPackingID_" + iParentRow + "_" + iRow + "' value='" + sID + "' />";
                sHTML += "<input type='hidden' id='hdST_ID_" + iParentRow + "_" + iRow + "' name='hdSTID_" + iParentRow + "_" + iRow + "' value='" + sShipmentTrackingID + "' />";
                sHTML += "<input type='hidden' id='hdInvoicePackID_" + iParentRow + "_" + iRow + "' name='hdInvoicePackID_" + iParentRow + "_" + iRow + "' value='" + sInvoicePackID + "' />";
                break;

            case 1:
                sHTML = "<input type='text' class='InputNoBorder1 questext2' id='txtCartonCount_" + iParentRow + "_" + iRow + "' name='txtCartonCount_" + iParentRow + "_" + iRow + "' style='width:40px;text-align:right;' value='" + iCartonCount + "' />";                
                break;

            case 2:
                //sHTML = "<input type='text' class='InputNoBorder1 questext2' id='txtContainerType_" + iParentRow + "_" + iRow + "' name='txtContainerType_" + iParentRow + "_" + iRow + "' value='" + sContainerType + "' />";
                sHTML = jsBuildComboString("cboST_ContainerType_" + iParentRow + "_"  + iRow, ShipmentTracking_ContainerCombo, sContainerType, 1, "120px", true, "");
                break;

            case 3:
                sHTML = "<input type='text' class='InputNoBorder1 questext2' id='txtContainer_" + iParentRow + "_" + iRow + "' name='txtContainer_" + iParentRow + "_" + iRow + "' value='" + sContainer + "' />";
                break;
        }        
       
        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        if (i == 3)
            objCell.colSpan = 2;

        iWidth = ((i == 2 || i == 3) ? "20%" : ((i == 1) ? "1%" : "10%"));
        sAlign = (i > 1 ? "left" : "right");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, (i == 11 ? "top" : "middle"), iWidth);
        jsTableSetCellBorder(objCell, (i==0 ? 0 :1), ((i == ShipmentTracking_Cols) ? 0 : 0), 1, 1);       
    }
}

function Save_PackingRow(iParentRow) {
    var tbl = GetObjectByID('tblInvPacking_' + iParentRow);
    var i, str = '', strFldSep = "!";

    for (var i = 1; i < tbl.rows.length; i++) {
        str += (IsBlank(str) ? "" : "^")
		    + GetValueByID('hdSTP_ID_' + iParentRow + '_' + i)
            + strFldSep + GetValueByID('hdInvoicePackID_' + iParentRow + '_' + i)
		    + strFldSep + GetValueByID('txtCBM_' + iParentRow + '_' + i)
            + strFldSep + GetValueByID('txtCartonCount_' + iParentRow + '_' + i)
            + strFldSep + GetValueByID('cboST_ContainerType_' + iParentRow + '_' + i, 'vcbo')
            + strFldSep + GetValueByID('txtContainer_' + iParentRow + '_' + i);
    }
    return str;
}

function AddPackingRow(iParentRow) {
    var tbl = GetObjectByID('tblInvPacking_' + iParentRow);
    var lastRow = tbl.rows.length - 1;
    if (lastRow == 0 || getNumeric(GetValueByID('txtCBM_' + iParentRow + '_' + lastRow)) > 0 || getNumeric(GetValueByID('txtCartonCount_' + iParentRow + '_' + lastRow)) > 0
        || GetValueByID('txtContainer_' + iParentRow + '_' + lastRow) != '')
        AddInvoicePackingRow(iParentRow, '', '', '', 0, 0, '', '');
}

function BindInvoicePackList(iParentRow, PackingList) {
    var tbl = GetObjectByID('tblInvPacking_' + iParentRow);
    var lastRow = tbl.rows.length - 1;

    var arr = PackingList.split('^');
    for (var i = 0; i < arr.length; i++) {
        var arrVal = arr[i].split('~');
        SetValueByID('hdInvoicePackID_' + iParentRow + '_' + lastRow, '', arrVal[0]);
        SetValueByID('txtCBM_' + iParentRow + '_' + lastRow, '', (arrVal[1] == undefined ? 0 : arrVal[1]));
        SetValueByID('txtCartonCount_' + iParentRow + '_' + lastRow, '', (arrVal[2] == undefined?0:arrVal[2]));            
    }
}

function ST_SetStatus(msg, iRow) {
    SetValueByID('sp_Msg_' + iRow, 'html', msg);
}
// ******************************************************************