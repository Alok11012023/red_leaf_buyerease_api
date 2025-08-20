// ============= Constants ========================================================================
//------ Constants ------//
var tblPerformaInvoice_PO = null;
var PerformaInvoice_PO_Cols = 0;
var PerformaInvoice_PO_Heading_Rows = 0;
var PerformaInvoice_PO_Records = 0;

var PerformaInvoice_PO_SrNo = 0;

var PerformaInvoice_PO_ListIndex = -1;
var PerformaInvoice_PO_Mode = 0;
var PerformaInvoice_PO_OptionID = '';
var PerformaInvoice_PO_CanDelete = 0;
var PerformaInvoice_PO_TotalPages = 0;
var PerformaInvoice_PO_PIHdrID = '';
var PerformaInvoice_PO_DeptID = '';
var PerformaInvoice_PO_SeasonID = '';

function PerformaInvoice_PO_setVars(iMode, iScreenType, sOptionID, iCanDelete, iStartSr, iTotalPages, sPIHdrID, sItemSKUCaption, sItemBriefDescrCaption, sThemeCaption, sPODeliveryDtCaption, sPOFileNoCaption) {
    var sVal;

    tblPerformaInvoice_PO = GetObjectByID('PerformaInvoice_PO_Table');
    PerformaInvoice_PO_Mode = iMode;
    PerformaInvoice_PO_OptionID = sOptionID;
    PerformaInvoice_PO_CanDelete = iCanDelete;
    PerformaInvoice_PO_TotalPages = iTotalPages;
    PerformaInvoice_PO_PIHdrID = sPIHdrID;
    PerformaInvoice_PO_SrNo = iStartSr;

    PerformaInvoice_PO_Cols = 15 + (!IsBlank(PerformaInvoice_PO_PIHdrID) && PerformaInvoice_PO_CanDelete > 0 ? 1 : 0);
    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|Season~Season|Department~Department|Buyer~Buyer"
        + "|&nbsp;|PO No.|PO Date|" + sItemSKUCaption + "|" + sItemBriefDescrCaption + "~ItemBriefDescr"
        + "|Color~Color|" + sThemeCaption + "~Theme|Qty|Price|" + sPODeliveryDtCaption + ""
        + "|" + sPOFileNoCaption + "~POFileNo";
    if (!IsBlank(PerformaInvoice_PO_PIHdrID) && PerformaInvoice_PO_CanDelete > 0)
        sVal += "|&nbsp;";
    PerformaInvoice_PO_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function PerformaInvoice_PO_SetIndex(iNewIndex) {
    if (iNewIndex == PerformaInvoice_PO_ListIndex) return;
    PerformaInvoice_PO_ListIndex = iNewIndex;
    jsTableSelectRow(tblPerformaInvoice_PO, iNewIndex, PerformaInvoice_PO_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function PerformaInvoice_PO_putHeading(sHeading) {
    if (tblPerformaInvoice_PO == null) return;

    var i, iWidth, objRow, objCell, aCells, arr;

    jsTableClearRows(objRow);
    objRow = tblPerformaInvoice_PO.rows[0];
    if (objRow == undefined) {
        objRow = tblPerformaInvoice_PO.insertRow(PerformaInvoice_PO_Records);
        PerformaInvoice_PO_Records++;
    }
    PerformaInvoice_PO_Heading_Rows++;

    aCells = sHeading.split("|");
    //    PerformaInvoice_PO_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);

        arr = aCells[i].split("~");
        objCell.innerHTML = "<span class='questext2'>" + arr[0] + "</span>";

        if (arr.length > 1 && !IsBlank(arr[1]))
            objCell.setAttribute("id", "tdPerformaInvoice_PO_" + arr[1] + "Column_" + 0);

        iWidth = ((i == 0 || i == aCells.length - 1) ? "1%" : "8%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, (i == 0 ? 1 : 0), (i == 4 ? 0 : 1), 1, 0);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function PerformaInvoice_PO_addItem(sPOID, sPOItemHdrID, sSeasonID, sSeasonDs, sDeptID, sDeptDs, sBuyerID, sBuyerDs,
        sPONo, dtPODt, sItemRef, sItemBriefDescr, iIsColor, sColorDs, sThemeDs, dQty, dPrice, dtDelDate, sFileNumber, sStatusIcon, sStatus) {
    if (tblPerformaInvoice_PO == null) return;

    var i, iRow, iVal, sVal, sHTML, sPOAnchor, sPOItemAnchor, sAlign, iWidth, objRow, objCell, IsPORepeat, bTop;

    sVal = GetValueByID('hdPerformaInvoice_PO_POID_' + (PerformaInvoice_PO_Records - 1));
    IsPORepeat = !IsBlank(sVal) && allTrim(sPOID) == allTrim(sVal);

    iRow = PerformaInvoice_PO_Records;
    objRow = tblPerformaInvoice_PO.insertRow(iRow);
    PerformaInvoice_PO_Records++;

    objRow.setAttribute("id", "trPerformaInvoice_PO_" + iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    sPOAnchor = "javascript:jsCallMasterForm('BPO','" + sPOID + "','301015000')";
    sPOItemAnchor = "javascript:jsCallMasterForm('POI','" + sPOID + "','" + sPOItemHdrID + "','301015000')";

    if (!IsPORepeat == 1) PerformaInvoice_PO_SrNo++;

    for (i = 0; i < PerformaInvoice_PO_Cols; i++) {

        objCell = objRow.insertCell(i);
        sHTML = ""; bTop = true;
        switch (i) {
            case 0: 			// Sr. No.
                if (!IsPORepeat) sHTML += "<span class='questext2'>" + PerformaInvoice_PO_SrNo + ".&nbsp;</span>";
                bTop = !IsPORepeat;
                sHTML += "<input type='hidden' id='hdPerformaInvoice_PO_POID_" + iRow + "' name='hdPerformaInvoice_PO_POID_" + iRow + "' value='" + sPOID + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_POItemHdrID_" + iRow + "' name='hdPerformaInvoice_PO_POItemHdrID_" + iRow + "' value='" + sPOItemHdrID + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_SeasonID_" + iRow + "' name='hdPerformaInvoice_PO_SeasonID_" + iRow + "' value='" + sSeasonID + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_DeptID_" + iRow + "' name='hdPerformaInvoice_PO_DeptID_" + iRow + "' value='" + sDeptID + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_BuyerID_" + iRow + "' name='hdPerformaInvoice_PO_BuyerID_" + iRow + "' value='" + sBuyerID + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_IsColor_" + iRow + "' name='hdPerformaInvoice_PO_IsColor_" + iRow + "' value='" + iIsColor + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_ColorDs_" + iRow + "' name='hdPerformaInvoice_PO_ColorDs_" + iRow + "' value='" + sColorDs + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_ItemBriefDescr_" + iRow + "' name='hdPerformaInvoice_PO_ItemBriefDescr_" + iRow + "' value='" + sItemBriefDescr + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_Theme_" + iRow + "' name='hdPerformaInvoice_PO_Theme_" + iRow + "' value='" + sThemeDs + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_POFileNo_" + iRow + "' name='hdPerformaInvoice_PO_POFileNo_" + iRow + "' value='" + sFileNumber + "'  />"
                    + "<input type='hidden' id='hdPerformaInvoice_PO_IsDeleted_" + iRow + "' name='hdPerformaInvoice_PO_IsDeleted_" + iRow + "' value='" + 0 + "'  />";
                break;

            case 1:             // Season
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOAnchor + " >" + sSeasonDs + "</a>";
                bTop = !IsPORepeat;
                objCell.setAttribute("id", "tdPerformaInvoice_PO_SeasonColumn_" + iRow);
                break;

            case 2:             // Department
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOAnchor + " >" + sDeptDs + "</a>";
                bTop = !IsPORepeat;
                objCell.setAttribute("id", "tdPerformaInvoice_PO_DepartmentColumn_" + iRow);
                break;

            case 3:             // Buyer
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOAnchor + " >" + sBuyerDs + "</a>";
                bTop = !IsPORepeat;
                objCell.setAttribute("id", "tdPerformaInvoice_PO_BuyerColumn_" + iRow);
                break;

            case 4:             // Status Icon
                if (!IsPORepeat) sHTML = "<img  src='" + sStatusIcon + "' title='" + sStatus + "' alt='" + sStatus + "' />";
                bTop = !IsPORepeat;
                break;

            case 5:             // PO No
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOAnchor + " >" + sPONo + "</a>";
                bTop = !IsPORepeat;
                break;

            case 6:             // PO Date
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOAnchor + " >" + dtPODt + "</a>";
                bTop = !IsPORepeat;
                break;

            case 7:             // Item Ref
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + sItemRef + "</a>";
                break;

            case 8:             // Item Brief Descr
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + sItemBriefDescr + "</a>";
                objCell.setAttribute("id", "tdPerformaInvoice_PO_ItemBriefDescrColumn_" + iRow);
                break;

            case 9:             // Color
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + sColorDs + "</a>";
                objCell.setAttribute("id", "tdPerformaInvoice_PO_ColorColumn_" + iRow);
                break;

            case 10:             // Theme
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + sThemeDs + "</a>";
                objCell.setAttribute("id", "tdPerformaInvoice_PO_ThemeColumn_" + iRow);
                break;

            case 11:             // Qty
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + dQty + "</a>";
                break;

            case 12:             // Price
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + dPrice + "</a>";
                break;

            case 13:             // Delivert Date
                sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + dtDelDate + "</a>";
                break;

            case 14:             // FileNumber
                if (!IsPORepeat) sHTML = "<a class='questions' href=" + sPOItemAnchor + " >" + sFileNumber + "</a>";
                bTop = !IsPORepeat;
                objCell.setAttribute("id", "tdPerformaInvoice_PO_POFileNoColumn_" + iRow);
                break;

            case 15:             // Delete Icon
                if (!IsPORepeat) sHTML = "<img style='cursor: pointer;' onclick=PerformaInvoice_PO_RemovePO('" + sPOID + "'," + iRow + ")  src='" + jRootPath + "/sysImages/cross.gif' />";
                bTop = !IsPORepeat;
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch
        if (IsBlank(sHTML)) sHTML = "&nbsp;";

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 4 || i == PerformaInvoice_PO_Cols - 1) ? "1%" : "8%");
        sAlign = ((i == 0 || i == 4 || i == 11 || i == 12) ? "right" : ((i == 5 || i == 6 || i == 13 || i == 15) ? "center" : "left"));
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, (i == 0 ? 1 : 0), (i == 4 ? 0 : 1), (bTop ? 1 : 0), 0);

    }    // for
    objRow.setAttribute("onclick", "PerformaInvoice_PO_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   
    PerformaInvoice_PO_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Show / Hide Columns ----------------------------------------------------------
function PerformaInvoice_PO_ShowColoumns() {
    var i, iCnt, sVal, iVal, sSeasonIDs = '', sDeptIDs = '', sBuyerIDs = '', sColorIDs = '', sItemBriefDescr = '', sTheme = '', sPOFileNo = '';
    for (i = PerformaInvoice_PO_Heading_Rows; i < PerformaInvoice_PO_Records; i++) {
        iVal = getInteger(GetValueByID('hdPerformaInvoice_PO_IsDeleted_' + i));
        if (iVal > 0) continue;

        iCnt++;
        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_SeasonID_' + i));
        if (!IsBlank(sVal) && sSeasonIDs.indexOf(sVal) < 0) sSeasonIDs += (!IsBlank(sSeasonIDs) ? "," : "") + sVal;

        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_DeptID_' + i));
        if (!IsBlank(sVal) && sDeptIDs.indexOf(sVal) < 0) sDeptIDs += (!IsBlank(sDeptIDs) ? "," : "") + sVal;

        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_BuyerID_' + i));
        if (!IsBlank(sVal) && sBuyerIDs.indexOf(sVal) < 0) sBuyerIDs += (!IsBlank(sBuyerIDs) ? "," : "") + sVal;

        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_ItemBriefDescr_' + i));
        if (!IsBlank(sVal) && sItemBriefDescr.indexOf(sVal) < 0) sItemBriefDescr += (!IsBlank(sItemBriefDescr) ? "," : "") + sVal;

        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_Theme_' + i));
        if (!IsBlank(sVal) && sTheme.indexOf(sVal) < 0) sTheme += (!IsBlank(sTheme) ? "," : "") + sVal;

        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_POFileNo_' + i));
        if (!IsBlank(sVal) && sPOFileNo.indexOf(sVal) < 0) sPOFileNo += (!IsBlank(sPOFileNo) ? "," : "") + sVal;

        iVal = getInteger(GetValueByID('hdPerformaInvoice_PO_IsColor_' + i));
        sVal = allTrim(GetValueByID('hdPerformaInvoice_PO_ColorDs_' + i));
        if (iVal > 0 && !IsBlank(sVal) && sColorIDs.indexOf(sVal) < 0) sColorIDs += (!IsBlank(sColorIDs) ? "," : "") + sVal;
    }

    for (i = 0; i < PerformaInvoice_PO_Records; i++) {
        sVal = ((sSeasonIDs.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_SeasonColumn_' + i, 'html', 'display', sVal);

        sVal = ((sDeptIDs.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_DepartmentColumn_' + i, 'html', 'display', sVal);

        sVal = ((sBuyerIDs.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_BuyerColumn_' + i, 'html', 'display', sVal);

        sVal = ((sItemBriefDescr.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_ItemBriefDescrColumn_' + i, 'html', 'display', sVal);

        sVal = ((sTheme.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_ThemeColumn_' + i, 'html', 'display', sVal);

        sVal = ((sPOFileNo.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_POFileNoColumn_' + i, 'html', 'display', sVal);

        sVal = ((sColorIDs.indexOf(',') < 0) ? 'none' : '');
        SetAttributeByID('tdPerformaInvoice_PO_ColorColumn_' + i, 'html', 'display', sVal);
    }

    if (iCnt < 1 && PerformaInvoice_PO_TotalPages < 1) CloseME();
}
// ----------------------------------------------------------------------------------
// ================================================================================================

// ******** Form Header Band Related ************************************************************************************************************************
// --- Refresh Parent -------------------------------------------------------------------
function Form_RefreshParent() {
    SetParentAttributeByID('btnSearchGo', '', 'click', '');
}
// --------------------------------------------------------------------------------------

// --- Open PI Report -------------------------------------------------------------------
function OpenReport() {
    if (IsBlank(PerformaInvoice_PO_PIHdrID)) return;
    jsCallMasterForm('PDF_VIA_CR', '1', PerformaInvoice_PO_OptionID, PerformaInvoice_PO_PIHdrID, 'PI', 'PISheet_Entry');
}
// --------------------------------------------------------------------------------------

// --- Save PI Header - Validations -----------------------------------------------------
function PIHeader_OnSave() {

    if (IsBlank(GetValueByID('txtPINo', ''))) {
        alert('Please enter PI Number!');
        SetAttributeByID('txtPINo', 'txt', 'focus', '');
        return false;
    }

    if (IsBlank(GetValueByID('txtPIReceivedOn', ''))) {
        alert('Please enter PI Received On!');
        SetAttributeByID('txtPIReceivedOn', 'txt', 'focus', '');
        return false;
    }

    return true;
}
// --------------------------------------------------------------------------------------

// --- Show Update, if Content(s) Dirty -------------------------------------------------
function CheckValueChange(sCtrl, sType) {
    var oCtrl, bChange = false;

    if (sType > 10) {
        oCtrl = GetObjectByID('txt' + sCtrl);
        if (oCtrl == null) return;
        ValidatingDateField(oCtrl, 0, 'hd' + sCtrl, 0, 0);
    }

    bChange = (GetValueByID('txt' + sCtrl + '') != GetValueByID('hd' + sCtrl + '2'));
    if (bChange) SetAttributeByID(_gsBtnSubmit, 'btn', 'visibility', '');
}
// --------------------------------------------------------------------------------------
// **********************************************************************************************************************************************************

// ******** Vendor Bank Related *****************************************************************************************************************************
// --- Open Help ------------------------------------------------------------------------
function VendorBank_OpenHelp() {
    var sVal;

    // --- Apply Filter -----------------------------------
    sVal = GetValueByID('hdVendorID');
    if (IsBlank(sVal)) return;
    sVal = "AssoID = '" + sVal + "'";
    // ----------------------------------------------------

    // --- Open Help --------------------------------------
    jsOpenHelp("265", "txtBank", "hdBank", "btnVendorBank", sVal, -1, 1);
    // ----------------------------------------------------
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function VendorBank_HelpSelected() {
    CheckValueChange('Bank', 1);
}
// --------------------------------------------------------------------------------------
// **********************************************************************************************************************************************************

// ******** Add Filter Band Related *************************************************************************************************************************
// --- On Add Click - Show Filter Band --------------------------------------------------
function PerformaInvoice_PO_ShowFilterBand(bShow) {
    SetAttributeByID('tblFilter', '', 'display', (bShow ? '' : 'none'));
    SetAttributeByID('ancPerformaInvoice_PO_Filter', '', 'display', (bShow ? 'none' : ''));
}
// --------------------------------------------------------------------------------------

// --- On Date Type - Show Period -------------------------------------------------------
function PerformaInvoice_PO_SelectDateType() {
    var sValue = '';

    SetComboBoxByID('cboDateType', 'hdDateType');

    sValue = (getInteger(GetValueByID('hdDateType')) > 0 ? '' : 'none');
    SetAttributeByID('divLblFrom', '', 'display', sValue);
    SetAttributeByID('divTxtFrom', '', 'display', sValue);
    SetAttributeByID('divLblTo', '', 'display', sValue);
    SetAttributeByID('divTxtTo', '', 'display', sValue);
}
// --------------------------------------------------------------------------------------

// --- Open Help ------------------------------------------------------------------------
function PerformaInvoice_PO_OpenHelp() {
    var sVal, iVal, sSearchOn = '', sDtField = '';

    // --- Apply Filter -----------------------------------
    sVal = GetValueByID('hdCustomerID');
    if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " POHdr.CustomerID='" + sVal + "'";

    sVal = GetValueByID('hdVendorID');
    if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " POHdr.VendorID = '" + sVal + "'";

    sVal = GetValueByID('hdDepartment');
    if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " POHdr.DeptID = '" + sVal + "'";

    sVal = GetValueByID('hdBuyer');
    if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " POHdr.BuyerID = '" + sVal + "'";

    sVal = GetValueByID('hdSeason');
    if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " POHdr.SeasonID = '" + sVal + "'";
    // ----------------------------------------------------

    // --- Identify Date Type -----------------------------
    iVal = getInteger(GetValueByID('hdDateType'));
    switch (iVal) {
        case 1:     //Buyer PO Date
            sDtField = 'POHdr.BuyerPODt';
            break;
        case 2:     //PO Received
            sDtField = 'POHdr.ReciptDate';
            break;
        case 3:     //Delivery Date 
            sDtField = 'POHdr.DeliveryDt';
            break;
        case 4:     //Confirmed Delivery Date
            sDtField = 'POHdr.ConfirmDelDt';
            break;
        case 5:     //Latest Delivery Date
            sDtField = 'ISNULL(POHdr.ExtendedDt,ISNULL(POHdr.ShipTargetDt,POHdr.ConfirmDelDt))';
            break;
        case 6:     //Shipment Target
            sDtField = 'ISNULL(POHdr.ShipTargetDt,POHdr.ConfirmDelDt)';
            break;
        case 7:     //Ex-Factory Date
            sDtField = 'POHdr.ExFactory';
            break;
        case 8:     //PO ETD
            sDtField = 'ISNULL(POHdr.ETD,ISNULL(POHdr.ExtendedDt,ISNULL(POHdr.ShipTargetDt,POHdr.ConfirmDelDt)))';
            break;
        default:    //ALL
            sDtField = '';
            break;
    }
    // ----------------------------------------------------

    // --- Apply Date Filter ------------------------------
    if (!IsBlank(sDtField)) {
        sVal = GetValueByID('hdFromDate');
        if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " " + sDtField + " >= '" + sVal + "'";

        sVal = GetValueByID('hdToDate');
        if (!IsBlank(sVal)) sSearchOn += (!IsBlank(sSearchOn) ? " AND " : "") + " DateAdd(d, -1, " + sDtField + ") < '" + sVal + "'";
    }
    // ----------------------------------------------------

    // --- Open Help --------------------------------------
    jsOpenHelp("991", "hdPerformaInvoice_PO_AddRowDs", "hdPerformaInvoice_PO_AddRowID", "btnPerformaInvoice_PO_AddRow", sSearchOn, -1, 6);
    // ----------------------------------------------------
}
// --------------------------------------------------------------------------------------
// **********************************************************************************************************************************************************

// ******** Add PO ******************************************************************************************************************************************
// --- Help Selected --------------------------------------------------------------------
function PerformaInvoice_PO_HelpSelected() {
    var i, arr, sPONo, dPODt = '';
    sPORowID = GetValueByID('hdPerformaInvoice_PO_AddRowID'); sPONo = GetValueByID('hdPerformaInvoice_PO_AddRowDs');
    SetValueByID('hdPerformaInvoice_PO_AddRowID', '', ''); SetValueByID('hdPerformaInvoice_PO_AddRowDs', '', '');
    if (IsBlank(PerformaInvoice_PO_PIHdrID) || IsBlank(sPORowID)) return;

    for (i = PerformaInvoice_PO_Heading_Rows; i < PerformaInvoice_PO_Records; i++) {
        if (allTrim(sPORowID) == allTrim(GetValueByID('hdPerformaInvoice_PO_POID_' + i))) {
            PerformaInvoice_PO_SetIndex(i);
            return;
        }
    }

    if (AjaxObj == null) return;
    AjaxObj.UpdatePO_GetPOItemDetails(PerformaInvoice_PO_Records, sPORowID, PerformaInvoice_PO_PIHdrID, GetValueByID('hdPIReceivedOn2'),
        GetValueByID('hdPINo2'), GetValueByID('hdPIDate2'), GetValueByID('hdPIModified2'), GetValueByID('hdPISent2'), GetValueByID('hdBank2'),
        onSuccess_PerformaInvoice_PO_AddPO);        // onError_PerformaInvoice_PO_AddPO
}
// --------------------------------------------------------------------------------------

// --- Help Selected - Web Service Result -----------------------------------------------
function onSuccess_PerformaInvoice_PO_AddPO(rtnVal) {
    if (IsBlank(rtnVal))
    { alert('Could not Add PO'); return; }

    var i, aRows, aCols;
    aRows = rtnVal.split(')ROW(');

    for (i = 0; i < aRows.length; i++) {
        aCols = aRows[i].split(')COL(');
        if (aCols.length < 18 || IsBlank(aCols[0])) continue;
        PerformaInvoice_PO_addItem(aCols[0], aCols[1], aCols[2], aCols[3], aCols[4], aCols[5], aCols[6], aCols[7],
        aCols[8], aCols[9], aCols[10], aCols[11], aCols[12], aCols[13], aCols[14], aCols[15], aCols[16], aCols[17], aCols[18], aCols[19], aCols[20]);
    }
    PerformaInvoice_PO_ShowFilterBand(false);

    PerformaInvoice_PO_ShowColoumns();
    Form_RefreshParent();
}
// --------------------------------------------------------------------------------------
// **********************************************************************************************************************************************************

// ******** Delete PO ***************************************************************************************************************************************
// --- Remove PO from PI ----------------------------------------------------------------
function PerformaInvoice_PO_RemovePO(sPORowID, iRow) {

    if (IsBlank(PerformaInvoice_PO_PIHdrID) || IsBlank(sPORowID) || iRow < 1) return;

    if (AjaxObj == null) return;
    AjaxObj.UpdatePO_GetPOItemDetails(iRow, sPORowID, PerformaInvoice_PO_PIHdrID, '', '', '', '', '', '',
        onSuccess_PerformaInvoice_PO_DeletePO);        // onError_PerformaInvoice_PO_DeletePO
}
// --------------------------------------------------------------------------------------

// --- Remove PO - Web Service Result ---------------------------------------------------
function onSuccess_PerformaInvoice_PO_DeletePO(rtnVal) {
    if (IsBlank(rtnVal))
    { alert('Could not Remove PO'); return; }

    var i, arr, iRow, sPORowID, sVal;
    arr = rtnVal.split('|');
    if (arr.length < 3 || IsBlank(arr[0]) || IsBlank(arr[1]) || getInteger(arr[2]) < 1)
    { alert('Could not Remove PO'); return; }

    // Hide Rows
    sPORowID = allTrim(arr[1]); iRow = getInteger(arr[2]);
    for (i = iRow; i < PerformaInvoice_PO_Records; i++) {
        if (allTrim(sPORowID) != allTrim(GetValueByID('hdPerformaInvoice_PO_POID_' + i))) break;
        SetValueByID('hdPerformaInvoice_PO_IsDeleted_' + i, '', '1');
        SetAttributeByID('trPerformaInvoice_PO_' + i, 'html', 'display', 'none');
    }

    PerformaInvoice_PO_ShowColoumns();
    Form_RefreshParent();
}
// --------------------------------------------------------------------------------------
// **********************************************************************************************************************************************************
