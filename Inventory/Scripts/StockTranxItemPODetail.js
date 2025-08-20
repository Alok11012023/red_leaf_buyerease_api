// ============= Constants ========================================================================
//------ Constants ------//
var tblStockTransactionPO = null;
var StockTransactionPO_ScreenType = null;
var StockTransactionPO_Cols = 0;
var StockTransactionPO_Heading_Rows = 0;
var StockTransactionPO_Records = 0;
var StockTransactionPO_Mode = 0;
var StockTransactionPO_TrxTypeID = null;
var StockTransactionPO_Status = null;
var StockTransactionPO_ShowStock = null;
var StockTransactionPO_AutoPhysical = null;
var StockTransactionPO_AutoAccept = null;
var StockTransactionPO_MaterialType = 0;
var StockTransactionPO_FooterIdx = -1;

var StockTransactionPO_ListIndex = -1;

function StockTransactionPO_setVars(iMode, iScreenType, jAutoPhysical, jAutoAccept, jMaterialType, TrxTypeID) {

    tblStockTransactionPO = GetObjectByID('StockTransactionPO_Table');
    StockTransactionPO_ScreenType = iScreenType;
    StockTransactionPO_Mode = iMode;
    StockTransactionPO_AutoPhysical = jAutoPhysical;
    StockTransactionPO_AutoAccept = jAutoAccept;
    StockTransactionPO_MaterialType = jMaterialType;
    StockTransactionPO_TrxTypeID = TrxTypeID;
    // ------- Put Heading ---------------------------------------------
    StockTransactionPO_ClearRows();
    // -----------------------------------------------------------------
    
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function StockTransactionPO_SetIndex(iNewIndex) {
    if (iNewIndex == StockTransactionPO_ListIndex) return;
    StockTransactionPO_ListIndex = iNewIndex;
    jsTableSelectRow(tblStockTransactionPO, iNewIndex, StockTransactionPO_Heading_Rows);

    StockTransactionPO_FooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    if (StockTransactionPO_FooterIdx > -1) {
        SetAttributeByID("trStockTransactionPO_" + StockTransactionPO_FooterIdx, "tr", "backgroundColor", "#e2e2e2");
        SetAttributeByID("trStockTransactionPO_" + StockTransactionPO_FooterIdx, "tr", "fontWeight", "bold");
    }

}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StockTransactionPO_putHeading(sHeading, sQtyString, jSizeString) {

    if (tblStockTransactionPO == null) return;
    var objRow;
    var objCell;
    var aCells, qCells, szCells, szCellsDs, szCellsAll, bVar;
    var i, j, sVal, arr, jTot = 0, jHdRow, iCell;

    sSizeString = jSizeString;

    StockTransactionPO_ClearRows();
    objRow = tblStockTransactionPO.rows[0];
    if (objRow == undefined) {
        objRow = tblStockTransactionPO.insertRow(StockTransactionPO_Records);
        StockTransactionPO_Records++;
    }

    // ----------- Initialize Vars ----------------------
    aCells = sHeading.split("|");
    qCells = sQtyString.split("|");
    szCellsAll = sSizeString.split("~");
    szCells = szCellsAll[0].split("|")
    if (szCellsAll.length > 1) szCellsDs = szCellsAll[1].split("|")
    miCols = aCells.length + (szCells.length * qCells.length); 		//set number cols = to cols in heading
    if (szCells.length > 1) jTot = 1;
    StockTransactionPO_Heading_Rows = ((szCells.length < 2 || qCells.length < 2) ? 1 : 2);
    // --------------------------------------------------
    iCell = 0;
    // ----------- Row 1 --------------------------------
   
    // Key Columns
    for (i = 0; i < aCells.length; i++) {
        sVal = aCells[i];
        objCell = StockTransactionPO_SetHeadingCellFormat(iCell, objRow, sVal, StockTransactionPO_Heading_Rows, 1);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
        iCell++;
    }

    // Print Qty - If No Size break-up
    if (szCells.length < 2) {
        for (j = 0; j < qCells.length; j++) {
            sVal = qCells[j];
            if (j == 0 && szCellsDs[0] != '') sVal += '<br />(Size:&nbsp;' + szCellsDs[0] + ')';
            objCell = StockTransactionPO_SetHeadingCellFormat(iCell, objRow, sVal, 1, 1);
            jsTableSetCellBorder(objCell, ((j == 0 && i == 0) ? 1 : 0), 1, 1, 1);
            iCell++;
        }
        return;
    }

    // Size Columns - with Qty as colspan
    for (i = 0; i < szCells.length + jTot; i++) {
        sVal = '';
        if (i == szCells.length) sVal = 'Total';
        else if (i < szCellsDs.length) sVal = szCellsDs[i];
        if (sVal == '') sVal = 'Quantity';
        objCell = StockTransactionPO_SetHeadingCellFormat(iCell, objRow, sVal, 1, qCells.length);
        jsTableSetCellBorder(objCell, 0, 1, 1, 1);
        iCell++;
    }
    // if Single Qty, Row 2 is not required
    if (qCells.length < 2) return;

    // ----------- Row 2 --------------------------------
    objRow = objRow = tblStockTransactionPO.rows[1];
    if (objRow == undefined) {
        objRow = tblStockTransactionPO.insertRow(StockTransactionPO_Records);
        StockTransactionPO_Records++;
    }
    iCell = 0;

    for (i = 0; i < szCells.length + jTot; i++) {
        for (j = 0; j < qCells.length; j++) {
            objCell = StockTransactionPO_SetHeadingCellFormat(iCell, objRow, qCells[j], 1, 1);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
        }
    }
}

function StockTransactionPO_addItem(sText, sRowID) {
    var objRow;
    var objCell;
    var sHTML, sEditable, sHide, sCssClass, sVal,sTrnxType,sGSM=0,sGSMV='',sGSMColor='';
    var aCells, szCells, arr, jSzID;
    var i = 0, kCnt = 4, qCnt = 3, jTot = 0, iCell;
    var jRowTot0 = 0, jRowTot1 = 0, jRowTot2 = 0, jRowTot3 = 0, jRowTot4 = 0;
    var jQty0 = 0, jQty1 = 0, jQty2 = 0, jQty3 = 0, jQty4 = 0;

    aCells = sText.split("|"); 	//-- split multiple columns --//

   
        szCells = sSizeString.split("~")[0].split("|");
        if (szCells.length > 1)
            jTot = 1;
       
    if (!StockTransactionPO_AutoPhysical) qCnt++;       // Physical Qty
    if (!StockTransactionPO_AutoAccept) qCnt++;         // Accepted & Rejected Qty

    miCols = kCnt + ((szCells.length + jTot) * qCnt);

    iRow = StockTransactionPO_Records;

    objRow = tblStockTransactionPO.insertRow(iRow);
    StockTransactionPO_Records++;

    objRow.setAttribute("id", "trStockTransactionPO_" + iRow);  	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (aCells.length > 8) {
        sGSM = getNumeric(aCells[8]);sGSMV = aCells[8];
    }

    iCell = 0;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + ((iRow - StockTransactionPO_Heading_Rows) - ((StockTransactionPO_FooterIdx > -1) ? 1 : 0));

    sHide = (sRowID == '##ITEM##' || sRowID == '##FRESH##');

    // -- Sr No. -----------------------------
    sVal = ((sRowID == '##ITEM##' || sRowID == '##FRESH##') ? '&nbsp;' : ((iRow - StockTransactionPO_Heading_Rows) - ((StockTransactionPO_FooterIdx > -1) ? 1 : 0)) + '.');
    sHTML = "<span id='spnSrNo_" + iRow + "' name='spnSrNo_" + iRow + "' class='questext2'>" + sVal + "&nbsp;</span>"
    objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "right", "1%", sRowID);
    jsTableSetCellBorder(objCell, 1, 1, 0, 1);
    iCell++;

    // -- PO Item Details -----------------------------
    sHTML = "<a id='ancVendorPONo_" + iRow + "' name='ancVendorPONo_" + iRow + "' class='questions'" +
            +" href=javascript:jsCallMasterForm('BPO','" + aCells[1] + "','302015000') style='"+ (sHide ? "visibility:hidden;" : "") +"'>" + aCells[4] + "</a>";

    sHTML += "<input type='hidden' name='hdrowid_" + iRow + "' id='hdrowid_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='txtszvendorpoid_" + iRow + "' id='txtszvendorpoid_" + iRow + "' value='" + aCells[1] + "' />"
                    + "<input type='hidden' name='txtszvendorpoitemhdrid_" + iRow + "' id='txtszvendorpoitemhdrid_" + iRow + "' value='" + aCells[2] + "' />"
                    + "<input type='hidden' name='txtszvendorpoitemdtlid_" + iRow + "' id='txtszvendorpoitemdtlid_" + iRow + "' value='" + aCells[3] + "' />"
                    + "<input type='hidden' name='txtszvendorpono_" + iRow + "' id='txtszvendorpono_" + iRow + "' value='" + aCells[4] + "' />"
                    + "<input type='hidden' name='txtszvendorpodt_" + iRow + "' id='txtszvendorpodt_" + iRow + "' value='" + aCells[5] + "' />"
                    + "<input type='hidden' name='txtszvendorgsm_" + iRow + "' id='txtszvendorgsm_" + iRow + "' value='" + sGSM + "' />"
                    + "<input type='hidden' name='txtszvendorpodeliverydt_" + iRow + "' id='txtszvendorpodeliverydt_" + iRow + "' value='" + aCells[6] + "' />";
    objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "left", "2%", sRowID);
    jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    iCell++;

    sHTML = "<a id='ancVendorPODt_" + iRow + "' name='ancVendorPODt_" + iRow + "' class='questions'" +
            +" href=javascript:jsCallMasterForm('BPO','" + aCells[1] + "','302015000') style='" + (sHide ? "visibility:hidden;" : "") + "'>" + aCells[5] + "</a>";

    objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "left", "2%", sRowID);
    jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    iCell++;

    if (StockTransactionPO_TrxTypeID == '14' || StockTransactionPO_TrxTypeID == '24') {
        // ----- MRP Value -----
        sHTML = "<a id='ancVendorPOMRP_" + iRow + "' name='ancVendorPOMRP_" + iRow + "' class='questions'" +
            +" href=javascript:jsCallMasterForm('BPO','" + aCells[1] + "','302015000') style='" + (sHide ? "visibility:hidden;" : "") + "'>" + aCells[9] + "</a>";

        objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "left", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
        // ----- MRP Value -----
    }


    if (sHide)
        sVal = ((sRowID == '##FRESH##') ? "On-Account:&nbsp;" : "Received:&nbsp;");
    else
        sVal = aCells[6];

    sHTML = "<a id='ancVendorPODeliveryDt_" + iRow + "' name='ancVendorPODeliveryDt_" + iRow + "' class='" + ((sHide) ? "questext" : "questions") + "' "
            + ((sHide) ? "" : "href=javascript:jsCallMasterForm('POI','" + aCells[1] + "','" + aCells[2] + "','302015000') ") + ">" + sVal + "</a>";

    objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "left", "2%", sRowID);
    jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    iCell++;
    // ------------------------------------------------

    //If GSM IS Applicable---19May2015
    if (getInteger(GetValueByID('hdIsGSM', '')) > 0) {
        sGSMColor = '';
        if (getNumeric(GetValueByID('hdGSM')) == getNumeric(sGSM)) { sGSMColor = 'color:red' }
        sHTML = "<a id='ancVendorGSM_" + iRow + "' name='ancVendorGSM_" + iRow + "' class='' style='" + sGSMColor + "' >" + sGSMV + "</a>";
        objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "left", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }
    //If GSM IS Applicable---19May2015

    // Size * Qty Columns
    for (i = 0; i < szCells.length + jTot; i++) {
        jSzID = '';
        if (i == szCells.length) jSzID = 'Total';
        else jSzID = szCells[i];

        sVal = ((aCells.length > i + 7) ? aCells[i + 7] : '');
        arr = sVal.split('~');
        if (i < szCells.length) {
            jQty0 = ((arr.length > 2) ? getNumeric(arr[2]) : 0);
            jQty1 = ((arr.length > 3) ? getNumeric(arr[3]) : 0);
            jQty2 = ((arr.length > 4) ? getNumeric(arr[4]) : 0);
            jQty3 = ((arr.length > 5) ? getNumeric(arr[5]) : 0);
            jQty4 = ((arr.length > 6) ? getNumeric(arr[6]) : 0);
          
            jRowTot0 += jQty0;
            jRowTot1 += jQty1;
            jRowTot2 += jQty2;
            jRowTot3 += jQty3;
            jRowTot4 += jQty4;
        }
        else {
            jQty0 = 0;// jRowTot0;
            jQty1 = jRowTot1;
            jQty2 = jRowTot2;
            jQty3 = jRowTot3;
            jQty4 = jRowTot4;
        }

        // -- Order Qry ------------------------------
        sCssClass = "InputNoBorder questext " + (i < szCells.length && sRowID != '##ITEM##' && sRowID != '##FRESH##' ? "" : "Bold");
        sHTML = "<input type=text name='txtszorderqty" + jSzID + "_" + iRow + "' id='txtszorderqty" + jSzID + "_" + iRow + "' value='" + (jQty0 > 0 ? jQty0 : '') + "' readOnly class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
        objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;

        // -- Received-T-D ---------------------------
        sCssClass = "InputNoBorder questext " + (i < szCells.length && sRowID !== '##ITEM##' && sRowID != '##FRESH##' ? "" : "Bold");
        sHTML = "<input type=text name='txtszrecdqty" + jSzID + "_" + iRow + "' id='txtszrecdqty" + jSzID + "_" + iRow + "' value='" + (jQty1 > 0 ? jQty1 : '') + "' readOnly class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
        objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;

        // -- Qty ------------------------------------
        
        sEditable = StockTransactionPO_Mode > 0 && sRowID != '##ITEM##' && sRowID != '##FRESH##' && i < szCells.length && jQty0 > 0;
        sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##ITEM##' && sRowID != '##FRESH##' ? "" : "Bold");
       
        sHTML = "<input type=text name='txtszqty" + jSzID + "_" + iRow + "' id='txtszqty" + jSzID + "_" + iRow + "' value='" + (jQty2 > 0 ? jQty2 : '') + "' " + (sEditable ? " maxlength=10 onblur=StockTransactionPO_CalcQty(" + iRow + ",this,'txtszqty','" + jSzID + "') " : " readOnly ") + " class='" + sCssClass + "' style='width:70px; Text-Align: right; background-color: transparent' />"
    	                    + "<input type='hidden' name='txtszchallanpodtlid" + jSzID + "_" + iRow + "' id='txtszchallanpodtlid" + jSzID + "_" + iRow + "' value='" + ((arr[0] != '') ? arr[0] : sRowID + jSzID) + "' />"
         + " <input type='hidden' id='hdApprv_" + iRow + "' name='hdApprv_" + iRow + "' value='" + arr[7] + "' />";
        objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
        sTrnxType = GetValueByID('TrnxType');
        // -- Physical -------------------------------
        //Added by Vinay Rai
        var str = "__23__24__";
        var n = str.indexOf(sTrnxType);
        if (n<=0) { 
        if (!StockTransactionPO_AutoPhysical) {
            sEditable = StockTransactionPO_Mode > 0 && sRowID != '##ITEM##' && sRowID != '##FRESH##' && i < szCells.length && jQty0 > 0;
            sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##ITEM##' && sRowID != '##FRESH##' ? "" : "Bold");
            sHTML = "<input type=text name='txtszphysicalqty" + jSzID + "_" + iRow + "' id='txtszphysicalqty" + jSzID + "_" + iRow + "' value='" + (jQty3 > 0 ? jQty3 : '') + "' " + (sEditable ? " maxlength=10 onblur=StockTransactionPO_CalcQty(" + iRow + ",this,'txtszphysicalqty','" + jSzID + "') " : " readOnly ") + " class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
            objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
        }

        // -- Accepted Qty ---------------------------
        if (!StockTransactionPO_AutoAccept) {
            sEditable = StockTransactionPO_Mode > 0 && sRowID != '##ITEM##' && sRowID != '##FRESH##' && i < szCells.length && jQty0 > 0;
            sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##ITEM##' && sRowID != '##FRESH##' ? "" : "Bold");
            sHTML = "<input type=text name='txtszacceptedqty" + jSzID + "_" + iRow + "' id='txtszacceptedqty" + jSzID + "_" + iRow + "' value='" + (jQty4 > 0 ? jQty4 : '') + "' " + (sEditable ? " maxlength=10 onblur=StockTransactionPO_CalcQty(" + iRow + ",this,'txtszacceptedqty','" + jSzID + "') " : " readOnly ") + " class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
            objCell = StockTransactionPO_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
        }
    }
    }
    iRow = iRow - ((StockTransactionPO_FooterIdx > -1) ? 1 : 0);

    if (sHide) {
        SetAttributeByID("trStockTransactionPO_" + iRow, "tr", "backgroundColor", TABLE_HEADING_COLOR);
        SetAttributeByID("trStockTransactionPO_" + iRow, "tr", "fontWeight", "bold");
    }
    else { objRow.setAttribute("onclick", "StockTransactionPO_SetIndex(" + (iRow) + ");"); }
    StockTransactionPO_SetIndex(iRow);
}

function StockTransactionPO_SetHeadingCellFormat(iCell, sRow, sHTML, sRowSpan, sColSpan) {
    var sCell;
    sCell = sRow.insertCell(iCell);
    sCell.rowSpan = sRowSpan;
    sCell.colSpan = sColSpan;
    sCell.innerHTML = sHTML;
    sCell.style.backgroundColor = TABLE_HEADING_COLOR; //msHeadingColor;
    sCell.style.fontWeight = "bold";
    sCell.style.fontSize = "xx-small";
    sCell.style.color = TABLE_HEADING_FORECOLOR;
    sCell.align = "center";
    return sCell;
}

function StockTransactionPO_SetCellValue(iCell, objR, iHTML, iAlign, iWidth, sRowID, jTop) {
    objCell = objR.insertCell(iCell);

    objCell.innerHTML = iHTML;
    objCell.align = iAlign;
    objCell.width = iWidth;
    if (sRowID == '##ITEM##' || sRowID == '##FRESH##') {
        objCell.style.backgroundColor = TABLE_HEADING_COLOR; //msHeadingColor;
        objCell.style.fontWeight = "bold";
        objCell.style.color = TABLE_HEADING_FORECOLOR;
    }
    else {
        objCell.style.backgroundColor = TABLE_UNSELECTED_COLOR; //msHeadingColor;
        objCell.style.color = TABLE_UNSELECTED_FORECOLOR; //msUnselectedForColor;
//       objCell.attachEvent("onclick", cellClick); 	//-- attach event to cell --//
//        objCell.attachEvent("ondblclick", rowSelect); //-- attach event to cell --//
    }
    objCell.style.fontSize = "11px";
    if (!jTop) objCell.style.borderTop = 'none';
    return objCell;
}

function StockTransactionPO_GetFooterListIndex() {
    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {
        if (GetValueByID('hdrowid_' + i) == '##FRESH##') { return i; }
    }
    return -1;
}
// ================================================================================================

//====== Vendor PO Grid ===========================================================================
function StockTransactionPO_VendorPOSelected() {
    if (IsBlank(GetValueByID('hdVendorPODs2'))) return;

    var i, str, jRefVendorPODtlID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorPODtlID = GetValueByID('hdVendorPOID2');
    SetValueByID('hdVendorPODs2', '', '');
    SetValueByID('hdVendorPOID2', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added ------------------------
    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {
        str = GetValueByID('hdrowid_' + i);
        if (str == '##ITEM##' || str == '##FRESH##') continue;

        if (allTrim(GetValueByID('txtszvendorpoitemdtlid_' + i)) == allTrim(jRefVendorPODtlID)) {
            alert("The vendor purchase order is already added in this challan.")
            StockTransactionPO_SetIndex(i);
            return false;
        }
    }         // for Row Loop
    
    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;
    jItemString = AjaxObj.GetVendorPODetailsForReceipt(jRefVendorPODtlID, GetValueByID('hdItemID'), GetValueByID('hdColorID'), GetValueByID('hdSizeString'), StockTransactionPO_Records).value;
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
       StockTransactionPO_addItem(arrRow[i],'');
    }
    // ------------------------------------------------------
    StockTransactionPO_FooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    if (StockTransactionPO_FooterIdx < StockTransactionPO_Records) StockTransactionPO_MoveStockValueFooterToBottom(StockTransactionPO_FooterIdx);
}
// ================================================================================================
//====== Vendor PO Grid ===========================================================================
function StockTransactionJO_VendorJOSelected() {
    if (IsBlank(GetValueByID('hdVendorPODs2'))) return;

    var i, str, jRefVendorPODtlID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorPODtlID = GetValueByID('hdVendorPOID2');
    SetValueByID('hdVendorPODs2', '', '');
    SetValueByID('hdVendorPOID2', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added ------------------------
    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {
        str = GetValueByID('hdrowid_' + i);
        if (str == '##ITEM##' || str == '##FRESH##') continue;

        if (allTrim(GetValueByID('txtszvendorpoitemdtlid_' + i)) == allTrim(jRefVendorPODtlID)) {
            alert("The vendor purchase order is already added in this challan.")
            StockTransactionPO_SetIndex(i);
            return false;
        }
    }         // for Row Loop

    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;
    jItemString = AjaxObj.GetJobOrderDetailsForReceipt(jRefVendorPODtlID, GetValueByID('hdItemID'), GetValueByID('hdColorID'), GetValueByID('hdSizeString'), StockTransactionPO_Records, StockTransactionPO_TrxTypeID).value;
    
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
        StockTransactionPO_addItem(arrRow[i], '');
    }
    // ------------------------------------------------------
    StockTransactionPO_FooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    if (StockTransactionPO_FooterIdx < StockTransactionPO_Records) StockTransactionPO_MoveStockValueFooterToBottom(StockTransactionPO_FooterIdx);
}
//====== Vendor PO Grid ===========================================================================

function StockTransactionJO_JobworkerSelected() {
    if (IsBlank(GetValueByID('hdVendorPODs2'))) return;

    var i, str, jRefVendorPODtlID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorPODtlID = GetValueByID('hdVendorPOID2');
    SetValueByID('hdVendorPODs2', '', '');
    SetValueByID('hdVendorPOID2', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added ------------------------
    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {
        str = GetValueByID('hdrowid_' + i);
        if (str == '##ITEM##' || str == '##FRESH##') continue;

        if (allTrim(GetValueByID('txtszvendorpoitemdtlid_' + i)) == allTrim(jRefVendorPODtlID)) {
            alert("The vendor purchase order is already added in this challan.")
            StockTransactionPO_SetIndex(i);
            return false;
        }
    }         // for Row Loop

    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;

    jItemString = AjaxObj.GetJobOrderDetailsFoJobWorker(jRefVendorPODtlID, GetValueByID('hdItemID'), GetValueByID('hdColorID'), GetValueByID('hdSizeString'), StockTransactionPO_Records, StockTransactionPO_TrxTypeID).value;
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
        StockTransactionPO_addItem(arrRow[i], '');
    }
    // ------------------------------------------------------
    StockTransactionPO_FooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    if (StockTransactionPO_FooterIdx < StockTransactionPO_Records) StockTransactionPO_MoveStockValueFooterToBottom(StockTransactionPO_FooterIdx);
}

function StockTransactionJO_VendorJOIssueSelected() {
    if (IsBlank(GetValueByID('hdVendorPODs2'))) return;

    var i, str, jRefVendorPODtlID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorPODtlID = GetValueByID('hdVendorPOID2');
    SetValueByID('hdVendorPODs2', '', '');
    SetValueByID('hdVendorPOID2', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added ------------------------
    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {
        str = GetValueByID('hdrowid_' + i);
        if (str == '##ITEM##' || str == '##FRESH##') continue;

        if (allTrim(GetValueByID('txtszvendorpoitemdtlid_' + i)) == allTrim(jRefVendorPODtlID)) {
            alert("The vendor purchase order is already added in this challan.")
            StockTransactionPO_SetIndex(i);
            return false;
        }
    }         // for Row Loop

    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;
    jItemString = AjaxObj.GetJobOrderDetailsForIssue(jRefVendorPODtlID, GetValueByID('hdItemID'), GetValueByID('hdColorID'), GetValueByID('hdSizeString'), StockTransactionPO_Records).value;
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
        StockTransactionPO_addItem(arrRow[i], '');
    }
    // ------------------------------------------------------
    StockTransactionPO_FooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    if (StockTransactionPO_FooterIdx < StockTransactionPO_Records) StockTransactionPO_MoveStockValueFooterToBottom(StockTransactionPO_FooterIdx);
}
// ================================================================================================

//====== PO Grid Functions ========================================================================
function StockTransactionPO_AddStockValueFooter() {

    StockTransactionPO_addItem('', '##FRESH##');

    // Calulate Totals
    var i, jSizeString = '', szArr, jTot = 0;
    jSizeString = GetValueByID('hdSizeString');
    szArr = jSizeString.split("~")[0].split("|");
    if (szArr.length > 1) jTot = 1;
    for (i = 0; i < szArr.length + jTot; i++) {
        jSzID = ((i < szArr.length) ? szArr[i] : 'Total');
        StockTransactionPO_CalcColumnTotal('txtszqty', jSzID);
        StockTransactionPO_CalcColumnTotal('txtszphysicalqty', jSzID);
        StockTransactionPO_CalcColumnTotal('txtszacceptedqty', jSzID);
    }
}

function StockTransactionPO_MoveStockValueFooterToBottom(iListIndex) {
    jSizeString = GetValueByID('hdSizeString');
    StockTransactionPO_SwapRow(iListIndex, StockTransactionPO_Records - 1, jSizeString);
}

// ================================================================================================

//====== Grid Support Functions ==========================================
function StockTransactionPO_CalcQty(jIdx, objqFld, jQtyFld, jSzID) {
    if (objqFld != null) {
        objqFld.value = getNumeric(objqFld.value);
        if (objqFld.value == 0) objqFld.value = '';
        StockTransactionPO_CalcRowTotal(jIdx, jQtyFld);
    }
    StockTransactionPO_CalcColumnTotal(jQtyFld, jSzID);
}

function StockTransactionPO_CalcColumnTotal(jQtyFld, jSzID) {
    var i, str, jColTotal = 0;

    str = jQtyFld + jSzID + '_' + StockTransactionPO_Heading_Rows;
    jColTotal = getNumeric(GetValueByID(str));
 
    for (i = StockTransactionPO_Heading_Rows + 1; i < StockTransactionPO_Records; i++) {
        str = jQtyFld + jSzID + '_' + i;
        jColTotal -= getNumeric(GetValueByID(str));
    }
  str = jQtyFld + jSzID + '_' + (StockTransactionPO_Records - 1);
   SetValueByID(str, '', (jColTotal > 0 ? jColTotal : ''));
}

function StockTransactionPO_CalcRowTotal(jIdx, jQtyFld) {
    var i, jIdx, str, jSizeString, jRowTotal = 0;
    
    if (jIdx < 0) return;

    jSizeString = GetValueByID('hdSizeString');
    szArr = jSizeString.split("~")[0].split("|");
    if (szArr.length < 2) return;

    // Calc Row Total
    for (i = 0; i < szArr.length; i++) {
        str = jQtyFld + szArr[i] + "_" + jIdx;
        jRowTotal += getNumeric(GetValueByID(str));
    }
    // Set Row Total
    str = jQtyFld + 'Total' + '_' + jIdx;
    SetValueByID(str, '', (jRowTotal > 0 ? jRowTotal : ''));
    StockTransactionPO_CalcColumnTotal(jQtyFld, 'Total');
}

// ================================================================================================

// ============= Remove All Rows ==================================================================
function StockTransactionPO_ClearRows() {
    var i;
    if (StockTransactionPO_Records < 1) return;
    for (i = StockTransactionPO_Records - 1; i >= 0; i--) {
        tblStockTransactionPO.deleteRow(i);
    }
    StockTransactionPO_Records = 0;
    StockTransactionPO_Heading_Rows = 0;
}
// ================================================================================================

// ============= Swap Rows =====================================================================
function StockTransactionPO_SwapRow(i, j, sSizeString) {
    if (i == j) return;
    SwapAttributeByID('trStockTransactionPO', '', 'backgroundColor', i, j);
    SwapValueByID('hdrowid', '', i, j);
    SwapValueByID('spnSrNo', 'html', i, j);

    SwapValueByID('ancVendorPONo', 'html', i, j);
    SwapAttributeByID('ancVendorPONo', '', 'visibility', i, j);

    SwapValueByID('ancVendorPODt', 'html', i, j);
    SwapAttributeByID('ancVendorPODt', '', 'visibility', i, j);

   SwapValueByID('ancVendorPODeliveryDt', 'html', i, j);
   SwapAttributeByID('ancVendorPODeliveryDt', '', 'visibility', i, j);
   if (getInteger(GetValueByID('hdIsGSM', '')) > 0) {
       SwapValueByID('ancVendorGSM', 'html', i, j);
       SwapAttributeByID('ancVendorGSM', '', 'visibility', i, j);
       SwapValueByID('txtszvendorgsm', '', i, j);
       if (getNumeric(GetValueByID('hdGSM', '')) == getNumeric(GetValueByID('txtszvendorgsm_'+i, ''))) {
           SetAttributeByID('ancVendorGSM_' + i, 'html', 'color', 'red');
           
        }
   }

   SwapValueByID('txtszvendorpoid', '', i, j);
   SwapAttributeByID('txtszvendorpoid', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpoid', '', 'className', i, j);

   
   SwapValueByID('txtszvendorpoitemhdrid', '', i, j);
   SwapAttributeByID('txtszvendorpoitemhdrid', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpoitemhdrid', '', 'className', i, j);


   SwapValueByID('txtszvendorpoitemdtlid', '', i, j);
   SwapAttributeByID('txtszvendorpoitemdtlid', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpoitemdtlid', '', 'className', i, j);

   SwapValueByID('txtszvendorpono', '', i, j);
   SwapAttributeByID('txtszvendorpono', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpono', '', 'className', i, j);

   SwapValueByID('txtszvendorpodt', '', i, j);
   SwapAttributeByID('txtszvendorpodt', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpodt', '', 'className', i, j);


   SwapValueByID('txtszvendorpodeliverydt', '', i, j);
   SwapAttributeByID('txtszvendorpodeliverydt', '', 'visibility', i, j);
   SwapAttributeByID('txtszvendorpodeliverydt', '', 'className', i, j);

   SwapAttributeByID('trStockTransactionPo', '', 'backgroundColor', i, j);
   SwapAttributeByID('trStockTransactionPo', '', 'fontWeight', i, j);
   SwapAttributeByID('trStockTransactionPo', '', 'borderColor', i, j);

    szArr = sSizeString.split("~")[0].split("|");

    SwapValueByID('txtszorderqty' + szArr[0], '', i, j);
    SwapAttributeByID('txtszorderqty' + szArr[0], '', 'readOnly', i, j);
    SwapAttributeByID('txtszorderqty' + szArr[0], '', 'className', i, j);

    SwapValueByID('txtszrecdqty' + szArr[0], '', i, j);
    SwapAttributeByID('txtszrecdqty' + szArr[0], '', 'readOnly', i, j);
    SwapAttributeByID('txtszrecdqty' + szArr[0], '', 'className', i, j);


    SwapValueByID('txtszqty' + szArr[0], '', i, j);
    SwapValueByID('hdApprv_', '', i, j);
    SwapAttributeByID('txtszqty' + szArr[0], '', 'readOnly', i, j);
    SwapAttributeByID('txtszqty' + szArr[0], '', 'className', i, j);

   
    SwapValueByID('txtszphysicalqty' + szArr[0], '', i, j);
    SwapAttributeByID('txtszphysicalqty' + szArr[0], '', 'readOnly', i, j);
    SwapAttributeByID('txtszphysicalqty' + szArr[0], '', 'className', i, j);


    SwapValueByID('txtszacceptedqty' + szArr[0], '', i, j);
    SwapAttributeByID('txtszacceptedqty' + szArr[0], '', 'readOnly', i, j);
    SwapAttributeByID('txtszacceptedqty' + szArr[0], '', 'className', i, j);
  
    
}
// =============================================================================================

//====== Save Details ==========================================================================
function StockTransactionPO_ValidateQty() {
    var i, j, str, jSizeString, jSzID,jQtyAprv,jAprv, jQtyString = '';
    
    var jRowSep = '|~!', jFldSep = '!~|', jRowKey = '', jChlnPODtlID, jQty = 0, jQty0 = 0, jQty1 = 0, jQty2 = 0, jQty3 = 0;

    jSizeString = GetValueByID('hdSizeString');
    szArr = jSizeString.split("~")[0].split("|");

    if ((StockTransactionPO_Records - StockTransactionPO_Heading_Rows) < 1) {
        alert("Please specify quantities!")
        return false;
    }

    // ------ Validate Adjustments --------------------------
    var jFooterIdx = getNumeric(StockTransactionPO_GetFooterListIndex());
    for (j = 0; j < szArr.length; j++) {
        jSzID = allTrim(szArr[j]);
        if (getNumeric(GetValueByID('txtszqty' + jSzID + '_' + jFooterIdx)) < 0) {
            alert("Adjusted receipt quantity is more than the received quantity.\n\nCannot proceed with saving.");
            return false;
        }

        if (getNumeric(GetValueByID('txtszphysicalqty' + jSzID + '_' + jFooterIdx)) < 0) {
            alert("Adjusted physical quantity is more than the received quantity.\n\nCannot proceed with saving.");
            return false;
        }

        if (getNumeric(GetValueByID('txtszacceptedqty' + jSzID + '_' + jFooterIdx)) < 0) {
            alert("Adjusted accepted quantity is more than the received quantity.\n\nCannot proceed with saving.");
            return false;
        }
    }
    // ------ Build & Validate Row Key ----------------------

    for (i = StockTransactionPO_Heading_Rows; i < StockTransactionPO_Records; i++) {

        str = GetValueByID('hdrowid_' + i);
        if (str == '##ITEM##' || str == '##FRESH##') continue;

        // ------ Build & Validate Row Key ----------------------
        jRowKey = GetValueByID('txtszvendorpoid_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendorpoitemhdrid_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendorpoitemdtlid_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendorpono_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendorpodt_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendorpodeliverydt_' + i);
        // ------------------------------------------------------

        // ------ Size (Column) Loop ----------------------------
        for (j = 0; j < szArr.length; j++) {
            jSzID = allTrim(szArr[j]);
            jChlnPODtlID = GetValueByID('txtszchallanpodtlid' + jSzID + '_' + i);
            jQty0 = getNumeric(GetValueByID('txtszorderqty' + jSzID + '_' + i));
            jQty1 = getNumeric(GetValueByID('txtszrecdqty' + jSzID + '_' + i));
            jQty = getNumeric(GetValueByID('txtszqty' + jSzID + '_' + i));
            jQty2 = getNumeric(GetValueByID('txtszphysicalqty' + jSzID + '_' + i));
            jQty3 = getNumeric(GetValueByID('txtszacceptedqty' + jSzID + '_' + i));
            jQtyAprv = getNumeric(GetValueByID('hdApprv_' + i));
            
            var isRcvQtyApproval = GetValueByID('hdRcvQtyApproval')
            if (jQty < jQty0) {
                if (jQtyAprv != '1') {
                    if (isRcvQtyApproval == '1') {
                
                    var result = confirm(" Receive quantity is less than the order quantity.\n\nConfirm to Save.!");
                    if (result == false) { return false; }
                    
                    
                    if (result == true) { SetValueByID('hdApprv_' + i, '', '1'); }
                }
                else {
                    alert(" Receive quantity is less than the order quantity.\n\nNeed Approval.");
                    SetAttributeByID('txtszqty' + jSzID + '_' + i, 'txt', 'focus', '');
                    return false;
                }
            }
                   
                }
     /*Change By Virendra Singh, 20/06/2015,  For Toram, Receive Greater Qty against */
        if (jQty > jQty0 - jQty1) {
            
            // Not allow if issue qty is more than order qty [only in case of Issue to Processor Or Issue to Jobworker.]
            if (StockTransactionPO_TrxTypeID == 23 || StockTransactionPO_TrxTypeID == 24 || StockTransactionPO_TrxTypeID == 11) 
            {
                alert('Adjusted quantity is more than the Order quantity.\nCan not proceed.');
                SetAttributeByID('txtszqty' + jSzID + '_' + i, 'txt', 'focus', '');
                StockTransactionPO_SetIndex(i);
                return false;
            }

            if (!confirm("Adjusted quantity is more than the balance to receive quantity.\n\n Do you want to proceed?."))
            {
                SetAttributeByID('txtszqty' + jSzID + '_' + i, 'txt', 'focus', '');
                StockTransactionPO_SetIndex(i);
                return false;
            }
           }

            if (jQty3 > jQty2) {
                alert("Accepted quantity is more than the physical quantity.\n\nCannot proceed.");
                SetAttributeByID('txtszacceptedqty' + jSzID + '_' + i, 'txt', 'focus', '');
                StockTransactionPO_SetIndex(i);
                return false;
            }
            jAprv = getNumeric(GetValueByID('hdApprv_' + i));
            
            jQtyString += (IsBlank(jQtyString) ? '' : jRowSep) + jChlnPODtlID
                                    + jFldSep + jRowKey + jFldSep + szArr[j]
                                    + jFldSep + jQty0 + jFldSep + jQty1 + jFldSep + jQty + jFldSep + jQty2 + jFldSep + jQty3 + jFldSep + jAprv;
        }
        // ------------------------------------------------------

    }       // for Row Loop
    SetValueByID('hdQtyString', 'txt', jQtyString);
    return true;
}
		
// =============================================================================================