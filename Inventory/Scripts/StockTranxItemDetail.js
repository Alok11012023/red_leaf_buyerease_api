// ============= Constants ========================================================================
//------ Constants ------//
var tblStockTransaction = null;
var StockTransaction_ScreenType = null;
var StockTransaction_Cols = 0;
var StockTransaction_Heading_Rows = 0;
var StockTransaction_Records = 0;
var StockTransaction_Mode = 0;
var StockTransaction_TrxTypeID = null;
var StockTransaction_Status = null;
var StockTransaction_ShowStock = null;
var StockTransaction_AutoPhysical = null;
var StockTransaction_AutoAccept = null;
var StockTransaction_FooterIdx = -1;
var StockTransaction_MaterialType = 0;
var StockTransaction_ListIndex = -1;

function StockTransaction_setVars(iMode, iScreenType, jTrxTypeID, jStatus, jShowStock, jAutoPhysical, jAutoAccept, jTrxTypeDs, iMaterialType) {
    var sVal;

    tblStockTransaction = GetObjectByID('StockTransaction_Table');
    StockTransaction_ScreenType = iScreenType;
    StockTransaction_Mode = iMode;
    StockTransaction_TrxTypeID = jTrxTypeID;
    StockTransaction_Status = jStatus;
    StockTransaction_ShowStock = jShowStock;
    StockTransaction_AutoPhysical = jAutoPhysical;
    StockTransaction_AutoAccept = jAutoAccept;
    StockTransaction_TrxTypeDs = jTrxTypeDs;
    StockTransaction_MaterialType = iMaterialType;
    // ------- Put Heading ---------------------------------------------
    StockTransaction_ClearRows();
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function StockTransaction_SetIndex(iNewIndex) {
    if (iNewIndex == StockTransaction_ListIndex) return;
    StockTransaction_ListIndex = iNewIndex;
    jsTableSelectRow(tblStockTransaction, iNewIndex, StockTransaction_Heading_Rows);

    StockTransaction_FooterIdx = getNumeric(StockTransaction_GetFooterListIndex());
    if (StockTransaction_FooterIdx > -1) {
        SetAttributeByID("trStockTransaction_" + StockTransaction_FooterIdx, "tr", "backgroundColor", "#e2e2e2");
        SetAttributeByID("trStockTransaction_" + StockTransaction_FooterIdx, "tr", "fontWeight", "bold");
    }
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function StockTransaction_putHeading(sHeading, sQtyString, sSizeString, sAutoHide) {

    if (tblStockTransaction == null) return;

    var i, j, str, jTot = 0, iWidth, objRow, objCell, aCells, qCells, szCells, szCellsDs, szCellsAll;
    var iCell = 0;
   
    StockTransaction_ClearRows();
    objRow = tblStockTransaction.rows[0];
    if (objRow == undefined) {
        objRow = tblStockTransaction.insertRow(StockTransaction_Records);
        StockTransaction_Records++;
    }

    // ----------- Initialize Vars ----------------------
    aCells = sHeading.split("|");
    qCells = sQtyString.split("|");
    szCellsAll = sSizeString.split("~");
    szCells = szCellsAll[0].split("|")
    if (szCellsAll.length > 1) szCellsDs = szCellsAll[1].split("|")
    miCols = aCells.length + (szCells.length * qCells.length); 		//set number cols = to cols in heading
    if (szCells.length > 1) jTot = 1;
    StockTransaction_Heading_Rows = ((szCells.length < 2 || qCells.length < 2) ? 1 : 2);
    // --------------------------------------------------

    // ----------- Row 1 --------------------------------

    // Key Columns - Rate, Expiry, Stock Date with AutoHide Checkboxes
    for (i = 0; i < aCells.length; i++) {
        str = aCells[i];
        if (sAutoHide.substring(i, i + 1) != '0') {
            str1 = strTrans(strTrans(strTrans(aCells[i], '<br>', ''), '<br />', ''), ' ', '').toLowerCase();
            str += "<br /><input type='checkbox' name='chk" + str1 + "' id='chk" + str1 + "' value='1' "
                + "onclick=StockTransaction_AutoHideField(this.checked,'dvsz" + str1 + "') "
                + (sAutoHide.substring(i, i + 1) == '2' ? "checked" : "") + " " + (StockTransaction_Mode > 0 ? "" : " disabled") + " />";
        }
        objCell = StockTransaction_SetHeadingCellFormat(iCell, objRow, str, StockTransaction_Heading_Rows, 1);
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
        iCell++;
    }

    // Print Qty - If No Size break-up
    if (szCells.length < 2) {
        for (j = 0; j < qCells.length; j++) {
            objCell = StockTransaction_SetHeadingCellFormat(iCell, objRow, qCells[j], 1, 1);
            jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
            jsTableSetCellBorder(objCell, ((aCells.length == 0) ? 1 : 0), 1, 1, 1);
            iCell++;
        }
        return;
    }

    // Size Columns - with Qty as colspan
    for (i = 0; i < szCells.length + jTot; i++) {
        str = '';
        if (i == szCells.length) str = 'Total';
        else if (i < szCellsDs.length) str = szCellsDs[i];
        if (str == '') str = 'Quantity';
        objCell = StockTransaction_SetHeadingCellFormat(iCell, objRow, str, 1, qCells.length);
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((aCells.length == 0) && (szCells.length == 0) ? 1 : 0), 1, 1, 1);
        iCell++;
    }
    // if Single Qty, Row 2 is not required
    if (qCells.length < 2) return;

    // ----------- Row 2 --------------------------------
    objRow = objRow = tblStockTransaction.rows[1];
    if (objRow == undefined) {
        objRow = tblStockTransaction.insertRow(StockTransaction_Records);
        StockTransaction_Records++;
    }
    iCell = 0;

    // Size * Qty Columns
    for (i = 0; i < szCells.length + jTot; i++)
        for (j = 0; j < qCells.length; j++) {
            objCell = StockTransaction_SetHeadingCellFormat(iCell, objRow, qCells[j], 1, 1);
            jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
        }
}

function StockTransaction_addItem(sText, sRowID, jIsColor, jIsSize, jIsExpiry,jIsGSM, sSizeString, sAutoHide) {
    if (tblStockTransaction == null) return;
    var i, iRow, iCell, sVal, objRow, objCell,IsGSMAPP;
    var sHTML, sEditable, sHide, sCssClass;
    var aCells, szCells, arr, jSzID;
    var i = 0, kCnt = 1, qCnt = 1, jTot = 0;
    var jRowTot0 = 0, jRowTot1 = 0, jRowTot2 = 0, jRowTot3 = 0, jRowTot4 = 0;
    var jQty0 = 0, jQty1 = 0, jQty2 = 0, jQty3 = 0, jQty4 = 0;
   
    aCells = sText.split("|"); 	//-- split multiple columns --// 
    szCells = sSizeString.split("~")[0].split("|");
    if (szCells.length > 1) jTot = 1;
    
    if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36) kCnt += 2;                           // PO Item Details || Receipt from Vendor/supplier/Processor/JobWorker Challan Details || Return from Processor/JobWorker Challan Details =====change By Vinay Rai===
    if (jIsColor == 1) kCnt++;                                 // Color
    if (StockTransaction_TrxTypeID == 11 || StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 81) kCnt++;       // Rate
    if (jIsExpiry == 1) kCnt++;                                 // Expiry
    if (StockTransaction_TrxTypeID == 81) kCnt++;                           // Stock Date

    if (StockTransaction_ShowStock == 1) qCnt++;                              // Stock in-hand
    if (!StockTransaction_AutoPhysical && (StockTransaction_TrxTypeID == 11 || StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46)) qCnt++;       // Physical Qty =====change By Vinay Rai===
    if (!StockTransaction_AutoAccept && StockTransaction_TrxTypeID == 11) qCnt++;                          // Accepted & Rejected Qty
    if (StockTransaction_TrxTypeID == 86 && StockTransaction_Status == 65) qCnt += 2;                          // Shortage & Excess Qty

    miCols = kCnt + ((szCells.length + jTot) * qCnt);

    iRow = StockTransaction_Records;

    objRow = tblStockTransaction.insertRow(iRow);
    StockTransaction_Records++;

    objRow.setAttribute("id", "trStockTransaction_" + iRow);  	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + ((iRow - StockTransaction_Heading_Rows) - ((StockTransaction_FooterIdx > -1) ? 1 : 0));

    iCell = 0;
    // -- Sr No. -----------------------------
    sVal = ((sRowID == '##GRAND##') ? 'Total' : (iRow - StockTransaction_Heading_Rows + 1) - ((StockTransaction_FooterIdx > -1) ? 1 : 0));
    sHTML = "<span id='spnSrNo_" + iRow + "' name='spnSrNo_" + iRow + "' class='questext2'>" + sVal + ".&nbsp;</span>"
                    + "<input type='hidden' name='hdrowid_" + iRow + "'  id='hdrowid_" + iRow + "' value='" + sRowID + "' />";
    
    objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "right", "1%", sRowID);
    jsTableSetCellBorder(objCell, 1, 1, 0, 1);
    iCell++;

    // -- PO Item Details OR Receipt from Vendor/Supplier/Processor/Jobworker or Receipt from Processor/Jobworker Challan Details ----=====change By Vinay Rai===
    if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36) {
        sHide = (sRowID == '##GRAND##');
        arr = aCells[7].split('~');
       
       // arr = aCells[6].split('~');
        //arr = aCells[5].split('~');
        str = '';
        if (arr.length > 1 && arr[1] != '') {
            if (StockTransaction_TrxTypeID == 12) str = "onclick=javascript:jsCallMasterForm('BPO','" + arr[1] + "','301015000')";
            else str = "onclick=javascript:jsCallMasterForm('CHLNENT','" + arr[1] + "')";
        }

        sHTML = "<input type='text' id='txtszvendchallanno_" + iRow + "' name='txtszvendchallanno_" + iRow + "' "
                            + "value='" + ((arr.length > 2) ? arr[2] : "") + "' readOnly class='InputNoBorder questext' style='width:60px; background-color: transparent;"
                            + (sHide ? "visibility:hidden;" : "") + "" + (str == '' ? "" : "cursor:pointer") + "' " + str + " />";
        sHTML += "<input type='hidden' id='txtszvendchallanid_" + iRow + "' name='txtszvendchallanid_" + iRow + "' value='" + ((arr.length > 1) ? arr[1] : "") + "' />";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);

        iCell++;

        sHTML = "<input type='text' id='txtszvendchallanrefno_" + iRow + "' name='txtszvendchallanrefno_" + iRow + "'"
                            + "value='" + ((arr.length > 4) ? arr[4] : "") + "' readOnly class='InputNoBorder questext' style='width:60px; background-color: transparent;"
                            + (sHide ? "visibility:hidden;" : "") + "" + (str == '' ? "" : "cursor:pointer") + "' " + str + " />";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }
    // -- GSM -----------------------------------
    if (jIsGSM > 0) {
       
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(1, 2) == "1" && iRow > StockTransaction_Heading_Rows);
        
        if (StockTransaction_TrxTypeID == 12) sEditable = false;
        else sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##';

        sHTML = "<div id='dvszgsm_" + (iRow) + "' name='dvszgsm_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";

        sHTML += "<input type='text' id='txtszgsm_" + (iRow) + "' name='txtszgsm_" + (iRow) + "' value='" + (jIsGSM > 0 ? aCells[3] : "") + "' "
                            + (sEditable ? " maxlength=10 onblur='checkMoney(this,0)' " : " readOnly ")
                            + " class='" + (sEditable ? "InputBorder" : "InputNoBorder") + " questext' onblur='checkNumeric(this,0)' style='width:70px; Text-Align: center; background-color: transparent;' " + (jIsGSM > 0 ? "" : "disabled") + " />";

        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }

    // -- Color ----change by vinay rai for supplier jobworker and processor------------------------------
    if (jIsColor > 0) {
        arr = aCells[1].split('~');
        sCssClass = ((arr[0] != '' && (arr.length < 2 || arr[1] == '')) ? 'border-color: red;' : '');
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(0, 1) == "1" && iRow > StockTransaction_Heading_Rows);
        if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46) sEditable = false;
        else sEditable = StockTransaction_Mode > 0 //&& sRowID != '##GRAND##';

        sHTML = "<div id='dvszcolor_" + (iRow) + "' name='dvszcolor_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";

        sHTML += "<input type='text' id='txtszcolor_" + (iRow) + "' name='txtszcolor_" + (iRow) + "' value='" + ((arr.length > 0) ? arr[0] : "") + "' "
                        + (sEditable ? " onchange='StockTransaction_ColorFed()' " : " readOnly ") + " class='" + (sEditable ? "InputBorder" : "InputNoBorder") + " questext' "
                        + "style='width:90px; background-color: transparent;" + sCssClass + "' />";
        sHTML += "<input type='hidden' name='txtszcolorid_" + iRow + "' id='txtszcolorid_" + iRow + "' value='" + ((arr.length > 1) ? arr[1] : "") + "' />";

        if (sEditable) {
            sHTML += "<input type='button' id='btnColorHelpSelected_" + iRow + "' name='btnColorHelpSelected_" + iRow + "' value='' style='display:none' onclick='javascript:StockTransaction_ColorSelected(" + iRow + ")'  />";

            sHTML += "<img id='img_txtszcolor_" + (iRow) + "' name='img_txtszcolor_" + (iRow) + "' "
                            + "style='cursor: pointer; visibility:" + (StockTransaction_ScreenType ? "visible" : "hidden") + ";' "
                            + "onclick=javaScript:jsOpenHelp('252','txtszcolor_" + (iRow) + "','txtszcolorid_" + (iRow) + "','btnColorHelpSelected_" + (iRow) + "') "
                            + "alt='Select Color' src='" + jRootPath + "/sysImages/help.gif'  TabIndex='25' />";

            sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                    + " " + ((StockTransaction_ScreenType > 0) ? true : false) + ", 'img_txtszcolor_" + iRow + "', 'img_txtszcolor_" + iRow + "', ##SHOW##)";

        }

        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        if (sEditable) {
            objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
            objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
        }


        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }
    if (jIsSize > 0 && StockTransaction_MaterialType < 1) {
       
      
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(0, 1) == "1" && iRow > StockTransaction_Heading_Rows);
        if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46) sEditable = false;
        else sEditable = StockTransaction_Mode > 0 //&& sRowID != '##GRAND##';

        sHTML = "<div id='dvszwidth_" + (iRow) + "' name='dvszwidth_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";

        sHTML += "<input maxlength='10' type='text' id='txtMatWidth_" + (iRow) + "' name='txtMatWidth_" + (iRow) + "' value='" + aCells[6] + "' "
                        + (sEditable ? "" : " readOnly ") + " class='" + (sEditable ? "InputBorder" : "InputNoBorder") + " questext' "
                        + "style='width:90px; background-color: transparent;" + sCssClass + "' onblur='checkMoney(this, 0)' onchange=javascript:StockTransaction_ComputeStockInHand(" + iRow + ") />";
        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);

        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }

  

    // -- Rate -----------------------------------
    if (StockTransaction_TrxTypeID == 11 || StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 81) {
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(1, 2) == "1" && iRow > StockTransaction_Heading_Rows);
        if (StockTransaction_TrxTypeID == 12) sEditable = false;
        else sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##';

        sHTML = "<div id='dvszrate_" + (iRow) + "' name='dvszrate_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";

        sHTML += "<input type='text' id='txtszrate_" + (iRow) + "' name='txtszrate_" + (iRow) + "' value='" + aCells[2] + "' "
                            + (sEditable ? " maxlength=10 onblur='checkMoney(this,0)' " : " readOnly ")
                            + " class='" + (sEditable ? "InputBorder" : "InputNoBorder") + " questext' onblur='checkNumeric(this,0)' style='width:70px; Text-Align: right; background-color: transparent;' />";

        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }

    // -- Expiry Date ----------------------------
    if (jIsExpiry > 0) {
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(2, 3) == "1" && iRow > StockTransaction_Heading_Rows);
        if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46) sEditable = false;
        else sEditable = StockTransaction_Mode > 0;

        sHTML = "<div id='dvszexpirydate_" + (iRow) + "' name='dvszexpirydate_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";
        sHTML += JSGetC1DateTextHTML('txtszexpirydate_' + iRow, 'hdszexpirydate_' + iRow, aCells[4], 0, sEditable, false, -1, false, 'StockTransaction_ComputeStockInHand(' + (iRow) + ')', 'OnMouseOver', 'OnMouseOver', '80px', '');
        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }

    // -- Stock Date -----------------------------
    if (StockTransaction_TrxTypeID == 81) {
        sHide = (sRowID == '##GRAND##') || (sAutoHide.substring(3, 4) == "1" && iRow > StockTransaction_Heading_Rows);
        sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##';
        sHTML = "<div id='dvszstockdate_" + (iRow) + "' name='dvszstockdate_" + (iRow) + "' " + (sHide ? "style='display:none;'" : "") + " >";
        sHTML += JSGetC1DateTextHTML('txtszstockdate_' + iRow, 'hdszstockdate_' + iRow, aCells[5], 0, sEditable, false, -1, false, '', 'OnMouseOver', 'OnMouseOver', '80px', '');
        sHTML += "</div>";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;
    }

    // Size * Qty Columns
    for (i = 0; i < szCells.length + jTot; i++) {
        jSzID = '';
        if (i == szCells.length) jSzID = 'Total';
        else jSzID = szCells[i];
        jSzID = jSzID.toLowerCase();

        str = ((aCells.length > i +8) ? aCells[i + 8] : '');
       
        arr = str.split('~');
        if (i < szCells.length) {
            jQty0 = ((arr.length > 2) ? getNumeric(arr[2]) : 0);
            jQty1 = ((arr.length > 3) ? getNumeric(arr[3]) : 0);
            jQty2 = ((arr.length > 4) ? getNumeric(arr[4]) : 0);
            jQty3 = ((arr.length > 5) ? getNumeric(arr[5]) : 0);
            jQty4 = 0;

            jRowTot0 += jQty0;
            jRowTot1 += jQty1;
            jRowTot2 += jQty2;
            jRowTot3 += jQty3;
            jRowTot4 += jQty4;
        }
        else {
            jQty0 = jRowTot0;
            jQty1 = jRowTot1;
            jQty2 = jRowTot2;
            jQty3 = jRowTot3;
            jQty4 = jRowTot4;
        }

        // -- Stock in-hand --------------------------
        if (StockTransaction_ShowStock > 0) {
            sCssClass = "InputNoBorder questext " + (i < szCells.length && sRowID != '##GRAND##' ? "" : "Bold");
            sHTML = "<input type='text' name='txtszstockinhand" + jSzID + "_" + (iRow) + "' id='txtszstockinhand" + jSzID + "_" + (iRow) + "' "
                    + "value='" + (jQty0 > 0 ? jQty0 : '') + "' readOnly class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
            objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
        }

        // -- Qty ------By Vinay Rai-------for issue to and return to store/Pu/jobworker/Processor-----------------------
        if (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46) sEditable = false;
        else sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##' && i < szCells.length;
        sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##GRAND##' ? "" : "Bold");
        sHTML = "<input type='text' name='txtszqty" + jSzID + "_" + (iRow) + "' id='txtszqty" + jSzID + "_" + (iRow) + "' value='" + (jQty1 > 0 ? jQty1 : '') + "' "
                        + (sEditable ? " maxlength=10 onblur=StockTransaction_CalcQty(" + iRow + ",this,'txtszqty','" + jSzID + "') " : " readOnly ")
                        + " class='" + sCssClass + "' style='width:70px; Text-Align: right; background-color: transparent' />";

        sHTML += "<input type='hidden' name='hditemszrowid" + jSzID + "_" + (iRow) + "' id='hditemszrowid" + jSzID + "_" + (iRow) + "' "
                + "value='" + ((arr[0] != '') ? arr[0] : sRowID + jSzID) + "' />";
        sHTML += "<input type='hidden' name='txtszvendchallandtlid" + jSzID + "_" + (iRow) + "' id='txtszvendchallandtlid" + jSzID + "_" + (iRow) + "' "
                + "value='" + ((arr.length > 6) ? arr[6] : "") + "' />";

        objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
        iCell++;

        if (StockTransaction_ShowStock > 0) objCell.style.borderLeft = '';

        // -- Physical -------By Vinay Rai for -----Suppier/jobworker-------------------
        if ((!StockTransaction_AutoPhysical && (StockTransaction_TrxTypeID == 11 || StockTransaction_TrxTypeID == 13 || StockTransaction_TrxTypeID == 14 || StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46)) || (StockTransaction_TrxTypeID == 86 && StockTransaction_Status == 65)) {
            if (jQty1 <= 0 && (StockTransaction_TrxTypeID == 12 || StockTransaction_TrxTypeID == 31 || StockTransaction_TrxTypeID == 33 || StockTransaction_TrxTypeID == 34 || StockTransaction_TrxTypeID == 36 || StockTransaction_TrxTypeID == 46)) sEditable = false;
            else sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##' && i < szCells.length;
            sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##GRAND##' ? "" : "Bold");
            sHTML = "<input type='text' name='txtszphysicalqty" + jSzID + "_" + (iRow) + "' id='txtszphysicalqty" + jSzID + "_" + (iRow) + "' "
                    + " value='" + (jQty2 > 0 ? jQty2 : '') + "' " + (sEditable ? " maxlength=10 onblur=StockTransaction_CalcQty(" + iRow + ",this,'txtszphysicalqty','" + jSzID + "') " : " readOnly ") + " class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";
            objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
            objCell.style.borderLeft = '';
        }

        // -- Accepted Qty ---------------------------
        if ((!StockTransaction_AutoAccept && StockTransaction_TrxTypeID == 11) || (StockTransaction_TrxTypeID == 86 && StockTransaction_Status == 65)) {
            sEditable = StockTransaction_Mode > 0 && sRowID != '##GRAND##' && i < szCells.length;
            sCssClass = (sEditable ? "InputBorder" : "InputNoBorder") + " questext " + (i < szCells.length && sRowID != '##GRAND##' ? "" : "Bold");
            sHTML = "<input type='text' name='txtszacceptedqty" + jSzID + "_" + (iRow) + "' id='txtszacceptedqty" + jSzID + "_" + (iRow) + "' "
                    + "value='" + (jQty3 > 0 ? jQty3 : '') + "' " + (sEditable ? " maxlength=10 onblur=StockTransaction_CalcQty(" + iRow + ",this,'txtszacceptedqty','" + jSzID + "') " : " readOnly ")
                    + " class='" + sCssClass + "' style='width:60px; Text-Align: right; background-color: transparent' />";

            objCell = StockTransaction_SetCellValue(iCell, objRow, sHTML, "center", "2%", sRowID);
            jsTableSetCellBorder(objCell, 0, 1, 0, 1);
            iCell++;
            objCell.style.borderLeft = '';
        }

    }

    iRow = iRow - ((StockTransaction_FooterIdx > -1) ? 1 : 0);
    if (sRowID != '##GRAND##') { objRow.setAttribute("onclick", "StockTransaction_SetIndex(" + (iRow) + ");"); } 	//-- assign listindex --//
    else {
        SetAttributeByID("trStockTransaction_" + iRow, "tr", "backgroundColor", "#e2e2e2");
        SetAttributeByID("trStockTransaction_" + iRow, "tr", "fontWeight", "bold");
    }
    StockTransaction_SetIndex(iRow);
}

function StockTransaction_SetHeadingCellFormat(iCell, objRow, sHTML, sRowSpan, sColSpan) {
    var objCell;
    objCell = objRow.insertCell(iCell);
    objCell.rowSpan = sRowSpan;
    objCell.colSpan = sColSpan;
    objCell.innerHTML = sHTML;
    objCell.style.backgroundColor = TABLE_HEADING_COLOR;
    objCell.style.fontWeight = "bold";
    objCell.style.fontSize = "xx-small";
    objCell.style.color = TABLE_HEADING_FORECOLOR;
    objCell.align = "center";
    return objCell;
}

function StockTransaction_SetCellValue(jIdx, objR, iHTML, iAlign, iWidth, sRowID, jTop) {
    objCell = objR.insertCell(jIdx);

    objCell.innerHTML = iHTML;
    objCell.align = iAlign;
    objCell.width = iWidth;
    objCell.style.fontSize = "x-small";
    if (!jTop) objCell.style.borderTop = 'none';
    return objCell;
}

// ================================================================================================

// ============= Remove All Rows ==================================================================
function StockTransaction_ClearRows() {
    var i;
    if (StockTransaction_Records < 1) return;
    for (i = StockTransaction_Records - 1; i >= 0; i--) {
        tblStockTransaction.deleteRow(i);
    }
    StockTransaction_Records = 0;
    StockTransaction_Heading_Rows = 0;
}
// ================================================================================================

// ============= Support Functions ================================================================

function StockTransaction_ColorFed(jIdx) {
    var objColorDs = '', objColorID = '', jColorString = '', arrColor;
    if (jIdx < 0) return;

    objColorDs = GetObjectByID('txtszcolor_' + jIdx);
    objColorID = GetObjectByID('txtszcolorid_' + jIdx);

    if (AjaxObj == null) return;

    jColorString = AjaxObj.GetColorID(objColorDs.value, "").value;

    arrColor = jColorString.split('|!|');
    if (arrColor.length > 1) {
        if (!IsBlank(arrColor[1])) objColorDs.value = arrColor[0];
        objColorID.value = arrColor[1];
    }
    objColorDs.style.borderColor = (IsBlank(objColorID.value) && !IsBlank(objColorDs.value) ? 'red' : '');

    StockTransaction_ComputeStockInHand(jIdx);
}

function StockTransaction_ColorSelected(jIdx) {
    if (jIdx < 0) return;
    SetAttributeByID('txtszcolor_' + jIdx, 'txt', 'borderColor', '');
    StockTransaction_ComputeStockInHand(jIdx);
}

function StockTransaction_AutoHideField(jSingle, sTxt) {
    var i;
    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {
        if (GetValueByID('hdrowid_' + i) != '##GRAND##' && i != StockTransaction_Heading_Rows) {
            SetAttributeByID(sTxt + '_' + i, '', 'display', jSingle ? 'none' : '');
        }
    }
}

function StockTransaction_CalcQty(jIdx, objqFld, jQtyFld, jSzID) {
    if (objqFld != null) {
        objqFld.value = getNumeric(objqFld.value);
        if (objqFld.value == 0) objqFld.value = '';
        StockTransaction_CalcRowTotal(jIdx, jQtyFld);
    }
    StockTransaction_FooterIdx = getNumeric(StockTransaction_GetFooterListIndex());
    if (StockTransaction_FooterIdx > -1) StockTransaction_CalcColumnTotal(jQtyFld, jSzID);
}

function StockTransaction_CalcRowTotal(jIdx, jQtyFld) {
    var i, str,  jSizeString, jRowTotal = 0;
    if (jIdx < 0) return;

    jSizeString = GetValueByID('hdSizeString');

    szArr = jSizeString.split("~")[0].split("|");
    if (szArr.length < 2) return;

    // Calc Row Total
    for (i = 0; i < szArr.length; i++) {
        str = jQtyFld + szArr[i] + "_" + jIdx;
        str = str.toLowerCase();
        jRowTotal += getNumeric(GetValueByID(str));
    }
    // Set Row Total
    str = jQtyFld + 'total' + '_' + jIdx;
    str = str.toLowerCase();

    SetValueByID(str, '', (jRowTotal > 0 ? jRowTotal : ''));
    StockTransaction_CalcColumnTotal(jQtyFld, 'total');
}

function StockTransaction_CalcColumnTotal(jQtyFld, jSzID) {
    var i, str, jColTotal = 0;

    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records-1 ; i++) {
        str = jQtyFld + jSzID + '_' + i;
        str = str.toLowerCase();
        jColTotal += getNumeric(GetValueByID(str));
    }

    str = jQtyFld + jSzID + '_' + (StockTransaction_Records - 1);
    str = str.toLowerCase();
    SetValueByID(str, '', (jColTotal > 0 ? jColTotal : ''));
}

function StockTransaction_AddARows(sTextParam1, sTextParam2) {
    var i, sText = '', sTextID = '', jAutoHide = '', jSizeString = '';
    
    if (sTextParam1 != null) sText = sTextParam1;
    else {
        var szArr, jTot = 0;
        szArr = jSizeString.split("~")[0].split("|");
        if (szArr.length > 1) jTot = 1;
        sText = '1|~|0.00|||||~~~~~';
        for (i = 0; i < szArr.length + jTot; i++) sText += '|~' + szArr[i] + '0~0~0~0';
    }
    if (sTextParam2 != null) sTextID = sTextParam2;

    // Build Auto hide String
    if (sTextID == '##GRAND##') jAutoHide = '2222';
    else {
        jAutoHide += GetValueByID('chkcolor', 'nchk');
        jAutoHide += GetValueByID('chkrate', 'nchk');
        jAutoHide += GetValueByID('chkexpirydate', 'nchk');
        jAutoHide += GetValueByID('chkstockdate', 'nchk');
    }

    // Build Size String & Size wise Qty String
    jSizeString = GetValueByID('hdSizeString');

    StockTransaction_addItem(sText, sTextID, getNumeric(GetValueByID('hdItemColor')), getNumeric(GetValueByID('hdItemSize')), getNumeric(GetValueByID('hdItemExpiry')), getNumeric(GetValueByID('hdIsGSM')), jSizeString, jAutoHide);

    StockTransaction_FooterIdx = getNumeric(StockTransaction_GetFooterListIndex());
    if (StockTransaction_FooterIdx < 1) StockTransaction_AddStockValueFooter();
    else if (StockTransaction_FooterIdx < StockTransaction_Records) StockTransaction_MoveStockValueFooterToBottom(StockTransaction_FooterIdx);   
}

function StockTransaction_GetFooterListIndex() {
    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {
        if (GetValueByID('hdrowid_' + i) == '##GRAND##') { return i; }
    }
    return -1;
}

function StockTransaction_AddStockValueFooter() {

    if ((StockTransaction_FooterIdx > -1) || ((StockTransaction_Records - StockTransaction_Heading_Rows) == 1)) return;

    StockTransaction_AddARows(null, '##GRAND##');

    // Calulate Totals
    var i, jSizeString = '', szArr, jTot = 0;
    jSizeString = GetValueByID('hdSizeString');
    szArr = jSizeString.split("~")[0].split("|");
    if (szArr.length > 1) jTot = 1;
    for (i = 0; i < szArr.length + jTot; i++) {
        jSzID = ((i < szArr.length) ? szArr[i] : 'total');
        StockTransaction_CalcColumnTotal('txtszstockinhand', jSzID);
        StockTransaction_CalcColumnTotal('txtszqty', jSzID);
        StockTransaction_CalcColumnTotal('txtszphysicalqty', jSzID);
        StockTransaction_CalcColumnTotal('txtszacceptedqty', jSzID);
    }
}

function StockTransaction_MoveStockValueFooterToBottom(iListIndex) {

    var iRow;
    var i;
    jSizeString = GetValueByID('hdSizeString');
    StockTransaction_SwapRow(iListIndex, StockTransaction_Records - 1, jSizeString);
}

// ================================================================================================

// ============= Save Data ========================================================================
function StockTransaction_ValidateQty() {
    var i, j, jSizeString, jSzID, jQtyString = '';
    var jRowSep = '|~!', jFldSep = '!~|', jRowKey = '', jAllRowKey = '', jTotQty = 0, jChlnDtlID, jQty = 0, jQty0 = 0, jQty1 = 0, jQty2 = 0,GSM='',IsGSM=0;
    var Mat_Width = "";
    jSizeString = GetValueByID('hdSizeString');
    szArr = jSizeString.split("~")[0].split("|");
    if ((StockTransaction_Records - StockTransaction_Heading_Rows) < 1) {
        alert("Please specify quantities!")
        return false;
    }
    IsGSM = getInteger(GetValueByID('hdIsGSM', ''));
    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {
        GSM = '';
        if (GetValueByID('hdrowid_' + i) == '##GRAND##') continue;

        // ------ Validate Color --------------------------------
        jRowKey = GetValueByID('txtszcolor_' + (GetValueByID('chkcolor', 'chk') ? StockTransaction_Heading_Rows : i));

        if (getNumeric(GetValueByID('hdItemColor')) > 0 && IsBlank(jRowKey)) {
            alert("The Color is not specified.");
            SetAttributeByID('txtszcolor_' + i, 'txt', 'focus', '');
            StockTransaction_SetIndex(i);
            return false;
        }
        // ------------------------------------------------------
       
        
        // ------ Build & Validate Row Key ----------------------
        jRowKey += jFldSep + GetValueByID('txtszcolorid_' + (GetValueByID('chkcolor', 'chk') ? StockTransaction_Heading_Rows : i));
        jRowKey += jFldSep + GetValueByID('txtszrate_' + (GetValueByID('chkrate', 'chk') ? StockTransaction_Heading_Rows : i));
        jRowKey += jFldSep + GetValueByID('txtszexpirydate_' + (GetValueByID('chkexpirydate', 'chk') ? StockTransaction_Heading_Rows : i));
        jRowKey += jFldSep + GetValueByID('txtszstockdate_' + (GetValueByID('chkstockdate', 'chk') ? StockTransaction_Heading_Rows : i));
        jRowKey += jFldSep + GetValueByID('txtszvendchallanid_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendchallanno_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendchallandt_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendchallanrefno_' + i);
        jRowKey += jFldSep + GetValueByID('txtszvendchallanrefdt_' + i);
        GSM = (IsGSM > 0 ? GetValueByID('txtszgsm_' + i) : 0);
        GSM = (IsGSM > 0 ? GetValueByID('txtszgsm_' + (GetValueByID('chkgsm', 'chk') ? StockTransaction_Heading_Rows : i)) : 0);
        if (jAllRowKey.indexOf(jRowKey) >= 0) {
            alert("The Item is duplicate!");
            StockTransaction_SetIndex(i);
            return false;
        }
        jAllRowKey += jRowKey;
        // ------------------------------------------------------
        // jRowKey += jFldSep + Mat_Width;
       
        // ------ Size (Column) Loop ----------------------------
        for (j = 0; j < szArr.length; j++) {
            jSzID = szArr[j].toLowerCase();
            
            
            jChlnDtlID = GetValueByID('hditemszrowid' + jSzID + '_' + i);
            jQty0 = getNumeric(GetValueByID('txtszstockinhand' + jSzID + '_' + i));
            jQty = getNumeric(GetValueByID('txtszqty' + jSzID + '_' + i));
            if (StockTransaction_AutoPhysical) { jQty1 = jQty; }
            else { jQty1 = getNumeric(GetValueByID('txtszphysicalqty' + jSzID + '_' + i)); }
            if (StockTransaction_AutoAccept) { jQty2 = jQty1; }
            else { jQty2 = getNumeric(GetValueByID('txtszacceptedqty' + jSzID + '_' + i)); }

            jTotQty += getNumeric(jQty);

            if (jQty2 > jQty1) {
                alert("Accepted quantity is more than the physical quantity.\n\nCannot proceed with " + StockTransaction_TrxTypeDs + ".");
                SetAttributeByID('txtszacceptedqty' + jSzID + '_' + i, 'txt', 'focus', '');
                StockTransaction_SetIndex(i);
                return false;
            }

            if (StockTransaction_MaterialType == 0 && getNumeric(GetValueByID('hdItemSize')) > 0) {
                Mat_Width = GetValueByID('txtMatWidth_' + i);
            }
            else {
                Mat_Width = szArr[j];
            }
          
            jQtyString += (IsBlank(jQtyString) ? '' : jRowSep) + jChlnDtlID
                                    + jFldSep + jRowKey + jFldSep + Mat_Width
                                    + jFldSep + jQty0 + jFldSep + jQty + jFldSep + jQty1 + jFldSep + jQty2
                                    + jFldSep + GetValueByID('txtszvendchallandtlid' + jSzID + '_' + i) + jFldSep + IsGSM + jFldSep + GSM;
        }
        // ------------------------------------------------------

    }       // for Row Loop
    if (jTotQty <= 0) {
        alert("Quantity is not specified.\n\nCannot proceed with " + StockTransaction_TrxTypeDs + ".");
        return false;
    }
    SetValueByID('hdQtyString', '', jQtyString);
   
    return true;
}

function StockTransaction_POProducedSelected() {
    if (IsBlank(GetValueByID('hdRefVendorChallanNo2'))) return;

    var i, jRefVendorChallanID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorChallanID = GetValueByID('hdRefVendorChallanID');
    SetValueByID('hdRefVendorChallanNo2', '', '');
    SetValueByID('hdRefVendorChallanID', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added ------------------------

    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {

        if (GetValueByID('hdrowid_' + i) == '##GRAND##') continue;

        if (allTrim(GetValueByID('txtszvendchallanid_' + i)) == allTrim(jRefVendorChallanID)) {
            alert("The customer purchase order is already added in this challan.")
            StockTransaction_SetIndex(i);
            return false;
        }
    }       // for Row Loop

    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;
    jItemString = AjaxObj.GetPOProducedDetailsForReceipt(jRefVendorChallanID, GetValueByID('hdItemID'), GetValueByID('hdSizeString'), StockTransaction_Records).value;
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
        StockTransaction_AddARows(arrRow[i], null);
    }
    // ------------------------------------------------------
}

function StockTransaction_VendorChallanSelected() {
    if (IsBlank(GetValueByID('hdRefVendorChallanNo2'))) return;

    var i, jRefVendorChallanID = '', jItemString, arrRow;

    // ------ Get Form Values -------------------------------
    jRefVendorChallanID = GetValueByID('hdRefVendorChallanID');
    SetValueByID('hdRefVendorChallanNo2', '', '');
    SetValueByID('hdRefVendorChallanID', '', '');
    // ------------------------------------------------------

    // ------ Check if Already Added --------Change By Vinay Rai----------------

    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {


        if (GetValueByID('hdrowid_' + i) == '##GRAND##') continue;

        if (allTrim(GetValueByID('txtszvendchallanid_' + i)) == allTrim(jRefVendorChallanID)) {
            alert("The  challan is already added in this challan.")
            StockTransaction_SetIndex(i);
            return false;
        }
    }       // for Row Loop

    // ------------------------------------------------------

    // ------ Fetch Values ----------------------------------
    if (AjaxObj == null) return;
    jItemString = AjaxObj.GetVendorChallanDetailsForReturn(jRefVendorChallanID, GetValueByID('hdItemID'), GetValueByID('hdSizeString'), StockTransaction_Records).value;
    if (IsBlank(jItemString)) return;
    // ------------------------------------------------------

    // ------ Add Rows --------------------------------------
    arrRow = jItemString.split('!-!');
    for (i = 0; i < arrRow.length; i++) {
        StockTransaction_AddARows(arrRow[i], null);
    }
    // ------------------------------------------------------
}

// ================================================================================================

// ============= Swap Rows =====================================================================
function StockTransaction_SwapRow(i, j, sSizeString) {
    if (i == j) return;
    SwapValueByID('hdrowid', '', i, j);
    SwapValueByID('spnSrNo', 'html', i, j);

    SwapValueByID('txtszvendchallanno', '', i, j);
    SwapAttributeByID('txtszvendchallanno', '', 'visibility', i, j);
    SwapAttributeByID('txtszvendchallanno', '', 'className', i, j);

    SwapValueByID('txtszvendchallanid', '', i, j);

    SwapValueByID('txtszvendchallanrefno', '', i, j);
    SwapAttributeByID('txtszvendchallanrefno', '', 'visibility', i, j);
    SwapAttributeByID('txtszvendchallanrefno', '', 'className', i, j);

    SwapAttributeByID('dvszcolor', '', 'display', i, j);

    SwapValueByID('txtszcolor', '', i, j);
    SwapAttributeByID('txtszcolor', '', 'readOnly', i, j);
    SwapAttributeByID('txtszcolor', '', 'display', i, j);
    SwapAttributeByID('txtszcolor', '', 'visibility', i, j);
    SwapAttributeByID('txtszcolor', '', 'borderColor', i, j);
    SwapAttributeByID('txtszcolor', '', 'className', i, j);

    SwapValueByID('txtszcolorid', '', i, j);

    SwapAttributeByID('img_txtszcolor', '', 'display', i, j);
    SwapAttributeByID('img_txtszcolor', '', 'visibility', i, j);

    SwapAttributeByID('dvszrate', '', 'display', i, j);

    SwapValueByID('txtszrate', '', i, j);
    SwapAttributeByID('txtszrate', '', 'readOnly', i, j);
    SwapAttributeByID('txtszrate', '', 'visibility', i, j);
    SwapAttributeByID('txtszrate', '', 'borderColor', i, j);
    SwapAttributeByID('txtszrate', '', 'className', i, j);

    SwapAttributeByID('dvszexpirydate', '', 'display', i, j);

    SwapValueByID('txtszexpirydate', '', i, j);
    SwapAttributeByID('txtszexpirydate', '', 'readOnly', i, j);
    SwapAttributeByID('txtszexpirydate', '', 'display', i, j);
    SwapAttributeByID('txtszexpirydate', '', 'visibility', i, j);
    SwapAttributeByID('txtszexpirydate', '', 'borderColor', i, j);
    SwapAttributeByID('txtszexpirydate', '', 'className', i, j);

    SwapAttributeByID('img_txtszexpirydate', '', 'display', i, j);
    SwapAttributeByID('img_txtszexpirydate', '', 'visibility', i, j);

    SwapAttributeByID('dvszstockdate', '', 'display', i, j);

    SwapValueByID('txtszstockdate', '', i, j);
    SwapAttributeByID('txtszstockdate', '', 'readOnly', i, j);
    SwapAttributeByID('txtszstockdate', '', 'display', i, j);
    SwapAttributeByID('txtszstockdate', '', 'visibility', i, j);
    SwapAttributeByID('txtszstockdate', '', 'borderColor', i, j);
    SwapAttributeByID('txtszstockdate', '', 'className', i, j);

    SwapAttributeByID('img_txtszstockdate', '', 'display', i, j);
    SwapAttributeByID('img_txtszstockdate', '', 'visibility', i, j);

    SwapAttributeByID('trStockTransaction', '', 'backgroundColor', i, j);
    SwapAttributeByID('trStockTransaction', '', 'fontWeight', i, j);

    szArr = sSizeString.split("~")[0].split("|");

    SwapValueByID('txtszstockinhand' + szArr[0].toLowerCase(), '', i, j);
    SwapAttributeByID('txtszstockinhand' + szArr[0].toLowerCase(), '', 'className', i, j);

    SwapValueByID('txtszqty' + szArr[0].toLowerCase(), '', i, j);
    SwapAttributeByID('txtszqty' + szArr[0].toLowerCase(), '', 'readOnly', i, j);
    SwapAttributeByID('txtszqty' + szArr[0].toLowerCase(), '', 'borderColor', i, j);
    SwapAttributeByID('txtszqty' + szArr[0].toLowerCase(), '', 'className', i, j);

    SwapValueByID('hditemszrowid' + szArr[0].toLowerCase(), '', i, j);

    SwapValueByID('txtszvendchallandtlid' + szArr[0].toLowerCase(), '', i, j);

    SwapValueByID('txtszphysicalqty' + szArr[0].toLowerCase(), '', i, j);
    SwapAttributeByID('txtszphysicalqty' + szArr[0].toLowerCase(), '', 'readOnly', i, j);
    SwapAttributeByID('txtszphysicalqty' + szArr[0].toLowerCase(), '', 'className', i, j);

    SwapValueByID('txtszacceptedqty' + szArr[0].toLowerCase(), '', i, j);
    SwapAttributeByID('txtszacceptedqty' + szArr[0].toLowerCase(), '', 'readOnly', i, j);
    SwapAttributeByID('txtszacceptedqty' + szArr[0].toLowerCase(), '', 'className', i, j);

}
// =============================================================================================



//GSM Appplicable
function GSMApplicableORNot() {
   
    for (i = StockTransaction_Heading_Rows; i < StockTransaction_Records; i++) {
        if (getInteger(GetValueByID('chkGSMApp', 'nchk')) == 1) {
            SetValueByID('txtszgsm_' + i, '', '');
            SetAttributeByID('txtszgsm_' + i, '', 'disabled', false);
        }
        else {
            SetValueByID('txtszgsm_' + i, '', '');
            SetAttributeByID('txtszgsm_' + i, '', 'disabled', true);
        }

    }       // for Row Loop

   
}


