// ============= Constants ========================================================================
//------ Constants ------//
var tblProductOfferAddItem = null;
var ProductOfferAddItem_Cols = 0;
var ProductOfferAddItem_Heading_Rows = 0;
var ProductOfferAddItem_Records = 0;
var ProductOfferAddItem_ListIndex = -1;
var ProductOfferAddItem_Mode = 0;
var ProductOfferAddItem_ComposMode = 0;
var ProductOfferAddItem_ScreenType = 0;
var ProductOfferAddItem_OfferPricing = 0;
var ProductOfferAddItem_CurrentIndex = 0;
//var ProductOfferAddItem_POTypeID = 0;
var POTypes = '';

function ProductOfferAddItem_setVars(iMode, iScreenType, iCompos, sPOTypes, iOfferPricing) {
    var sHeading = "";
    ProductOfferAddItem_Mode = iMode;
    ProductOfferAddItem_ScreenType = iScreenType;
    ProductOfferAddItem_ComposMode = iCompos;
    ProductOfferAddItem_OfferPricing = iOfferPricing;
    tblProductOfferAddItem = GetObjectByID('ProductOfferAddItem_Table');
    POTypes = sPOTypes;
    sHeading = strHeading = "SR<br/>No.|Sample Request|Vendor"
        + "|Item Code|Particular|Color"
        + "|Price|Quantity|Finish|Inner Qty|Master Qty|Total Value"
        + "|Carton|CBM|Total CBM|Weight|Remarks|Composition|Remove"
    ProductOfferAddItem_putHeading(sHeading);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ProductOfferAddItem_SetIndex(iNewIndex) {
    if (iNewIndex >= ProductOfferAddItem_Records) return;
    if (iNewIndex == ProductOfferAddItem_ListIndex) return;
    ProductOfferAddItem_ListIndex = iNewIndex;
    jsTableSelectRow(tblProductOfferAddItem, iNewIndex, ProductOfferAddItem_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ProductOfferAddItem_putHeading(sHeading) {
    if (tblProductOfferAddItem == null) return;

    var i, iCol, iwidth, objRow, objCell, aCells;

    objRow = tblProductOfferAddItem.rows[0];
    if (objRow == undefined) {
        objRow = tblProductOfferAddItem.insertRow(ProductOfferAddItem_Records);
        ProductOfferAddItem_Records++;
    }
    ProductOfferAddItem_Heading_Rows++;

    aCells = sHeading.split("|");
    ProductOfferAddItem_Cols = aCells.length;

    for (i = 0, iCol = 0; i < aCells.length; i++) {
        if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue;

        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = aCells[i];

        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 4) ? "20%" : "5%") : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    return objCell;
}

function ProductOfferAddItem_addItem(strItemID, strItemCode, strParticulars, strRate, strQty, strColorID, strColor, sSrID, sSrNo, sRowID, strFinish, strInnerQty,
    strMasterQty, strtotValue, strtotCarton, strCBM, strTotalCBM, strRemarks, strComposition, iStatus, strWeight, strUnit, strCompositionID, isColor,
    strVendorID, strVendor, strRateListTableContent, iRateRowCount, Image) {
    if (tblProductOfferAddItem == null) return;

    var i, iCol, iRow, sHTML, sAlign, iwidth, objRow, objCell, sRowID;

    iRow = ProductOfferAddItem_Records;
    objRow = tblProductOfferAddItem.insertRow(iRow);
    ProductOfferAddItem_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (strVendor == undefined) strVendor = '';
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ProductOfferAddItem_Heading_Rows);

    for (i = 0, iCol = 0; i < ProductOfferAddItem_Cols; i++) {
        if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue;

        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 1:  // SampleRequestID 
                var sOnClick, sAncVal;
                sOnClick = 'onclick=javascript:jsCallMasterForm("SRE","' + sSrID + '","","","")';
                sAncVal = sSrNo;
                if (sSrNo == '') {
                    sOnClick = 'onclick=javascript:ProductOfferAddItem_CreateSR("' + iRow + '")'; sAncVal = 'Create SR';
                }
                sHTML = "<a href='#' name='ancProductOfferAddItem_SrNo_" + (iRow) + "' id='ancProductOfferAddItem_SrNo_" + (iRow) + "' class='questions' "
                //                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? sOnClick : '') + " >" + sAncVal + "</a>";
                 + sOnClick + " >" + sAncVal + "</a>";

                break;
            case 2:  // Vendor
                sHTML = "";
                if (ProductOfferAddItem_Mode > 0 && iStatus == 0 && (POTypes < 10 || POTypes > 40) && GetValueByID('txtVendor', '') == '') {
                    sHTML = "<img id='imgProductOfferAddItem_Vendor_" + (iRow) + "' name='imgProductOfferAddItem_Vendor_" + (iRow) + "' style='cursor: pointer; visibility:" + (ProductOfferAddItem_ScreenType > 0 ? "visible" : "hidden") + ";' onclick=javaScript:jsOpenHelp('209','txtProductOfferAddItem_Vendor_" + (iRow) + "','hdProductOfferAddItem_VendorID_" + (iRow) + "','btnProductOfferAddItem_Vendor_" + (iRow) + "') alt='' src='" + jRootPath + "/sysImages/help.gif'  TabIndex='25' />";

                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                + " " + ((ProductOfferAddItem_ScreenType > 0) ? true : false) + ", 'imgProductOfferAddItem_Vendor_" + iRow + "', 'imgProductOfferAddItem_Vendor_" + iRow + "', ##SHOW##)";

                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//

                    sHTML += "<input type='text' name='txtProductOfferAddItem_Vendor_" + (iRow) + "' id='txtProductOfferAddItem_Vendor_" + (iRow) + "'  "
                        + " value='" + strVendor + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:70px;' />";
                }
                break;
            case 3:  // Item Code
                sHTML = "<a href=javaScript:jsCallMasterForm('SET','" + strItemID + "') name='ancProductOfferAddItem_ItemCode_" + (iRow) + "'  id='ancProductOfferAddItem_ItemCode_" + (iRow) + "' class='questions' >" + strItemCode + "</a>";
                break;
            case 4:  // Particulars
                sHTML = "<input type='text' name='txtProductOfferAddItem_Particulars_" + (iRow) + "' id='txtProductOfferAddItem_Particulars_" + (iRow) + "' "
                        + " value = '" + strParticulars + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";
                sHTML += "<img id='txtProductOfferAddItem_Image_" + (iRow) + "' name='txtProductOfferAddItem_Image_" + (iRow) + "' style='cursor: pointer; Width:100Px; Height:100Px;' alt='' src='" + jRootPath + "/Community/Images/" + (Image) + "'  TabIndex='25' />";   // By Anoop Rai
                break;
            case 5:  // ColorID 
                sHTML = "";
                if (ProductOfferAddItem_Mode > 0 && iStatus == 0 && isColor > 0) {
                    sHTML = "<img id='imgProductOfferAddItem_txtColor_" + (iRow) + "' name='imgProductOfferAddItem_txtColor_" + (iRow) + "' style='cursor: pointer; visibility:" + (ProductOfferAddItem_ScreenType > 0 ? "visible" : "hidden") + ";' onclick=javaScript:jsOpenHelp('781','txtProductOfferAddItem_txtColor_" + (iRow) + "','hdProductOfferAddItem_Colorid_" + (iRow) + "') alt='' src='" + jRootPath + "/sysImages/help.gif'  TabIndex='25' />";

                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                + " " + ((ProductOfferAddItem_ScreenType > 0) ? true : false) + ", 'imgProductOfferAddItem_txtColor_" + iRow + "', 'imgProductOfferAddItem_txtColor_" + iRow + "', ##SHOW##)";

                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                }
                sHTML += "<input type='text' name='txtProductOfferAddItem_txtColor_" + (iRow) + "' id='txtProductOfferAddItem_txtColor_" + (iRow) + "'  "
                        + " value='" + strColor + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:70px;' />";
                break;
            case 6:  // Rate

                sHTML = "";
                sHTML = "<input type='text' name='txtProductOfferAddItem_Rate_" + (iRow) + "' id='txtProductOfferAddItem_Rate_" + (iRow) + "'  "
                        + " value='" + strRate + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'   "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? 'onblur = ProductOfferAddItem_Calculate(1,' + iRow + ',this);' : ' readonly  ') + " onclick=javascript:ProductOfferAddItem_ShowHideRateList('" + sRowID + "','" + iRow + "')   />";

                if (!(ProductOfferAddItem_Mode > 0 && iStatus == 0 && ProductOfferAddItem_OfferPricing < 1)) {
                    sHTML += strTrans(strTrans(strRateListTableContent, "&#039;", "'"), "##ID##", sRowID);
                }
                break;
            case 7:  // Qty 
                sHTML = "<input type='text' name='txtProductOfferAddItem_Qty_" + (iRow) + "' id='txtProductOfferAddItem_Qty_" + (iRow) + "' "
                        + " value='" + strQty + "' class='InputNoBorder questext2' readonly style='background-color: transparent; text-align: right; width:99%;'   "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + "  onblur='ProductOfferAddItem_Calculate(4," + iRow + ",this);' />";
                break;
            case 8:  // Finish 
                sHTML = "<textarea name='txtProductOfferAddItem_Finish_" + (iRow) + "' id='txtProductOfferAddItem_Finish_" + (iRow) + "'   "
                        + " rows ='4' class='InputNoBorder questext2' readonly style='background-color: transparent; text-align: left; width:200px;'  "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + ">" + strFinish + "</textarea>";
                break;
            case 9:  // Inner Qty 
                sHTML = "<input type='text' name='txtProductOfferAddItem_InnerQty_" + (iRow) + "' id='txtProductOfferAddItem_InnerQty_" + (iRow) + "'  "
                        + " value='" + strInnerQty + "'  class='InputNoBorder questext2' readonly style='background-color: transparent; text-align: right; width:99%;'  "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " onblur='ProductOfferAddItem_Calculate(2," + iRow + ",this);' />";
                break;
            case 10:  // Master Qty 
                sHTML = "<input type='text' name='txtProductOfferAddItem_MasterQty_" + (iRow) + "' id='txtProductOfferAddItem_MasterQty_" + (iRow) + "'  "
                        + " value='" + strMasterQty + "'  class='InputNoBorder questext2' readonly style='background-color: transparent; text-align: right; width:99%;'  "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " onblur='ProductOfferAddItem_Calculate(2," + iRow + ",this);' />";
                break;
            case 11:  // Total Value 
                sHTML = "<input type='text' name='txtProductOfferAddItem_totValue_" + (iRow) + "' id='txtProductOfferAddItem_totValue_" + (iRow) + "'  "
                        + " value='" + strtotValue + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;' />";
                break;
            case 12:  // total Carton 
                sHTML = "<input type='text' name='txtProductOfferAddItem_totCarton_" + (iRow) + "' id='txtProductOfferAddItem_totCarton_" + (iRow) + "'  "
                        + " value='" + strtotCarton + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;' />";
                break;
            case 13:  // CBM 
                sHTML = "<input type='text' name='txtProductOfferAddItem_CBM_" + (iRow) + "' id='txtProductOfferAddItem_CBM_" + (iRow) + "' value='" + strCBM + "'   "
                        + " class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;'  "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " onblur='ProductOfferAddItem_Calculate(3," + iRow + ",this);' />";
                break;
            case 14:  // total CBM 
                sHTML = "<input type='text' name='txtProductOfferAddItem_totCBM_" + (iRow) + "' id='txtProductOfferAddItem_totCBM_" + (iRow) + "'  "
                        + " value='" + strTotalCBM + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;' />";
                break;
            case 15:  // Weight 
                var strToolTip;
                if (strUnit != "")
                    strToolTip = "title='header=[Unit &nbsp; " + "<sup class=ErrorMessage>" + "" + "</sup>] " + "body=[<span>" + strUnit + "</span>]'";

                sHTML = "<input type='text' name='txtProductOfferAddItem_Weight_" + (iRow) + "' id='txtProductOfferAddItem_Weight_" + (iRow) + "'  "
                        + " value='" + strWeight + "' " + strToolTip + " " + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " class='InputNoBorder questext2' style='background-color: transparent; text-align: right; width:99%;' />";
                break;
            case 16:  // Remarks 
                sHTML = "<textarea name='txtProductOfferAddItem_ItemRemarks_" + (iRow) + "' id='txtProductOfferAddItem_ItemRemarks_" + (iRow) + "'    "
                        + " rows = '4' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:200px;'   "
                        + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' readonly ') + " >" + strRemarks + "</textarea>";
                break;
            case 17:  // Composition 
                sHTML = "<input type='text' name='txtProductOfferAddItem_Composition_" + (iRow) + "' id='txtProductOfferAddItem_Composition_" + (iRow) + "'  "
                        + " value='" + strComposition + "' " + ((ProductOfferAddItem_Mode > 0 && iStatus == 0 && ProductOfferAddItem_ComposMode > 0) ? '' : ' readonly ') + " class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";
                if (ProductOfferAddItem_Mode > 0 && iStatus == 0 && ProductOfferAddItem_ComposMode < 1) {
                    sHTML += "<img id='imgHelpComposition_" + (iRow) + "' name='imgHelpComposition_" + (iRow) + "' style='cursor: pointer; visibility:" + (ProductOfferAddItem_ScreenType > 0 ? "visible" : "hidden") + ";' onclick=javaScript:jsOpenHelp('237','txtProductOfferAddItem_Composition_" + (iRow) + "','hdProductOfferAddItem_Composition_" + (iRow) + "') alt='' src='" + jRootPath + "/sysImages/help.gif'  TabIndex='25' />";
                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                    + " " + ((ProductOfferAddItem_ScreenType > 0) ? true : false) + ", 'imgHelpComposition_" + iRow + "', 'imgHelpComposition_" + iRow + "', ##SHOW##)";

                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                }
                break;
            case 18:  // Remove 
                sHTML = "<input type='checkbox' name='chkProductOfferAddItem_Remove_" + (iRow) + "' id = 'chkProductOfferAddItem_Remove_" + (iRow) + "'  "
                        + " value='" + ((sRowID == '') ? '' : sRowID) + '|' + strItemCode + "' " + ((ProductOfferAddItem_Mode > 0 && iStatus == 0) ? '' : ' disabled ') + "/>";
                break;
            default: // Sr No
                sHTML = "<span class='questext2'>" + (iRow - ProductOfferAddItem_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<br/><input type='hidden' name='hdProductOfferAddItem_ItemID_" + (iRow) + "' id='hdProductOfferAddItem_ItemID_" + (iRow) + "'  "
                            + " value='" + strItemID + "' />"
                        + "<input type='hidden' name='hdProductOfferAddItem_POItemDtl_" + (iRow) + "' id='hdProductOfferAddItem_POItemDtl_" + (iRow) + "'  "
                            + " value='" + sRowID + "' />"
                        + "<input type='hidden' name='hdProductOfferAddItem_Colorid_" + (iRow) + "' id='hdProductOfferAddItem_Colorid_" + (iRow) + "'  "
                            + " value='" + strColorID + "'/>"
                        + "<input type='hidden' name='hdProductOfferAddItem_SrID_" + (iRow) + "' id='hdProductOfferAddItem_SrID_" + (iRow) + "' value='" + sSrID + "' />"
                        + "<input type='hidden' name='hdProductOfferAddItem_IsColor_" + (iRow) + "' id='hdProductOfferAddItem_IsColor_" + (iRow) + "' value='" + isColor + "' />"
                        + "<input type='hidden' name='hdProductOfferAddItem_VendorID_" + (iRow) + "' id='hdProductOfferAddItem_VendorID_" + (iRow) + "' value='" + strVendorID + "' />"
                        + "<input type='hidden' id ='hdProductOfferAddItem_Composition_" + (iRow) + "' name='hdProductOfferAddItem_Composition_" + (iRow) + "' value='" + strCompositionID + "' /> "
                        + "<input type='hidden' id ='hdProductOfferAddItem_RateList_" + (iRow) + "' name='hdProductOfferAddItem_RateList_" + (iRow) + "' value='" + iRateRowCount + "' /> "
                        + "<input type='button' id ='btnProductOfferAddItem_SR_" + (iRow) + "' name='btnProductOfferAddItem_SR_" + (iRow) + "' style='visibility:hidden;' onclick='javaScript:ProductOfferAddItem_GenerateSR(" + (iRow) + ")'/> "
                        + "<input type='button' id ='btnProductOfferAddItem_Vendor_" + (iRow) + "' name='btnProductOfferAddItem_Vendor_" + (iRow) + "' style='visibility:hidden;' onclick='javaScript:ProductOfferAddItem_GetSR(" + (iRow) + ")'/> ";
                break;
        } // switch
        objCell.innerHTML = sHTML;
        objCell.nowrap;
        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 4) ? "20%" : "5%") : "1%");
        sAlign = ((i == 1) ? "left" : "center");
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }    // for
    objRow.setAttribute("onclick", "ProductOfferAddItem_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================
function ProductOfferAddItem_DeleteRow(iIndex) {
    if (iIndex > ProductOfferAddItem_Records) return;
    tblProductOfferAddItem.deleteRow(iIndex);
}
// ============= Form Functionality ===============================================================
// ============= Swap Rows =====================================================================
function ProductOfferAddItem_SwapRow(i, j) {

    SwapValueByID('ancProductOfferAddItem_ItemCode', 'html', i, j);
    SwapValueByID('txtProductOfferAddItem_Particulars', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Rate', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Qty', '', i, j);

    SwapValueByID('txtProductOfferAddItem_txtColor', '', i, j);

    SwapValueByID('ancProductOfferAddItem_SrNo', 'html', i, j);
    SwapAttributeByID('ancProductOfferAddItem_SrNo', 'anc', 'onClick', i, j);

    SwapValueByID('txtProductOfferAddItem_Finish', '', i, j);
    SwapValueByID('txtProductOfferAddItem_InnerQty', '', i, j);

    SwapValueByID('txtProductOfferAddItem_MasterQty', '', i, j);
    SwapValueByID('txtProductOfferAddItem_totValue', '', i, j);
    SwapValueByID('txtProductOfferAddItem_totCarton', '', i, j);
    SwapValueByID('txtProductOfferAddItem_CBM', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Weight', '', i, j);

    SwapValueByID('txtProductOfferAddItem_totCBM', '', i, j);
    SwapValueByID('txtProductOfferAddItem_ItemRemarks', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Composition', '', i, j);
    SwapValueByID('chkProductOfferAddItem_Remove', 'chk', i, j);

    SwapValueByID('chkProductOfferAddItem_Remove', '', i, j);

    SwapValueByID('hdProductOfferAddItem_ItemID', '', i, j);
    SwapValueByID('hdProductOfferAddItem_POItemDtl', '', i, j);
    SwapValueByID('hdProductOfferAddItem_Colorid', '', i, j);
    SwapValueByID('hdProductOfferAddItem_SrID', '', i, j);
    SwapValueByID('hdProductOfferAddItem_IsColor', '', i, j);

    SwapValueByID('hdProductOfferAddItem_Composition', '', i, j);
    SwapValueByID('txtProductOfferAddItem_Composition', '', i, j);

    SwapValueByID('txtProductOfferAddItem_Vendor', '', i, j);
    SwapValueByID('hdProductOfferAddItem_VendorID', '', i, j);
}

// ============= Save Item =====================================================================
function ProductOfferAddItem_Save() {
    var i, str = '', strFldSep = "!~|", sID, aVal;
    var strPrice = '', strFldSepPrice = "!~|";

    for (i = ProductOfferAddItem_Heading_Rows; i < ProductOfferAddItem_Records; i++) {

        sID = GetValueByID('hdProductOfferAddItem_Colorid_' + i, '');
        aVal = sID.split('|');
        if (aVal.length > 1) {
            SetValueByID('hdProductOfferAddItem_Colorid_' + i, '', allTrim(aVal[1]));
        }

        str += (IsBlank(str) ? "" : "|~!")
                    + GetValueByID('hdProductOfferAddItem_ItemID_' + i)
                    + strFldSep + GetValueByID('ancProductOfferAddItem_ItemCode_' + i, 'html')
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Particulars_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Rate_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Qty_' + i)
                    + strFldSep + GetValueByID('hdProductOfferAddItem_Colorid_' + i)
                    + strFldSep + GetValueByID('hdProductOfferAddItem_SrID_' + i)
                    + strFldSep + GetValueByID('chkProductOfferAddItem_Remove_' + i, 'nchk')
                    + strFldSep + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Finish_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_InnerQty_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_MasterQty_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_totValue_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_totCarton_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_CBM_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_totCBM_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_ItemRemarks_' + i)
                    + strFldSep + GetValueByID('hdProductOfferAddItem_Composition_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Composition_' + i)
                    + strFldSep + GetValueByID('hdProductOfferAddItem_IsColor_' + i)
                    + strFldSep + GetValueByID('txtProductOfferAddItem_Weight_' + i)
                    + strFldSep + GetValueByID('hdProductOfferAddItem_VendorID_' + i)
                    + strFldSep + ProductOfferAddItem_GetPriceList_Save(i);
      
    }
    SetValueByID('hdItemDtl', '', str);
    return true;
}

// ============= Add Item =====================================================================
function AddFromItem(ItemID_colorID) {
    var strMsg = '', CompanyID = '', CustomerID = '', VendorID = '';

    if (AjaxObj == null) return;

    var xarr = ItemID_colorID.split('|');
    if (GetObjectByID('hdCompanyID') != null) CompanyID = GetValueByID('hdCompanyID', '');
    if (GetObjectByID('hdCustomerID') != null) CustomerID = GetValueByID('hdCustomerID', '');
    if (GetObjectByID('hdVendorID') != null) VendorID = GetValueByID('hdVendorID', '');


    for (i = ProductOfferAddItem_Heading_Rows; i < ProductOfferAddItem_Records; i++) {
        // Validate Duplicacy

        if (allTrim(GetValueByID('hdProductOfferAddItem_ItemID_' + i)) == allTrim(xarr[0]) && allTrim(GetValueByID('hdProductOfferAddItem_Colorid_' + i)) == allTrim(xarr[1])) {
            ProductOfferAddItem_SetIndex(i);
            return;
        }
    }
    strMsg = ProductOfferEntry.AddSelectedItem(xarr[0], xarr[1], CompanyID, CustomerID, VendorID).value;
    eval(strMsg);
    ProductOfferAddItem_SetIndex(ProductOfferAddItem_Records - 1);
}

// ============= Color Selected =====================================================================
function ColorMatrix_HelpSelected(Lindex) {
    var i, sID, sDs, aVal;

    sID = GetValueByID('hdProductOfferAddItem_Colorid_' + Lindex, '');

    if (IsBlank(sID)) return;

    aVal = sID.split('|');
    if (aVal.length < 2) return;

    SetValueByID('hdProductOfferAddItem_Colorid_' + Lindex, '', allTrim(aVal[1]));
}

// ============= Delete Rows =====================================================================
function ProductOfferAddItem_ItemDelete() {
    var jRemove, retVal;
    var j, str = '';
    retVal = false;

    for (j = ProductOfferAddItem_Heading_Rows; j < ProductOfferAddItem_Records; j++) {
        jRemove = GetValueByID('chkProductOfferAddItem_Remove_' + j, 'chk');
        if (jRemove && GetValueByID('chkProductOfferAddItem_Remove_' + j, '').substr(0, 3) != 'New') {
            retVal = true;
            str += (IsBlank(str) ? "" : "|~!")
                 + GetValueByID('chkProductOfferAddItem_Remove_' + j, '');
        }
        if (jRemove && GetValueByID('chkProductOfferAddItem_Remove_' + j, '').substr(0, 3) == 'New') {
            ProductOfferAddItem_RemoveItem(j);
            j = j - 1;
            ProductOfferAddItem_Records = ProductOfferAddItem_Records - 1;
        }
    }
    SetValueByID('hdItemDtl', '', str);
    return retVal;
}

function ProductOfferAddItem_RemoveItem(iListIndex) {
    var iRow;
    var i;

    for (i = iListIndex; i < ProductOfferAddItem_Records - 1; i++) {
        ProductOfferAddItem_SwapRow(i, i + 1);
    }
    ProductOfferAddItem_DeleteRow(ProductOfferAddItem_Records - 1);
}

// ============= Create SR =====================================================================
function ProductOfferAddItem_CreateSR(index) {
    var sCustomerID = '', sVendorID = '', sTeamID = '';
    sCustomerID = GetValueByID('hdCustomerID', '');
    sVendorID = GetValueByID('hdProductOfferAddItem_VendorID_' + index, '');
    sTeamID = GetValueByID('hdTeamID', '');

    if (sCustomerID == '' || sTeamID == '') {
        alert('Please specify the Customer and Team');
        return;
    }
    if (sVendorID == '') {
        javaScript: jsOpenHelp('209', 'txtProductOfferAddItem_Vendor_' + index, 'hdProductOfferAddItem_VendorID_' + index, 'btnProductOfferAddItem_SR_' + index);
    }
    else {
        ProductOfferAddItem_GenerateSR(index);
    }
}

function ProductOfferAddItem_GetSR(index) {
    var sItemID = '', sCustomerID = '', sVendorID = '', strMsg = '';
    sCustomerID = GetValueByID('hdCustomerID', '');
    sItemID = GetValueByID('hdProductOfferAddItem_ItemID_' + index);
    sVendorID = GetValueByID('hdProductOfferAddItem_VendorID_' + index, '');

    strMsg = ProductOfferEntry.GetSampleRequestID(sCustomerID, sVendorID, sItemID).value;

    if (strMsg == '' || strMsg == null) {
        SetValueByID('hdProductOfferAddItem_SrID_' + index, '', '');
        SetValueByID('ancProductOfferAddItem_SrNo_' + index, 'html', 'Create SR');
        GetObjectByID('ancProductOfferAddItem_SrNo_' + index).onclick = function () { javascript: ProductOfferAddItem_CreateSR(index); };
    }
    else {
        var arrNo = strMsg.split('|');

        SetValueByID('hdProductOfferAddItem_SrID_' + index, '', arrNo[0]);
        SetValueByID('ancProductOfferAddItem_SrNo_' + index, 'html', arrNo[1]);
        GetObjectByID('ancProductOfferAddItem_SrNo_' + index).onclick = function () { jsCallMasterForm("SRE", arrNo[0], "", "", ""); };

    }
}

function ProductOfferAddItem_GenerateSR(index) {
    var sItemID, sItemCode, sParticulars, strMsg = '', sCompanyID = '', sCustomerID = '', sDepartmentID = '', sBuyerID = '', sVendorID = '', sSeasonID = '', sMRTeamID = '', sTeamID = '', sColorID = '', sPaymentTermID = '', sPriceTermID = '', sCurrencyID = '', sICBM = '', sIWeight = '', sInnerQty = '', sMasterQty = '', sPrice = '';
    sCompanyID = GetValueByID('hdCompanyID', '');
    sCustomerID = GetValueByID('hdCustomerID', '');
    sDepartmentID = GetValueByID('hdDepartmentID', '');
    sBuyerID = GetValueByID('hdBuyerID', '');
    sVendorID = GetValueByID('hdProductOfferAddItem_VendorID_' + index, '');
    sSeasonID = GetValueByID('hdSeasonID', '');
    sMRTeamID = GetValueByID('hdMRTeamID', '');
    sTeamID = GetValueByID('hdTeamID', '');
    sPaymentTermID = GetValueByID('hdPaymentTermID', '');
    sPriceTermID = GetValueByID('hdPriceID', '');
    sCurrencyID = GetValueByID('hdCurrencyID', '');

    if (sVendorID == '') {
        return;
    }

    sItemID = GetValueByID('hdProductOfferAddItem_ItemID_' + index);
    sItemCode = GetValueByID('ancProductOfferAddItem_ItemCode_' + index, 'html');
    sParticulars = GetValueByID('txtProductOfferAddItem_Particulars_' + index);
    sColorID = GetValueByID('hdProductOfferAddItem_Colorid_' + index);
    sICBM = GetValueByID('txtProductOfferAddItem_CBM_' + index);
    sIWeight = GetValueByID('txtProductOfferAddItem_Weight_' + index);
    sInnerQty = GetValueByID('txtProductOfferAddItem_InnerQty_' + index);
    sMasterQty = GetValueByID('txtProductOfferAddItem_MasterQty_' + index);
    sPrice = GetValueByID('txtProductOfferAddItem_Rate_' + index);

    if (sItemCode == null) { return; }
    strMsg = ProductOfferEntry.AddSampleRequest(sCompanyID, sCustomerID, sDepartmentID, sBuyerID, sVendorID, sSeasonID, sMRTeamID, sTeamID, sItemID, sItemCode, sParticulars, sPaymentTermID, sPriceTermID, sCurrencyID, sICBM, sIWeight, sInnerQty, sMasterQty, sColorID, sPrice, POTypes).value;

    if (strMsg == '' || strMsg == null) return;
    var arrNo = strMsg.split('|');

    SetValueByID('hdProductOfferAddItem_SrID_' + index, '', arrNo[0]);
    SetValueByID('ancProductOfferAddItem_SrNo_' + index, 'html', arrNo[1]);
    GetObjectByID('ancProductOfferAddItem_SrNo_' + index).onclick = function () { jsCallMasterForm("SRE", arrNo[0], "", "", ""); };
}

// ============= Calculate =====================================================================
function ProductOfferAddItem_Calculate(Opt, Lindex, objTxt) {
    var src1, src2, src3;
    src2 = GetValueByID('txtProductOfferAddItem_Qty_' + Lindex, '');

    checkMoney(objTxt, 0);
    switch (Opt) {
        case 1:  // Total Value
            src1 = GetValueByID('txtProductOfferAddItem_Rate_' + Lindex, '');
            SetValueByID('txtProductOfferAddItem_totValue_' + Lindex, '', (src1 * src2));
            break;

        case 2:  // Total Carton
            src1 = GetValueByID('txtProductOfferAddItem_MasterQty_' + Lindex, '');
            src3 = GetValueByID('txtProductOfferAddItem_InnerQty_' + Lindex, '');

            SetValueByID('txtProductOfferAddItem_MasterQty_' + Lindex, '', (src1 > 0 ? src1 : 1));
            SetValueByID('txtProductOfferAddItem_InnerQty_' + Lindex, '', (src3 > 0 ? src3 : 1));

            SetValueByID('txtProductOfferAddItem_totCarton_' + Lindex, '', Math.ceil(src2 / src1));
            break;

        case 3:  // Total CBM
            src1 = GetValueByID('txtProductOfferAddItem_CBM_' + Lindex, '');
            SetValueByID('txtProductOfferAddItem_totCBM_' + Lindex, '', (src1 * src2));
            break;

        case 4:  // 
            SetValueByID('txtProductOfferAddItem_totValue_' + Lindex, '', (GetValueByID('txtProductOfferAddItem_Rate_' + Lindex, '') * GetValueByID('txtProductOfferAddItem_Qty_' + Lindex, '')));
            SetValueByID('txtProductOfferAddItem_totCarton_' + Lindex, '', Math.ceil(GetValueByID('txtProductOfferAddItem_Qty_' + Lindex, '') / GetValueByID('txtProductOfferAddItem_MasterQty_' + Lindex, '')));
            SetValueByID('txtProductOfferAddItem_totCBM_' + Lindex, '', (GetValueByID('txtProductOfferAddItem_CBM_' + Lindex, '') * GetValueByID('txtProductOfferAddItem_Qty_' + Lindex, '')));
            break;
    } // switch
}

// =======================Quotation Sheet=========================================================

function ProductOfferAddItem_OpenQuotationSheet(sType, sParam1, sParam2, sParam3, sParam4, sParam5, sSrCount) {
    if (sSrCount > 0) {
        javascript: jsCallMasterForm(sType, sParam1, sParam2, sParam3, sParam4, sParam5);
    }
    else { alert('Atleast One Item with Sample Request is Required!!!'); }
}
// ================================================================================================

// =======================Price List =============================================================

function ProductOfferAddItem_ShowHideRateList(sRowID, index) {
    var sVal = (allTrim(GetAttributeByID('ProductOfferAddPrice_Table_' + (sRowID), '', 'display')) == "" ? "none" : "");
    var chkValue, chkDefault, strRowID, iIsInclude = 0, iIsDefault = 0, strTemp = '';
    ProductOfferAddItem_CurrentIndex = index;

    if (sVal == '') {
        for (i = ProductOfferAddItem_Heading_Rows; i < ProductOfferAddItem_Records; i++) {
            if (i != ProductOfferAddItem_CurrentIndex) {
                strRowID = GetValueByID('hdProductOfferAddItem_POItemDtl_' + i);

                strTemp = allTrim(GetAttributeByID('ProductOfferAddPrice_Table_' + (strRowID), '', 'display'));

                if (strTemp == '') {

                    for (j = 0; j < getInteger(GetValueByID('hdProductOfferAddItem_RateList_' + ProductOfferAddItem_CurrentIndex)); j++) {
                      
                            chkValue = GetValueByID('chkProductOfferAddPrice_Include_' + strRowID + '_' + j, 'chk');
                            chkDefault = GetValueByID('optProductOfferAddPrice_Default_' + strRowID + '_' + j, 'chk');

                            if (chkValue) iIsInclude++;
                            if (chkDefault) iIsDefault++;
                      
                    }
                    if (iIsDefault < 1 && iIsInclude > 0) {
                        alert('One record should be as default !!!');
                        return;
                    }
                }

                SetAttributeByID('ProductOfferAddPrice_Table_' + (strRowID), '', 'display', 'none');
            }
        }
    }
    else {
        for (j = 0; j < getInteger(GetValueByID('hdProductOfferAddItem_RateList_' + ProductOfferAddItem_CurrentIndex)); j++) {
            if (i != ProductOfferAddItem_CurrentIndex) {
                chkValue = GetValueByID('chkProductOfferAddPrice_Include_' + sRowID + '_' + j, 'chk');
                chkDefault = GetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + j, 'chk');

                if (chkValue) iIsInclude++;
                if (chkDefault) iIsDefault++;
            }
        }
        if (iIsDefault < 1 && iIsInclude > 0) {
            alert('One record should be as default !!!');
            return;
        }
    }

    SetAttributeByID('ProductOfferAddPrice_Table_' + (sRowID), '', 'display', sVal);    

    for (j = 0; j < getInteger(GetValueByID('hdProductOfferAddItem_RateList_' + ProductOfferAddItem_CurrentIndex)); j++) {
        //sRowID = GetValueByID('hdProductOfferAddItem_POItemDtl_' + ProductOfferAddItem_CurrentIndex);        
        chkValue = GetValueByID('chkProductOfferAddPrice_Include_' + sRowID + '_' + j, 'chk');
        if (!chkValue) SetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + j, 'chk', 0);
        SetAttributeByID('optProductOfferAddPrice_Default_' + sRowID + '_' + j, '', 'disabled', !chkValue);
    }
}

function ProductOfferAddItem_SetValue(jIdx) {
    var sRowID, optValue, chkValue;

    sRowID = GetValueByID('hdProductOfferAddItem_POItemDtl_' + ProductOfferAddItem_ListIndex);
    optValue = GetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, 'chk');
    chkValue = GetValueByID('chkProductOfferAddPrice_Include_' + sRowID + '_' + jIdx, 'chk');

    if (optValue && chkValue) {
        SetValueByID('txtProductOfferAddItem_Rate_' + ProductOfferAddItem_ListIndex, '', GetValueByID('hdProductOfferAddPrice_Price_' + sRowID + '_' + jIdx));
        ProductOfferAddItem_Calculate(1, ProductOfferAddItem_ListIndex, GetValueByID('txtProductOfferAddItem_Rate_' + ProductOfferAddItem_ListIndex));
        SetValueByID('txtProductOfferAddItem_Qty_' + ProductOfferAddItem_ListIndex, '', GetValueByID('hdProductOfferAddPrice_Qty_' + sRowID + '_' + jIdx));
        ProductOfferAddItem_Calculate(4, ProductOfferAddItem_ListIndex, GetValueByID('txtProductOfferAddItem_Qty_' + ProductOfferAddItem_ListIndex));
    }

    if (!chkValue) SetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, 'chk', 0);
    SetAttributeByID('optProductOfferAddPrice_Default_' + sRowID + '_' + jIdx, '', 'disabled', !chkValue);
}

function ProductOfferAddItem_GetPriceList_Save(i) {
    var strVal = '', strPrice = '', strFldSepPrice = ')COL(';
    var iIsDefault = 0, iIsInclude = 0;

    for (j = 0; j < getInteger(GetValueByID('hdProductOfferAddItem_RateList_' + i)); j++) {
        if (!GetValueByID('chkProductOfferAddPrice_Include_' + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i) + '_' + j, 'chk')) continue;
        strPrice += (IsBlank(strPrice) ? "" : ")ROW(")
                    + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i)
                    + strFldSepPrice + GetValueByID('hdProductOfferAddItem_SrID_' + i)
                    + strFldSepPrice + GetValueByID('hdProductOfferAddPrice_SellingPriceID_' + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i) + '_' + j)
                    + strFldSepPrice + GetValueByID('optProductOfferAddPrice_Default_' + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i) + '_' + j, 'nchk');

        iIsInclude++;
        if (GetValueByID('optProductOfferAddPrice_Default_' + GetValueByID('hdProductOfferAddItem_POItemDtl_' + i) + '_' + j, 'chk')) iIsDefault++; ;
    }
    return strPrice;
}

function ProductOfferAddItem_SetArrayValueByID(sObj, sType, sValue, iLength, EnabledOnly) {
    SetArrayValueByID(sObj, sType, sValue, iLength, EnabledOnly);
    ProductOfferAddItem_SetoptProductOffer();
}

function ProductOfferAddItem_SetoptProductOffer() {

    var sRowID, chkValue;
    sRowID = GetValueByID('hdProductOfferAddItem_POItemDtl_' + ProductOfferAddItem_CurrentIndex);
    chkValue = GetValueByID('chkProductOfferAddPrice_IncludeAll_' + sRowID, 'chk');

    for (j = 0; j < getInteger(GetValueByID('hdProductOfferAddItem_RateList_' + ProductOfferAddItem_CurrentIndex)); j++) {
        
        if (!chkValue) SetValueByID('optProductOfferAddPrice_Default_' + sRowID + '_' + j, 'chk', false);
        SetAttributeByID('optProductOfferAddPrice_Default_' + sRowID + '_' + j, '', 'disabled', !chkValue);
    }
}
function Item_HelpSelected() {
    var strIDs, strMsg = '', CompanyID = '', CustomerID = '', VendorID = '';
    var arr,strarr;


    // var sActDescr = GetValueByID('hdNewItemDesc');
    strIDs = GetValueByID('hdNewItemID');
    var str = GetValueByID('hdDuplicate');
    strarr = strIDs.split("|");
    var n = str.indexOf(strarr[0]);
    if (n > 0) {
        alert("Duplicae item please select another");
         return false;
     }
     else {
         str = "__" + strarr[0] + "__" 
         SetValueByID('hdDuplicate', '', str);
     }
     AddFromItem(strIDs)


}
// ================================================================================================
