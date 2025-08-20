// ============= Constants ========================================================================
//------ Constants ------//
var tblProductPOAddItem = null;
var ProductPOAddItem_Cols = 0;
var ProductPOAddItem_Heading_Rows = 0;
var ProductPOAddItem_Records = 0;
var ProductPOAddItem_ListIndex = -1;
var ProductPOAddItem_Mode = 0;
var ProductPOAddItem_ComposMode = 0;
var ProductPOAddItem_ScreenType = 0;
var ProductPOAddItem_POPricing = 0;
var ProductPOAddItem_CurrentIndex = 0;
var POTypes = '';
var IsMrp = '';
var IsCommercial = '';
var IsshipCD = '';
IsSetCode = '';
IsQtPerSet = '';
var POAdvanceMode_GMAX = 0;


function ProductPOAddItem_setVars(iMode, iScreenType, iCompos, sPOTypes, iPOPricing, IsMRPEnabled, blnShowCommercialInfo, IsSetCodeEnable, IsQtPerSetEnable,
strDelDateCap, strCDateCap, strShipCap, strExDateCap, ISShipConD, IsPOAdvanceMode_GMAX) {
    var sHeading = "",hDDelCal ="", hDExCal="",hDcDel="",hdShipDate="";
    ProductPOAddItem_Mode = iMode;
    ProductPOAddItem_ScreenType = iScreenType;
    ProductPOAddItem_ComposMode = iCompos;
    ProductPOAddItem_POPricing = iPOPricing;
    tblProductPOAddItem = GetObjectByID('ProductPOAddItem_Table');
    POTypes = sPOTypes;
    IsMrp = IsMRPEnabled;
    IsCommercial = blnShowCommercialInfo;
    IsSetCode = IsSetCodeEnable;
    IsQtPerSet = IsQtPerSetEnable;
    IsshipCD = ISShipConD;
    //Maintan GMAX Customization and AdavnceMode---By DK---1AUG15
    POAdvanceMode_GMAX = IsPOAdvanceMode_GMAX;
    hDDelCal = JSGetC1DateTextHTML('txthdr_DeliveryDate', 'txthdr_DeliveryDate', '', 0, true, '', '', '', 'OnDelDateChange();'); //For DelieveryDate
    hDExCal = JSGetC1DateTextHTML('txthdr_ExFactoryDate', 'txthdr_ExFactoryDate', '', 0, true, '', '', '', 'OnExDateChange()'); //For Ex FactoryDate
    hDcDel = JSGetC1DateTextHTML('txthdr_CDeliveryDate', 'txthdr_CDeliveryDate', '', 0, true, '', '', '', 'OnCDateChange();'); //For Confirm Delivery Date
    hdShipDate = JSGetC1DateTextHTML('txthdr_ShipDate', 'txthdr_ShipDate', '', 0, true, '', '', '', 'OnShipDateChange();'); //For Confirm Delivery Date
    
    sHeading = strHeading = "SR<br/>No.|Status|Set Code"
            + "|Item Code|SKU No.|Particular|Quantity PerSet"
            + "|Quantity Ordered|Price|Amount|Shipped Qty|Ship Via"
            + "|<input type='checkbox' name='chkAll' id ='chkAll' onclick='checkall(this);'/>"
            + "|"+ strDelDateCap +"<br/>" + hDDelCal + ""
            + "|" + strCDateCap + "<br/>" + hDcDel + ""
            + "|" + strExDateCap + "<br/>" + hDExCal + ""
            + "|" + strShipCap + "<br/>" + hdShipDate + ""
            + "|CBM|Weight|MRP|TnA|Remove"
    ProductPOAddItem_putHeading(sHeading, IsMRPEnabled, blnShowCommercialInfo, ISShipConD);
    // -----------------------------------------------------------------
}
// ================================================================================================
// ============= INTERNAL =========================================================================
function ProductPOAddItem_SetIndex(iNewIndex) {
    if (iNewIndex >= ProductPOAddItem_Records) return;
    if (iNewIndex == ProductPOAddItem_ListIndex) return;
    ProductPOAddItem_ListIndex = iNewIndex;
    jsTableSelectRow(tblProductPOAddItem, iNewIndex, ProductPOAddItem_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ProductPOAddItem_putHeading(sHeading, IsMRPEnabled, blnShowCommercialInfo, ISShipConD) {
    if (tblProductPOAddItem == null) return;

    var i, iCol, iwidth, objRow, objCell, aCells;

    objRow = tblProductPOAddItem.rows[0];
    if (objRow == undefined) {
        objRow = tblProductPOAddItem.insertRow(ProductPOAddItem_Records);
        ProductPOAddItem_Records++;
    }
    ProductPOAddItem_Heading_Rows++;

    aCells = sHeading.split("|");
    ProductPOAddItem_Cols = aCells.length;
    for (i = 0, iCol = 0; i < aCells.length; i++) {
       // if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue;

        if (i == 3)
            objCell.style.display = ((IsSetCode == "True") ? "" : "none"); // For Set Code
        if (i == 7)
            objCell.style.display = ((IsQtPerSet == "True") ? "" : "none"); // For Quantity Per Set
        if (i == 9)
            objCell.style.display = ((IsCommercial == "True") ? "" : "none"); // For Commercial Info Price
        if (i == 10)
            objCell.style.display = ((IsCommercial == "True") ? "" : "none"); // For Commercial Info Amount
        if (i == 20)
            objCell.style.display = ((IsMrp == "True") ? "" : "none"); // For Mrp
        if (i == 15)
            objCell.style.display = ((IsshipCD == "True") ? "" : "none"); // For Confirm Delivery Date
        if (i == 17)
            objCell.style.display = ((IsshipCD == "True") ? "" : "none"); // For Shipment Target Date

        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = aCells[i];

        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 5) ? "20%" : "5%") : "1%");


        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    return objCell;
}
//For Add Print Item on Page 
function ProductPOAddItem_addItem(strProwID, strItemID, strItemCode, strParticulars, strImage, strQty, strQtyOrdered, strRatePrice, strAmount, strsQty, strsvia, strDeliDate,
    strCbm, strWeight, strMrp, strTna, strStatus, strIcon, strComment, strImgTna, strImgPoTna, chkValue, strUnit, strToolTip, strToolTipDiv, strUnitID,strSkuno, strExFactoryDate,
    strCDelDate, strShipDate,strIntroby,IntRowSpam,blnSrShow,sSizeGroupID,ColorStr,IsSetFlag) {
    if (tblProductPOAddItem == null) return;
    var i, iCol, iRow, sHTML, sAlign, iwidth, objRow, objCell, sRowID, strVal;
    strToolTip = ''; 
    iRow = ProductPOAddItem_Records;
    objRow = tblProductPOAddItem.insertRow(iRow);
    ProductPOAddItem_Records++;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    // if (strVendor == undefined) strVendor = ''; //cOM BY nIRAJ
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (iRow - ProductPOAddItem_Heading_Rows);

    strVal = '';
    if (blnSrShow != 1) {
        ProductPOAddItem_Cols = 5;
    }
    else { ProductPOAddItem_Cols = 22; }
    for (i = 0, iCol = 0; i < ProductPOAddItem_Cols; i++) {
        //if ((i == 2) && (GetValueByID('txtVendor', '') != '' || POTypes > 10 && POTypes < 40)) continue; //cOM BY nIRAJ
        var StrstatusArr, StrIconArr, StrCommnetArr, StrItemIDArr, StrMrpArr, StrTnaArr, strImgPoTnaArr
        objCell = objRow.insertCell(iCol++);
        if (blnSrShow == 1) {
            switch (i) {
                case 0: //Sr. No.
                    if (blnSrShow == 1) {
                        objCell.setAttribute("rowspan", IntRowSpam)
                        var strSrNO = parseInt(GetValueByID('hdSrNo_' + (iRow - 1)));
                        if (isNaN(strSrNO) == true) { strSrNO = 0; }
                        sHTML = "<span class='questext2'>" + (strSrNO + 1) + ".&nbsp;</span>";
                        //sHTML = sHTML + "<input type='hidden' id='hdSrNo_" + (iRow) + "' name='hdSrNo_" + (iRow) + "' value='" + (iRow - ProductPOAddItem_Heading_Rows + 1) + "' />"; // For Sr No Manage
                        sHTML = sHTML + "<input type='hidden' id='hdSrNo_" + (iRow) + "' name='hdSrNo_" + (iRow) + "' value='" + (strSrNO + 1) + "' />"; // For Sr No Manage
                        sHTML = sHTML + "<input type='hidden' id='hdpRowId_" + (iRow) + "' name='hdpRowId_" + (iRow) + "' value='" + strProwID + "' />"; // For PRowID
                        sHTML = sHTML + "<input type='hidden' id='hdIntroby" + (iRow) + "' name='hdIntroby" + (iRow) + "' value='" + strIntroby + "' />"; // For IntroBy
                        sHTML = sHTML + "<input type='hidden' id='hdIsItemSet" + (iRow) + "' name='hdIsItemSet" + (iRow) + "' value='0' />"; // For ItemSet
                        sHTML = sHTML + "<input type='hidden' id='hdColorIDStr_" + (iRow) + "' name='hdColorIDStr_" + (iRow) + "' value='" + ColorStr + "' />"; // For ItemSet
                        sHTML = sHTML + "<input type='hidden' id='hdSizeGroupIDStr_" + (iRow) + "' name='hdSizeGroupIDStr_" + (iRow) + "' value='" + sSizeGroupID + "' />"; // For ItemSet
                        sHTML = sHTML + "<input type='hidden' id='hdIsSetFlag_" + (iRow) + "' name='hdIsSetFlag_" + (iRow) + "' value='" + IsSetFlag + "' />"; // Is Set Flag

                    }
                    break;
                case 1:  // Status
                    
                    if (blnSrShow == 1) {
                        if (strStatus == "" && strIcon == "" && strComment=="") { objCell.setAttribute("rowspan", IntRowSpam); }
                        if (strStatus != "") {
                            objCell.setAttribute("rowspan", IntRowSpam);
                            StrstatusArr = strStatus.split("~");
                            if (StrstatusArr.length >= 2) {
                                sHTML = "<img id='imgHotStatus_Image_" + (iRow) + "' name='imgHotStatus_Image_" + (iRow) + "' style='cursor: pointer; visibility:visible;',alt='' src='" + StrstatusArr[0] + "' onclick='" + StrstatusArr[1] + "' />";
                            }
                            else {
                                sHTML = ""
                            }
                        }
                        else {

                            sHTML = ""
                        }

                        // For Icon

                        if (strIcon != "") {
                            StrIconArr = strIcon.split("~");
                            objCell.setAttribute("rowspan", IntRowSpam);
                            if (StrIconArr.length >= 2) {
                                sHTML = sHTML + "<img id='imgIcon_Image_" + (iRow) + "' name='imgIcon_Image_" + (iRow) + "' style='cursor: pointer; visibility:visible;',alt='" + StrIconArr[0] + "' src='" + StrIconArr[1] + "' title='" + StrIconArr[0] + "' />";
                            }
                            else {
                                sHTML = ""
                            }
                        }
                        else {

                            sHTML = ""
                        }

                        // For Comment

                        if (strComment != "") {
                            StrCommnetArr = strComment.split("~");
                            objCell.setAttribute("rowspan", IntRowSpam);
                            if (StrCommnetArr.length >= 3) {
                                sHTML = sHTML + "<img id='imgComment_Image_" + (iRow) + "' name='imgComment_Image_" + (iRow) + "' style='cursor: pointer; visibility:visible;',alt='" + StrCommnetArr[0] + "' src='" + StrCommnetArr[1] + "' onclick='" + StrCommnetArr[2] + "' />";
                            }
                            else {
                                sHTML = ""
                            }
                        }
                        else {

                            sHTML = ""
                        }
                    }
                    break;

                case 2:  // Set Code ItemID

                    if (strItemID != "") {
                        StrItemIDArr = strItemID.split("|");
                        objCell.setAttribute("rowspan", IntRowSpam);
                        if (StrItemIDArr[0] != "") {
                            sHTML = "<a class='question' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + StrItemIDArr[0] + " </a>";
                        }
                        else {
                            sHTML = "";
                        }
                    }
                    else {
                        sHTML = "";
                    }
                    if (StrItemIDArr[1] != "") {
                        objCell.setAttribute("rowspan", IntRowSpam);
                        sHTML = sHTML + "<input type='hidden' id='hdItemID_" + (iRow) + "' name='hdItemID_" + (iRow) + "' value='" + StrItemIDArr[1] + "' />"; // For ItemID
                    }


                    break;

                case 3:  // ItemCode

                    //                sHTML = "<input type='text' name='txtProductPo_ItemCode_" + (iRow) + "' id='txtProductPo_ItemCode_" + (iRow) + "' "
                    //                        + " value = '" + strItemCode + "' " + strToolTip + " readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:50px;' />";

                    if (strItemID != "") {
                        StrItemIDArr = strItemID.split("|");

                        if (StrItemIDArr[1] != "") {
                            sHTML = "<a name='anc_ItemCode_" + (iRow) + "'  id='anc_ItemCode_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strItemCode + " </a>";
                        }
                    }


                    break;


                case 4:  // SKu No.

                    //                sHTML = "<input type='text' name='txtProductPo_ItemCode_" + (iRow) + "' id='txtProductPo_ItemCode_" + (iRow) + "' "
                    //                        + " value = '" + strItemCode + "' " + strToolTip + " readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:50px;' />";
                    if (strItemID != "") {

                        if (StrItemIDArr[1] != "") {
                            sHTML = "<a name='anc_Sku_" + (iRow) + "'  id='anc_Sku_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strSkuno + " </a>";
                        }
                    }

                    break;


                case 5:  // Particulars and Images

                    //                sHTML = "<input readonly type='text' name='txtProductPo_Particulars_" + (iRow) + "' id='txtProductPo_Particulars_" + (iRow) + "' "
                    //                        + " value = '" + strParticulars + "' " + strToolTip + "  class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:150px; '/>";
                    //               

                    if (strItemID != "") {
                        StrItemIDArr = strItemID.split("|");
                        if (StrItemIDArr[1] != "") {
                            sHTML = "<a name='anc_Particulars_" + (iRow) + "'  id='anc_Particulars_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strParticulars + " </a>";
                        }
                    }
                    sHTML = sHTML + "<br/>"
                    sHTML = sHTML + "<img id='imgProductPOAddItem_Image_" + (iRow) + "' name='imgProductPOAddItem_Image_" + (iRow) + "' style='cursor: pointer; visibility:visible; width:70px;',alt='' src='" + strImage + "' " + strToolTip + "/>";

                    break;

                case 6:  // Qty

                    sHTML = "<input type='text' name='txtProductPo_Qty_" + (iRow) + "' id='txtProductPo_Qty_" + (iRow) + "' "
                        + " value = '" + strQty + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";


                    break;
                case 7:  // QryOrdered 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='text' name='txtProductPo_QryOrdered_" + (iRow) + "' id='txtProductPo_QryOrdered_" + (iRow) + "' "
                        + " value = '" + strQtyOrdered + "' class='InputBorder questext2' onClick='this.select()' onblur='jsCalculateFabConsumption(" + iRow + ")' style='background-color: transparent; text-align: left; width:40%;' />";

                    sHTML = sHTML + "&nbsp;<a name='anc_unit_" + (iRow) + "'  id='anc_unit_" + (iRow) + "' href=javascript:EditItemDtls('" + strProwID + "') class='AncHomePage XXSmall'>" + strUnit + " </a>";

                    // sHTML = sHTML + "<a name='anc_unitID_" + (iRow) + "'  id='anc_unitID_" + (iRow) + "' href=javascript:EditItemDtls('" + strProwID + "') style='display:none; 'class='AncHomePage XXSmall'>" + strUnitID + " </a>";

                    //                sHTML = sHTML + "<input type='text' name='txtunitID_" + (iRow) + "' id='txtunitID_" + (iRow) + "' "
                    //                        + " value = '" + strUnitID + "' class='InputNoBorder questext2' readonly style=' display:none; background-color: transparent; text-align: center; width:54%;' />";

                    sHTML = sHTML + "<input type='hidden' id='hdunitID_" + (iRow) + "' name='hdunitID_" + (iRow) + "' value='" + strUnitID + "' />";

                    break;

                case 8:  // Rate

                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='text' name='txtProductPo_Rate_" + (iRow) + "' id='txtProductPo_Rate_" + (iRow) + "' "
                        + " value = '" + strRatePrice + "' class='InputBorder questext2' onClick='this.select()' onblur='jsCalculateFabConsumption(" + iRow + ")' style='background-color: transparent; text-align: left; width:99%;' />";

                    break;

                case 9:  // Amount 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='text' name='txtProductPo_Amount_" + (iRow) + "' id='txtProductPo_Amount_" + (iRow) + "' "
                        + " value = '" + strAmount + "' class='InputBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";


                    break;

                case 10:  // ShippedQty 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    //                sHTML = "<input type='text' name='txtProductPo_ShippedQty_" + (iRow) + "' id='txtProductPo_ShippedQty_" + (iRow) + "' "
                    //                        + " value = '" + strsQty + "' class='InputNoBorder questext2' onblur=javascript:EditItemDtls('" + strProwID + "') style='background-color: transparent; text-align: left; width:99%;' readonly />";
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<a name='anc_ShippedQty_" + (iRow) + "'  id='anc_ShippedQty_" + (iRow) + "' href=javascript:OpenInvoice('" + strProwID + "') class='AncHomePage XXSmall'>" + strsQty + " </a>";


                    break;

                case 11:  // ShippedVia
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='text' name='txtProductPo_shippedVia_" + (iRow) + "' id='txtProductPo_shippedVia_" + (iRow) + "' "
                        + " value = '" + strsvia + "' " + strToolTipDiv + " class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' readonly />";

                    break;

                case 12:  // CheckAll
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='checkbox' name='chkDate_" + (iRow) + "' id ='chkDate_" + (iRow) + "' onclick='CopyDate(" + iRow + ");'/>";
                    break;

                case 13:  // DeliveryDate 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    //                sHTML = "<input type='text' name='txtProductPo_DeliveryDate_" + (iRow) + "' id='txtProductPo_DeliveryDate_" + (iRow) + "' "
                    //                        + " value = '" + strDeliDate + "' " + strToolTipDiv + " class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";

                    sHTML = JSGetC1DateTextHTML('txtProductPo_DeliveryDate_' + iRow, 'hdProductPo_DeliveryDate_' + iRow, strDeliDate, 0, true, '', '', '', 'OnDateChangeDelDate(' + iRow + ');');

                    break;

                case 14:  // Confirm Delivery Date
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = JSGetC1DateTextHTML('txtProductPo_CDeliveryDate_' + iRow, 'txtProductPo_CDeliveryDate_' + iRow, strCDelDate, 0, true, '', '', '', 'OnDateChangeCDelDate(' + iRow + ');');

                    break;

                case 15:  // Ex-Factory Date 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = JSGetC1DateTextHTML('txtProductPo_ExFactoryDate_' + iRow, 'hdProductPo_ExFactoryDate_' + iRow, strExFactoryDate, 0, true, '', '', '', 'OnDateChangeExDate(' + iRow + ');');
                    sHTML = sHTML + "<input type='hidden' id='hdOldEx_" + (iRow) + "' name='hdOldEx_" + (iRow) + "' value='" + strExFactoryDate + "' />"; // Old Ex Factory
                    break;

                case 16:  // Ship Date 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = JSGetC1DateTextHTML('txtProductPo_ShipDate_' + iRow, 'txtProductPo_ShipDate_' + iRow, strShipDate, 0, true, '', '', '', 'OnDateChangeshipDate(' + iRow + ');');

                    break;

                case 17:  //    Cbm
                    objCell.setAttribute("rowspan", IntRowSpam);
                    //                sHTML = "<input type='text' name='txtProductPo_CBM_" + (iRow) + "' id='txtProductPo_CBM_" + (iRow) + "' "
                    //                        + " value = '" + strCbm + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' readonly />";

                    sHTML = "<a name='anc_CBM_" + (iRow) + "'  id='anc_CBM_" + (iRow) + "' href=javascript:EditItemDtls('" + strProwID + "') class='AncHomePage XXSmall'>" + strCbm + " </a>";


                    break;

                case 18:  // Weight 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='text' name='txtProductPo_weight_" + (iRow) + "' id='txtProductPo_weight_" + (iRow) + "' "
                        + " value = '" + strWeight + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' readonly />";

                    sHTML = "<a name='anc_weight_" + (iRow) + "'  id='anc_weight_" + (iRow) + "' href=javascript:EditItemDtls('" + strProwID + "') class='AncHomePage XXSmall'>" + strWeight + " </a>";

                    break;

                case 19:  // Mrp 
                    //                sHTML = "<input type='text' name='txtProductPo_MRP_" + (iRow) + "' id='txtProductPo_MRP_" + (iRow) + "' "
                    //                        + " value = '" + strMrp + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";


                    if (strMrp != "") {
                        StrMrpArr = strMrp.split("|");
                        if (StrMrpArr[2] == "0") {
                            if (StrMrpArr.length >= 3) {
                                sHTML = "<a class='question' href=javascript:CallForm('MRP','" + StrMrpArr[0] + "','" + StrMrpArr[1] + "','" + StrMrpArr[2] + "') class='AncHomePage XXSmall'>" + StrMrpArr[3] + "</a>";
                            }
                            else {
                                sHTML = "";
                            }
                        }
                        else {
                            if (StrMrpArr.length >= 4) {
                                sHTML = "<a class='question' href=javascript:CallForm('MRP','" + StrMrpArr[0] + "','" + StrMrpArr[1] + "','" + StrMrpArr[2] + "','" + StrMrpArr[4] + "') class='AncHomePage XXSmall'>" + StrMrpArr[3] + "</a>";
                            }
                            else {
                                sHTML = "";
                            }
                        }
                    }
                    else {
                        sHTML = "";
                    }

                    break;

                case 20:  // Tna 
                    //                sHTML = "<input type='text' name='txtProductPo_TNA_" + (iRow) + "' id='txtProductPo_TNA_" + (iRow) + "' "
                    //                        + " value = '" + strMrp + "' readonly class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";

                    if (strTna != "") {
                        StrTnaArr = strTna.split("|");
                        if (StrTnaArr.length > 0) {
                            if (StrTnaArr[0] == "0") {
                                if (StrTnaArr.length >= 4) {
                                    sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "') class='AncHomePage XXSmall' style='width:99%;'>" + StrTnaArr[3] + strImgTna + "</a>";
                                }
                                else {
                                    sHTML = "";
                                }
                            }
                            else if (StrTnaArr[0] == "1") {
                                if (StrTnaArr.length >= 5) {
                                    sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "','" + StrTnaArr[3] + "') class='AncHomePage XXSmall' style='width:99%;'>" + StrTnaArr[4] + strImgTna + "</a>";
                                }
                                else {

                                    sHTML = "";
                                }

                            }
                            else if (StrTnaArr[0] == "2") {
                                if (StrTnaArr.length >= 5) {
                                    sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "','" + StrTnaArr[3] + "') class='AncHomePage XXSmall' style='width:99%;'>" + strImgTna + "</a>";
                                }
                                else {
                                    sHTML = "";
                                }
                            }
                            else if (StrTnaArr[0] != "3") {
                                if (strImgPoTna != "") {
                                    strImgPoTnaArr = strImgPoTna.split("|");
                                    if (strImgPoTnaArr.length >= 2) {
                                        sHTML = sHTML + "<img alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" + strImgPoTnaArr[0] + "' onclick='" + strImgPoTnaArr[1] + "' />";
                                    }
                                    else {
                                    }
                                }
                            }
                            else if (StrTnaArr[0] == "3" && StrTnaArr.length >= 2) {
                                sHTML = "<span style='color:red;'>" + StrTnaArr[1] + "<span>";

                            }
                            else {
                                sHTML = ""
                            }
                        }
                    }

                    // For Po Tna Wizard
                    break;

                case 21:  // Remove 
                    objCell.setAttribute("rowspan", IntRowSpam);
                    sHTML = "<input type='checkbox' name='chkRemove' id = 'chkRemove'  value='" + chkValue + "'/>";
                    break;



            } // switch
        }
        else {
            switch (i) {

                case 0: //Item Code

                    if (strItemID != "") {
                        StrItemIDArr = strItemID.split("|");
                        var strSrNO = GetValueByID('hdSrNo_' + (iRow - 1));

                        if (isNaN(strSrNO) == true) { strSrNO = 0; } 
                        if (StrItemIDArr[1] != "") {

                            sHTML = "<a name='anc_ItemCode_" + (iRow) + "'  id='anc_ItemCode_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strItemCode + " </a>";
                            sHTML = sHTML + "<input type='hidden' id='hdSrNo_" + (iRow) + "' name='hdSrNo_" + (iRow) + "' value='" + strSrNO + "' />"; // For Sr No Manage
                            sHTML = sHTML + "<input type='hidden' id='hdIsSetFlag_" + (iRow) + "' name='hdIsSetFlag_" + (iRow) + "' value='" + IsSetFlag + "' />"; // Is Set Flag
                            sHTML = sHTML + "<input type='hidden' id='hdpRowId_" + (iRow) + "' name='hdpRowId_" + (iRow) + "' value='" + strProwID + "' />"; // For PRowID
                            sHTML = sHTML + "<input type='hidden' id='hdIntroby" + (iRow) + "' name='hdIntroby" + (iRow) + "' value='" + strIntroby + "' />"; // For IntroBy
                            sHTML = sHTML + "<input type='hidden' id='hdIsItemSet" + (iRow) + "' name='hdIsItemSet" + (iRow) + "' value='1' />"; // For ItemSet
                        }
                    }
                    break;
                    case 1: //Item NO
                        if (strItemID != "") {
                           
                            StrItemIDArr = strItemID.split("|");

                            if (StrItemIDArr[1] != "") {
                               
                                sHTML = "<a name='anc_Sku_" + (iRow) + "'  id='anc_Sku_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strSkuno + " </a>";
                            }
                        }
                        break;
                    case 2: //Item Description
                       
                        if (strItemID != "") {
                            StrItemIDArr = strItemID.split("|");
                            if (StrItemIDArr[1] != "") {
                                sHTML = "<a name='anc_Particulars_" + (iRow) + "'  id='anc_Particulars_" + (iRow) + "' href=javascript:CallForm('SET','" + StrItemIDArr[1] + "') class='AncHomePage XXSmall'>" + strParticulars + " </a>";
                            }
                        }
                        sHTML = sHTML + "<br/>"
                        sHTML = sHTML + "<img id='imgProductPOAddItem_Image_" + (iRow) + "' name='imgProductPOAddItem_Image_" + (iRow) + "' style='cursor: pointer; visibility:visible; width:70px;',alt='' src='" + strImage + "' " + strToolTip + "/>";

                        break;
                    case 3:

                        sHTML = "<input type='text' name='txtProductPo_Qty_" + (iRow) + "' id='txtProductPo_Qty_" + (iRow) + "' "
                        + " value = '" + strQty + "' class='InputNoBorder questext2' style='background-color: transparent; text-align: left; width:99%;' />";

                        break;
                    case 4:
                        sHTML = "";
                        if (strTna != "") {
                            StrTnaArr = strTna.split("|");
                            if (StrTnaArr.length > 0) {
                                if (StrTnaArr[0] == "0") {
                                    if (StrTnaArr.length >= 4) {
                                        sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "') class='AncHomePage XXSmall' style='width:99%;'>" + StrTnaArr[3] + strImgTna + "</a>";
                                    }
                                    else {
                                        sHTML = "";
                                    }
                                }
                                else if (StrTnaArr[0] == "1") {
                                    if (StrTnaArr.length >= 5) {
                                        sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "','" + StrTnaArr[3] + "') class='AncHomePage XXSmall' style='width:99%;'>" + StrTnaArr[4] + strImgTna + "</a>";
                                    }
                                    else {

                                        sHTML = "";
                                    }
                                }
                                else if (StrTnaArr[0] == "2") {
                                    if (StrTnaArr.length >= 5) {
                                        sHTML = "<a href=javascript:CallForm('" + StrTnaArr[1] + "','" + StrTnaArr[2] + "','" + StrTnaArr[3] + "') class='AncHomePage XXSmall' style='width:99%;'>" + strImgTna + "</a>";
                                    }
                                    else {
                                        sHTML = "";
                                    }
                                }
                                else if (StrTnaArr[0] != "3") {
                                    if (strImgPoTna != "") {
                                        strImgPoTnaArr = strImgPoTna.split("|");
                                        if (strImgPoTnaArr.length >= 2) {
                                            sHTML = sHTML + "<img alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" + strImgPoTnaArr[0] + "' onclick='" + strImgPoTnaArr[1] + "' />";
                                        }
                                        else {
                                        }
                                    }
                                }
                                else if (StrTnaArr[0] == "3" && StrTnaArr.length >= 2) {
                                    sHTML = "<span style='color:red;'>" + StrTnaArr[1] + "<span>";
                                }
                                else {
                                    sHTML = ""
                                }
                            }
                        }
                        break;
            }
         }
        objCell.innerHTML = sHTML;
        objCell.nowrap;
        //iwidth = ((i == 3) ? "20%" : "5%");
        iwidth = ((i > 0) ? ((i == 4) ? "7%" : "5%") : "1%");

        //iwidth = "5%";
         switch (i) {
             case 20:
                 iwidth = "35%";
                 break;
             case 19:
                 iwidth = "8%";
                 break;
             case 13:
                 iwidth = "7%";
                 break;
             case 7:
                 iwidth = "10%";
                 break;
        }

         sAlign = ((i == 6) ? "left" : "center");

         if (i == 2)
             objCell.style.display = ((IsSetCode == "True") ? "" : "none"); // For Set Code
         if (i == 6)
             objCell.style.display = ((IsQtPerSet == "True") ? "" : "none"); // For Qty Per Set
         if (i == 8)
             objCell.style.display = ((IsCommercial == "True") ? "" : "none"); // For Price
         if (i == 9)
             objCell.style.display = ((IsCommercial == "True") ? "" : "none"); // For Amount
         if (i == 19)
             objCell.style.display = ((IsMrp == "True") ? "" : "none"); // For Mrp
         if (i == 14)
             objCell.style.display = ((IsshipCD == "True") ? "" : "none"); // For Confirm Delivery Date
         if (i == 16)
             objCell.style.display = ((IsshipCD == "True") ? "" : "none"); // For ShipMent Target Date

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iwidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 0 : 0), 1, 0, 1);


    }    // for
    CalculateAmount(); // For CalCulate Grand Total of Amount
}

// ================================================================================================
// ============= Save Item =====================================================================
function ProductPOAddItem_Save() {
    var i, str = '', strFldSep = "!~|", sID, aVal;
    var strPrice = '', strFldSepPrice = "!~|";
    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        if (getInteger(GetValueByID('hdIsSetFlag_' + i)) == 1) { continue; }
        str += (IsBlank(str) ? "" : "|~!")
                    + GetValueByID('hdpRowId_' + i)
                    + strFldSep + GetValueByID('hdItemID_' + i)
                    + strFldSep + GetValueByID('anc_ItemCode_' + i, 'html')
                    + strFldSep + GetValueByID('anc_Particulars_' + i, 'html')
                    + strFldSep + GetValueByID('txtProductPo_Qty_' + i)
                    + strFldSep + GetValueByID('txtProductPo_Rate_' + i)
                    + strFldSep + GetValueByID('txtProductPo_QryOrdered_' + i)
                    + strFldSep + GetValueByID('txtProductPo_Amount_' + i)
                    + strFldSep + GetValueByID('anc_ShippedQty_' + i, 'html')
                    + strFldSep + GetValueByID('anc_CBM_' + i, 'html')
                    + strFldSep + GetValueByID('anc_weight_' + i, 'html')
                    + strFldSep + GetValueByID('txtProductPo_DeliveryDate_' + i)
                    + strFldSep + GetValueByID('hdunitID_' + i)
                    + strFldSep + GetValueByID('txtProductPo_ExFactoryDate_' + i)
                    + strFldSep + GetValueByID('txtProductPo_CDeliveryDate_' + i)
                    + strFldSep + GetValueByID('txtProductPo_ShipDate_' + i)
                    + strFldSep + GetValueByID('hdIntroby' + i)
                    + strFldSep + GetValueByID('anc_Sku_' + i, 'html')
                    + strFldSep + GetValueByID('hdSizeGroupIDStr_' + i)
                    + strFldSep + GetValueByID('hdColorIDStr_' + i)
                    + strFldSep + GetValueByID('hdIsSetFlag_' + i);

   
    
}
    
    SetValueByID('hdSaveItemDtl', '', str);
    return true;
}


// Calculate Fabric Consumption
function jsCalculateFabConsumption(iRow) {
    var orderQty, sorderQty, pieceWt, spieceWt,fabConsumption, fabConsumptionID;
    var Price = 0;

    sorderQty = GetValueByID('txtProductPo_QryOrdered_' + iRow);

    orderQty = sorderQty.replace(',', '');

    spieceWt = GetValueByID('txtProductPo_Rate_' + iRow);

    pieceWt = spieceWt.replace(',', '');

    fabConsumption = orderQty * pieceWt;
    fabConsumptionID = 'txtProductPo_Amount_' + iRow
    SetValueByID(fabConsumptionID, '', fabConsumption.toFixed(2));
    CalculateAmount();
}
//For Grand Total
function CalculateAmount() {
    var amt = 0;
    var i, str = '', Amount= 0;

    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {

        str = GetValueByID('txtProductPo_Amount_' + i);
        amt = parseFloat(str.replace(',', ''));
        // str = parseInt(str) + parseInt(str);
        Amount = Amount + getNumeric(amt);
    }
    SetValueByID('txtTotalAmt', '', getNumeric(Amount.toFixed(2)));
    return true;
}

function ValidSetOrItem(ItemID,ColorID) {
   
    var Item_Set_ID = "", Item_Set_Color_ID;
    for (var i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        Item_Set_ID = GetValueByID('hdItemID_' + i);
        Item_Set_Color_ID = GetValueByID('hdColorIDStr_' + i); 
        if (Item_Set_ID == ItemID && Item_Set_Color_ID == ColorID) {return false; }
    }
    return true;
}

//For Add new Item Using Help
function Item_HelpSelected() {
    var strIDs, strMsg = '', CompanyID = '', CustomerID = '', VendorID = '', strDesArr = '', strItemCode,IsSet=0;
    var arr,strarr;


    // var sActDescr = GetValueByID('hdNewItemDesc');
    strIDs = GetValueByID('hdNewItemID');
    strDes = GetValueByID('hdNewItemDesc');
    var str = GetValueByID('hdDuplicate');
    strarr = strIDs.split("|");
    IsSet = getNumeric(strarr[1]);
   
//    var n = str.indexOf(strarr[0]);
//    if (n > 0) {
//        alert("Duplicate item please select another");
//         return false;
//     }
//     else {
//         str = str + strarr[0] + "__" 
//         SetValueByID('hdDuplicate', '', str);
//     }

    strDesArr = strDes.split("~");
  
     strItemCode = strDesArr[0].split("|") // For Split the Item Code

     if (POAdvanceMode_GMAX > 0) {
         var sTRDTL = "",NEW_ROWID="";
         var sSizeGroupID = strDesArr[10];
         var price = strDesArr[11];
         var sColorIDs = strDesArr[12];
         if (POAdvanceMode_GMAX == 1) {//Start Advance Mode Item Insert

             
            
             //Color Loop Start

             if (!IsBlank(sColorIDs)) {
               
                 var ArrayColorIDs = sColorIDs.split("^");
                
                 if (IsSet > 0) {
                     var sTRDTL = POEntry.GetSetItemMaterix(strarr[0]).value;
                     if (sTRDTL == "") { return; }

                 }


                 for (var c = 0; c < ArrayColorIDs.length; c++) { //Color For Loop Start
                     var subArray = ArrayColorIDs[c].split("|");

                     if (!ValidSetOrItem(strarr[0], subArray[0])) { continue; }

                     //Start IsSet
                     if (IsSet > 0) {
                         var ListArray = sTRDTL.split('~');
                         for (var y = 0; y < ListArray.length; y++) {
                             var subListArray = ListArray[y].split('|');
                             ProductPOAddItem_addItem("", subListArray[4] + '(' + subArray[1] + ')' + "|" + subListArray[0], subListArray[1], subListArray[7], "", 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", "", "",
                         "", subListArray[8], subListArray[6], "", "", "", subListArray[3], ListArray.length, (y == 0 ? 1 : 0), sSizeGroupID, subArray[0], (y == 0 ? 2 : 1));
                         }
                        
                     }
                     else {

                         ProductPOAddItem_addItem("", "" + "|" + strDesArr[3], strItemCode[0] + '(' + subArray[1] + ')', strDesArr[1], strDesArr[5], 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", strDesArr[6], "",
                  "", strDesArr[7], strDesArr[8], "", "", "", strDesArr[9], 2, 0, sSizeGroupID, subArray[0],0);  // Call The Main Function   
                     }
                     //End IsSet

                 } //Color For Loop End



             }
             else {
                
                 if (!ValidSetOrItem(strarr[0], "")) { return; }
                
                 if (IsSet > 0) {
                     
                     var sTRDTL = POEntry.GetSetItemMaterix(strarr[0]).value;
                     if (sTRDTL == "") {return; }
                     var ListArray = sTRDTL.split('~');
                     //Start IsSet
                     for (var y = 0; y < ListArray.length; y++) {
                         var subListArray = ListArray[y].split('|');
                         ProductPOAddItem_addItem("", subListArray[4] + "|" + subListArray[0], subListArray[1], subListArray[7], "", 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", "", "",
                         "", subListArray[8], subListArray[6], "", "", "", subListArray[3], ListArray.length, (y == 0 ? 1 : 0), sSizeGroupID, "", (y == 0 ? 2 : 1));
                     }
                     //End IsSet
                 }
                 else {
                     console.log(strDesArr);
                     ProductPOAddItem_addItem("", "" + "|" + strDesArr[3], strItemCode[0], strDesArr[1], strDesArr[5], 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", strDesArr[6], "",
              "", strDesArr[7], strDesArr[8], "", "", "", strDesArr[9], 1, 1, sSizeGroupID, "",0);  // Call The Main Function
                 
                 }



             }


            
         }// End only Adavce Mode Entry
         else {
           
             ProductPOAddItem_addItem("", "" + "|" + strDesArr[3], strItemCode[0], strDesArr[1], strDesArr[5], 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", strDesArr[6], "",
              "", strDesArr[7], strDesArr[8], "", "", "", strDesArr[9], 1, 1, sSizeGroupID, sColorIDs,0) // Call The Main Function
         }
     }
     else {

         ProductPOAddItem_addItem("", "" + "|" + strDesArr[3], strItemCode[0], strDesArr[1], strDesArr[5], 0, 0, price, 0.00, 0, "", "", 0, 00, "", "", "", "", "", "", "", "", strDesArr[6], "",
      "", strDesArr[7], strDesArr[8], "", "", "", strDesArr[9], 1, 1,"","",0) // Call The Main Function
     }
     //AddFromItem(strIDs)
 }


 //For Check All CheckBox

 function checkall(ChkObj) {
     var header_calender = "", headerExFDate = "", headerCDelDate = "", headerShipDate = "";
        header_calender = GetValueByID('txthdr_DeliveryDate', 'txt'); //For Delivery Date 
        headerCDelDate = GetValueByID('txthdr_CDeliveryDate', 'txt'); //For Confirm Delivery Date
        headerExFDate = GetValueByID('txthdr_ExFactoryDate', 'txt'); //For Ex-FactoryDate
        headerShipDate = GetValueByID('txthdr_ShipDate', 'txt'); //For ShipDate



        for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
            SetValueByID('chkDate_' + i, 'chk', GetValueByID('chkAll', 'chk'));

            if (!IsBlank(header_calender)) {
                  SetValueByID('txtProductPo_DeliveryDate_' + i, 'txt', GetValueByID('txthdr_DeliveryDate', 'txt')); //For Delivery Date 
              }

              if (!IsBlank(headerCDelDate)) {
                  SetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt', GetValueByID('txthdr_CDeliveryDate', 'txt')); // For Confirm Delivery Date 
              }

            if (!IsBlank(headerExFDate)) {
                SetValueByID('txtProductPo_ExFactoryDate_' + i, 'txt', GetValueByID('txthdr_ExFactoryDate', 'txt')); //For Ex Factory Date 
              }

               if (!IsBlank(headerShipDate)) {
                SetValueByID('txtProductPo_ShipDate_' + i, 'txt', GetValueByID('txthdr_ShipDate', 'txt')); //For Ship Date 
              }
             } 
           }

           //For Single Check Box

function CopyDate(i) {

    var buyerPoDate = "";
    var header_calender = "", headerExFDate = "", headerCDelDate = "", headerShipDate = "";
    header_calender = GetValueByID('txthdr_DeliveryDate', 'txt'); //For Delivery Date 
    headerCDelDate = GetValueByID('txthdr_CDeliveryDate', 'txt'); //For Confirm Delivery Date
    headerExFDate = GetValueByID('txthdr_ExFactoryDate', 'txt'); //For Ex-FactoryDate
    headerShipDate = GetValueByID('txthdr_ShipDate', 'txt'); //For ShipDate
    buyerPoDate = GetValueByID('txtBuyerPODt', 'txt'); //For Buyer Po Date

   
    if (GetValueByID('chkDate_' + i, 'chk') && GetValueByID('txthdr_DeliveryDate') != '' && GetValueByID('txthdr_DeliveryDate') != null) {
        SetValueByID('txtProductPo_DeliveryDate_' + i, 'txt', GetValueByID('txthdr_DeliveryDate', 'txt')); //For Delivery Date
    }

    if (GetValueByID('chkDate_' + i, 'chk') && GetValueByID('txthdr_CDeliveryDate') != '' && GetValueByID('txthdr_CDeliveryDate') != null) {
        SetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt', GetValueByID('txthdr_CDeliveryDate', 'txt')); // For Confirm Delivery Date 
    }

    if (GetValueByID('chkDate_' + i, 'chk') && GetValueByID('txthdr_ExFactoryDate') != '' && GetValueByID('txthdr_ExFactoryDate') != null) {
        SetValueByID('txtProductPo_ExFactoryDate_' + i, 'txt', GetValueByID('txthdr_ExFactoryDate', 'txt')); //For Ex Factory Date 
    }

    if (GetValueByID('chkDate_' + i, 'chk') && GetValueByID('txthdr_ShipDate') != '' && GetValueByID('txthdr_ShipDate') != null) {
        SetValueByID('txtProductPo_ShipDate_' + i, 'txt', GetValueByID('txthdr_ShipDate', 'txt')); //For Ship Date 
    }

    if (GetValueByID('hdOldEx_' + i) == '')
    {
       SetValueByID('hdOldEx_' + i, '', GetValueByID('txthdr_ExFactoryDate', 'txt')); //For Ex Factory Date
    }
}

 //On Delivery Date Change

function OnDelDateChange() {

    var buyerPoDate = "", DelDate = "";
    var DateFormat = "dd-MMM-yyyy";
    buyerPoDate = GetValueByID('txtBuyerPODt', 'txt'); //For Buyer Po Date
    DelDate = GetValueByID('txthdr_DeliveryDate', 'txt'); //Delivery Date
    var value = compareDates(buyerPoDate, DateFormat, DelDate, DateFormat);

    if (buyerPoDate == '') {

        SetValueByID('txthdr_DeliveryDate', 'txt', ''); //For Delivery Date
        alert('First Fill Buyer PO Date');
    }

   if (value == 1) {
        alert('Delivery Date is Smaller than Buyer Po Date or Blank');
        SetValueByID('txthdr_DeliveryDate', 'txt', GetValueByID('txtBuyerPODt', 'txt')); //For Delivery Date
    }
    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        CopyDate(i);
    }
   // OnCDateChange();
    OnExDateChange();
}

//On CDelivery Date Change

function OnCDateChange() {

    var DelDate = "", CDelDate = "";
    var DateFormat = "dd-MMM-yyyy";
    DelDate = GetValueByID('txthdr_DeliveryDate', 'txt'); //For Buyer Po Date
    CDelDate = GetValueByID('txthdr_CDeliveryDate', 'txt'); //Delivery Date
    var value = compareDates(DelDate, DateFormat, CDelDate, DateFormat);
    if (value == 1) {
        alert('Confirm Delivery Date is Smaller than Delivery Date or Blank');
        SetValueByID('txthdr_CDeliveryDate', 'txt', GetValueByID('txthdr_DeliveryDate', 'txt')); //For Delivery Date
    }
    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        CopyDate(i);
    }
  // OnShipDateChange();
}

//On Ship Date Change

function OnShipDateChange() {

    var CDelDate = "", ShipDate = "";
    var DateFormat = "dd-MMM-yyyy";
    CDelDate = GetValueByID('txthdr_CDeliveryDate', 'txt'); //For Buyer Po Date
    ShipDate = GetValueByID('txthdr_ShipDate', 'txt'); //Delivery Date
    var value = compareDates(CDelDate, DateFormat, ShipDate, DateFormat);
    if (value == 1) {
        alert('ShipMent Date is Smaller than Confirm Delivery Date or Blank');
        SetValueByID('txthdr_ShipDate', 'txt', GetValueByID('txthdr_CDeliveryDate', 'txt')); //For Delivery Date
    }
    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        CopyDate(i);
    }
}

//On Ex-Factory Date Change

function OnExDateChange() {

    var DelDate = "", ExDate = "";
    var DateFormat = "dd-MMM-yyyy";
    DelDate = GetValueByID('txthdr_DeliveryDate', 'txt'); //For Delivery Date
    ExDate = GetValueByID('txthdr_ExFactoryDate', 'txt'); //Ex Fac Date
    var value = compareDates(ExDate, DateFormat, DelDate, DateFormat);
    if (value == 1) {
        alert('Ex-Factory Date is Greater than Delivery Date or Blank');
        SetValueByID('txthdr_ExFactoryDate', 'txt', GetValueByID('txthdr_DeliveryDate', 'txt')); //For Ex DATE
    }

    for (i = ProductPOAddItem_Heading_Rows; i < ProductPOAddItem_Records; i++) {
        CopyDate(i);
    }

}

//DeliveryDate Validation
function OnDateChangeDelDate(i) {

    var buyerPoDate = "", DelDate = "";
    var DateFormat = "dd-MMM-yyyy";
    buyerPoDate = GetValueByID('txtBuyerPODt', 'txt'); //For Buyer Po Date
    DelDate = GetValueByID('txtProductPo_DeliveryDate_' + i, 'txt'); //Delivery Date

    if (buyerPoDate == '') {
        SetValueByID('txtProductPo_DeliveryDate_' + i, 'txt', ''); //For Delivery Date
        alert('First Fill Buyer PO Date');
    }


    var value = compareDates(buyerPoDate, DateFormat, DelDate, DateFormat);
    if (value == 1) {
        alert('Delivery Date is Smaller than Buyer Po Date or Blank');
        SetValueByID('txtProductPo_DeliveryDate_' + i, 'txt', GetValueByID('txtBuyerPODt', 'txt')); //For Delivery Date
    }
   // OnDateChangeCDelDate(i);
    OnDateChangeExDate(i);

}

//Confirm DeliveryDate Validation
function OnDateChangeCDelDate(i) {

    var DelDate = "", CDelDate = "";
    var DateFormat = "dd-MMM-yyyy";
    DelDate = GetValueByID('txtProductPo_DeliveryDate_' + i, 'txt'); //Delivery Date
    CDelDate = GetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt'); //Delivery Date
    var value = compareDates(DelDate, DateFormat, CDelDate, DateFormat);
    if (value == 1) {
        alert('Confirm Delivery Date is Smaller than Delivery Date or Blank');
        SetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt', GetValueByID('txtProductPo_DeliveryDate_' + i, 'txt')); //For CDelivery Date
    }
   // OnDateChangeshipDate(i);

}

//Ex Date Validation
function OnDateChangeExDate(i) {

    var DelDate = "", ExDate = "";
    var DateFormat = "dd-MMM-yyyy";
    DelDate = GetValueByID('txtProductPo_DeliveryDate_' + i, 'txt'); //Delivery Date
    ExDate = GetValueByID('txtProductPo_ExFactoryDate_' + i, 'txt'); //Ex-Factory Date
    var value = compareDates(ExDate, DateFormat, DelDate, DateFormat);
    if (value == 1) {
        alert('Ex-Factory Date is Greter than Delivery Date or Blank');
        SetValueByID('txtProductPo_ExFactoryDate_' + i, 'txt', GetValueByID('txtProductPo_DeliveryDate_' + i, 'txt')); //For ExDate
    }

    if (GetValueByID('hdOldEx_' + i) == '') {
        SetValueByID('hdOldEx_' + i, '', GetValueByID('txtProductPo_ExFactoryDate_' + i, 'txt')); //For Ex Factory Date
    }

} 

//Shipment Date Validation
function OnDateChangeshipDate(i) {

    var CDelDate = "", ShipDate = "";
    var DateFormat = "dd-MMM-yyyy";
    CDelDate = GetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt'); //cDelivery Date
    ShipDate = GetValueByID('txtProductPo_ShipDate_' + i, 'txt'); //Ship Date
    var value = compareDates(CDelDate, DateFormat, ShipDate, DateFormat);
    if (value == 1) {
        alert('ShipMent Date is Smaller than Confirm Delivery Date or Blank');
        SetValueByID('txtProductPo_ShipDate_' + i, 'txt', GetValueByID('txtProductPo_CDeliveryDate_' + i, 'txt')); //For ShipDate
    }

} 
// ================================================================================================
