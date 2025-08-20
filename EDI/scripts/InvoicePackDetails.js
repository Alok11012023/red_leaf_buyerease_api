// ============= Constants ========================================================================
//------ Constants ------//
var tblInvoicePackDetails = null;
var InvoicePackDetails_Cols = 0;
var InvoicePackDetails_Heading_Rows = 0;
var InvoicePackDetails_Records = 0;

var InvoicePackDetails_ListIndex = -1;
var InvoicePackDetails_Mode = 0;
var InvoicePackDetails_PackingApplicable = 0;
var InvoicePackDetails_ItemData = new Array();

function InvoicePackDetails_setVars(PackingApplicable,iMode, iScreenType, iPackingApplicable) {
    var sVal;
    InvoicePackDetails_Mode = iMode;
    InvoicePackDetails_PackingApplicable = iPackingApplicable;
    tblInvoicePackDetails = GetObjectByID('InvoicePackDetails_Table');

    // ------- Put Heading ---------------------------------------------
    if (PackingApplicable == 'True') {
        InvoicePackDetails_Cols = 11;
        sVal = "&nbsp;Sr.&nbsp;|&nbsp;Product Details&nbsp;|&nbsp;Size&nbsp;|&nbsp;Dimensions&nbsp;<br />&nbsp;(L * W * H)&nbsp;"
        + "|&nbsp;No. of&nbsp;<br />&nbsp;&nbsp;&nbsp;Carton&nbsp;&nbsp;&nbsp;|&nbsp;Carton Series&nbsp;"
        + "|&nbsp;&nbsp;CBM&nbsp;&nbsp;|&nbsp;Gross&nbsp;<br />&nbsp;Weight&nbsp;|&nbsp;Net&nbsp;<br />&nbsp;Weight&nbsp;"
        if (InvoicePackDetails_PackingApplicable > 0) sVal += "|&nbsp;";
        if (InvoicePackDetails_Mode > 0) sVal += "|&nbsp;Remove&nbsp;";
    }
    else {
        InvoicePackDetails_Cols = 10;
        sVal = "&nbsp;Sr.&nbsp;|&nbsp;Dimensions&nbsp;<br />&nbsp;(L * W * H)&nbsp;"
        + "|&nbsp;No. of&nbsp;<br />&nbsp;&nbsp;&nbsp;Carton&nbsp;&nbsp;&nbsp;|&nbsp;Carton Series&nbsp;"
        + "|&nbsp;&nbsp;CBM&nbsp;&nbsp;|&nbsp;Gross&nbsp;<br />&nbsp;Weight&nbsp;|&nbsp;Net&nbsp;<br />&nbsp;Weight&nbsp;&nbsp;|Container&nbsp;"
        if (InvoicePackDetails_PackingApplicable > 0) sVal += "|&nbsp;";
        if (InvoicePackDetails_Mode > 0) sVal += "|&nbsp;Remove&nbsp;";
    }
    InvoicePackDetails_putHeading(PackingApplicable,sVal);

    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function InvoicePackDetails_SetIndex(iNewIndex) {
    if (iNewIndex >= InvoicePackDetails_Records) return;
    if (iNewIndex == InvoicePackDetails_ListIndex) return;
    InvoicePackDetails_ListIndex = iNewIndex;
    jsTableSelectRow(tblInvoicePackDetails, iNewIndex, InvoicePackDetails_Heading_Rows);
    InvoicePackDetails_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InvoicePackDetails_putHeading(PackingApplicable,sHeading, sHeading2) {
    if (tblInvoicePackDetails == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    // ------- Row 1 ---------------------------------------------------
    objRow = tblInvoicePackDetails.rows[InvoicePackDetails_Heading_Rows];
	if (objRow == undefined) {
	    objRow = tblInvoicePackDetails.insertRow(InvoicePackDetails_Records);
	    InvoicePackDetails_Records++;
	}
	InvoicePackDetails_Heading_Rows++;

	aCells = sHeading.split("|");

	for (i = 0, iCol = 0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(iCol++);
		objCell.innerHTML = "<span class='questext2 Bold'>" + aCells[i] + "</span>";
		if (PackingApplicable == 'True') {
		    iWidth = ((i == 1 || i == 3) ? "1%" : "1%");
		}
		else {
		    iWidth = ((i == 1 || i == 3) ? "30%" : "1%");
		}
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------
}



function VPO_SearchProductHelp(RowID, txtFeild, hdFeild, btnFeild) {

    var jSearchOn = '', jMaterial = '', jRawMaterial = '', Process = '', sVendorID = "";
    if (RowID == 0) {
        jSearchOn = " InvHdrID = '" + GetValueByID('hdInvoice') + "' ";
        jsOpenHelp('1041', txtFeild, hdFeild, btnFeild, jSearchOn);
    }
    else {
        jSearchOn = " B.InvHdrID ='" + GetValueByID('hdInvoice') + "'  ) ";
        jsOpenHelp('1042', txtFeild, hdFeild, btnFeild, jSearchOn);
    }
}




function InvoicePackDetails_addItem(PackingApplicable, sPackID, ProductId, ProductName, SizeID, SizeName, dLength, dWidth, dHeight, iNoOfCarton, sCartonSeries, sCartonSeries1, sCartonSeries2, dCBMPerCarton, dGrossWtPerCarton, dNetWtPerCarton, iRemove, Container) {
    if (tblInvoicePackDetails == null) return;
    var i, iRow, iCol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sRowID;
    if (PackingApplicable == 'True') {
        iRow = InvoicePackDetails_Records;
        objRow = tblInvoicePackDetails.insertRow(iRow);
        InvoicePackDetails_Records++;
        
        objRow.setAttribute("id", "trInvoicePackDetails_" + iRow + ""); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        sRowID = sPackID;
        if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
            sRowID = 'New_' + iRow;

        for (i = 0, iCol = 0; i < InvoicePackDetails_Cols; i++) {
            if ((i == 7 && InvoicePackDetails_PackingApplicable < 1) || (i == 8 && InvoicePackDetails_Mode < 1)) continue;

            objCell = objRow.insertCell(iCol++);

            switch (i) {
                case 0: 	// Sr. No.		
                    sHTML = "&nbsp;<span class='questext2'>" + (iRow - InvoicePackDetails_Heading_Rows + 1) + ".</span>&nbsp;";
                    sHTML += "<input type='hidden' name='hdInvoicePackDetails_PackID_" + (iRow) + "' id='hdInvoicePackDetails_PackID_" + (iRow) + "' value='" + sPackID + "'/>"
                    + "<input type='hidden' name='hdInvoicePackDetails_RowID_" + (iRow) + "' id='hdInvoicePackDetails_RowID_" + (iRow) + "' value='" + sRowID + "'/>";
                    break;

                case 1: 	// ItemDetails.
                    sHTML = "<span class='questext2'>";
                    sHTML += "<input type='hidden' name='hdInvoicePackDetails_ProdID_" + (iRow) + "' id='hdInvoicePackDetails_ProdID_" + (iRow) + "' value='" + ProductId + "'/>";
                    sHTML += " <input type='text' name='txtInvoicePackDetails_ProductDetails_" + (iRow) + "' id='txtInvoicePackDetails_ProductDetails_" + (iRow) + "' "
                    + " value='" + ProductName + "' readOnly  class='InputBorder questext2' style='background-color: transparent;' />";
                    sHTML += "<img style='cursor: pointer' onclick=javascript:VPO_SearchProductHelp(0,'txtInvoicePackDetails_ProductDetails_" + (iRow) + "','hdInvoicePackDetails_ProdID_" + (iRow) + "','') alt='Select Invoice Product' src='/BuyerEaseV2/sysImages/help.gif' name='imgHelp' tabindex='100'>";
                    sHTML += "</span> ";
                    break;
                   
                case 2: 	// Size Details		
                    sHTML = "<span class='questext2'>";
                    sHTML += "<input type='hidden' name='hdInvoicePackDetails_SizeID_" + (iRow) + "' id='hdInvoicePackDetails_SizeID_" + (iRow) + "' value='" + SizeID + "'/>";
                    sHTML += " <input type='text' name='txtInvoicePackDetails_SizeDetails_" + (iRow) + "' id='txtInvoicePackDetails_SizeDetails_" + (iRow) + "' "
                    + " value='" + SizeName + "' readOnly  class='InputBorder questext2' style='background-color: transparent;' />";
                    sHTML += "<img style='cursor: pointer' onclick=javascript:VPO_SearchProductHelp(1,'txtInvoicePackDetails_SizeDetails_" + (iRow) + "','hdInvoicePackDetails_SizeID_" + (iRow) + "','') alt='Select Product Size' src='/BuyerEaseV2/sysImages/help.gif' name='imgHelp' tabindex='101'>";
                    sHTML += "</span> ";
                    break;

                case 3:         // Dimension
                    sHTML = "";

                    // Length
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Length_" + (iRow) + "' id='txtInvoicePackDetails_Length_" + (iRow) + "' "
                    + " maxlength='10' value='" + dLength + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";
                
                    sHTML += "<span class='questext2'>&nbsp;x&nbsp;</span>";

                    // Width
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Width_" + (iRow) + "' id='txtInvoicePackDetails_Width_" + (iRow) + "' "
                    + " maxlength='10' value='" + dWidth + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";

                    sHTML += "<span class='questext2'>&nbsp;x&nbsp;</span>";

                    // Height
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Height_" + (iRow) + "' id='txtInvoicePackDetails_Height_" + (iRow) + "' "
                    + " maxlength='10' value='" + dHeight + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";

                    break;

                case 4:         // No Of Carton
                    sHTML = "<input type='text' name='txtInvoicePackDetails_NoOfCarton_" + (iRow) + "' id='txtInvoicePackDetails_NoOfCarton_" + (iRow) + "' "
                    + " maxlength='6' value='" + iNoOfCarton + "' " + ((InvoicePackDetails_Mode > 0) ? " onblur='checkInteger(this,0)' onchange='InvoicePackDetails_CalcCartonTotal(" + (iRow) + ")' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";
                    break;

                case 5:         // Carton Series
                    sHTML = "";

                    if (InvoicePackDetails_PackingApplicable > 0) {
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries1_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries1_" + (iRow) + "' "
                        + " maxlength='50' value='" + sCartonSeries1 + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:90px; text-align:center; background-color: transparent;' />";
                        sHTML += "<span class='questext2'>&nbsp;to&nbsp;</span>";
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries2_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries2_" + (iRow) + "' "
                        + " maxlength='50' value='" + sCartonSeries2 + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:90px; text-align:center; background-color: transparent;' />";
                    }
                    else {
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries_" + (iRow) + "' "
                        + " maxlength='100' value='" + sCartonSeries + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:100%; background-color: transparent;' />";
                    }
                    break;

                case 6:         // CBM
                    sHTML = "<input type='text' name='txtInvoicePackDetails_CBMPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_CBMPerCarton_" + (iRow) + "' "
                    + " readOnly maxlength=10 value='" + dCBMPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 7:         // Gross Weight
                    sHTML = "<input type='text' name='txtInvoicePackDetails_GrossWtPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_GrossWtPerCarton_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_GrossWtPerCarton','txtTotGWt'," + (iRow) + ") " : " readOnly ") + " "
                    + " maxlength=10 value='" + dGrossWtPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 8:         // Net Weight
                    sHTML = "<input type='text' name='txtInvoicePackDetails_NetWtPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_NetWtPerCarton_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_NetWtPerCarton','txtTotNWt'," + (iRow) + ") " : " readOnly ") + " "
                    + " maxlength=10 value='" + dNetWtPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 9:         // Packing Details
                    sHTML = "<img name='imgInvoicePackDetails_PackItems_" + (iRow) + "' id='imgInvoicePackDetails_PackItems_" + (iRow) + "' "
                    + " alt='Pack Items'  onclick='javascript:InvoicePackDetails_OpenItemWisePacking(" + iRow + ")' src='../sysImages/wizard.gif' "
                    + " style='cursor: pointer; " + (IsBlank(sPackID) ? "visibility:hidden;" : "") + "' />";
                    break;

                case 10:         // Container
                    sHTML = "<input type='text' name='txtInvoicePackDetails_Container_" + (iRow) + "' id='txtInvoicePackDetails_Container_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_OnContainerCheck(this.value) " : " readOnly ") + " "
                    + " maxlength=50 value='" + Container + "' class='InputBorder questext2' style='width:100px; text-align:left; background-color: transparent;' />";
                    break;
                
                case 11:             // Remove
                    sHTML = "<input type='checkbox' id='chkInvoicePackDetails_Remove_" + iRow + "' name='chkInvoicePackDetails_Remove_" + iRow + "' "
                    + " value='1' " + ((iRemove > 0) ? " checked " : "") + " " + (InvoicePackDetails_Mode > 0 ? "" : " disabled ") + " />";
                    break;

                default:
                    sHTML = "&nbsp;";
                    break;
            } // switch

            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";
            iWidth = ((i == 1 || i == 3) ? "1%" : "1%");
            sAlign = ((i == 0) ? "right" : "center");

            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

        }   // for
    }
    else {
        iRow = InvoicePackDetails_Records;
        objRow = tblInvoicePackDetails.insertRow(iRow);
        InvoicePackDetails_Records++;

        objRow.setAttribute("id", "trInvoicePackDetails_" + iRow + ""); 	//-- assign listindex --//
        objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
        objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

        sRowID = sPackID;
        if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
            sRowID = 'New_' + iRow;

        for (i = 0, iCol = 0; i < InvoicePackDetails_Cols; i++) {
            if ((i == 7 && InvoicePackDetails_PackingApplicable < 1) || (i == 8 && InvoicePackDetails_Mode < 1)) continue;

            objCell = objRow.insertCell(iCol++);

            switch (i) {
                case 0: 	// Sr. No.		
                    sHTML = "&nbsp;<span class='questext2'>" + (iRow - InvoicePackDetails_Heading_Rows + 1) + ".</span>&nbsp;";
                    sHTML += "<input type='hidden' name='hdInvoicePackDetails_PackID_" + (iRow) + "' id='hdInvoicePackDetails_PackID_" + (iRow) + "' value='" + sPackID + "'/>"
                    + "<input type='hidden' name='hdInvoicePackDetails_RowID_" + (iRow) + "' id='hdInvoicePackDetails_RowID_" + (iRow) + "' value='" + sRowID + "'/>";
                    break;
                case 1:         // Dimension
                    sHTML = "";

                    // Length
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Length_" + (iRow) + "' id='txtInvoicePackDetails_Length_" + (iRow) + "' "
                    + " maxlength='10' value='" + dLength + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";

                    sHTML += "<span class='questext2'>&nbsp;x&nbsp;</span>";

                    // Width
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Width_" + (iRow) + "' id='txtInvoicePackDetails_Width_" + (iRow) + "' "
                    + " maxlength='10' value='" + dWidth + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";

                    sHTML += "<span class='questext2'>&nbsp;x&nbsp;</span>";

                    // Height
                    sHTML += "<input type='text' name='txtInvoicePackDetails_Height_" + (iRow) + "' id='txtInvoicePackDetails_Height_" + (iRow) + "' "
                    + " maxlength='10' value='" + dHeight + "' " + ((InvoicePackDetails_Mode > 0) ? " onchange='InvoicePackDetails_CalcCBMValues(" + (iRow) + ",true)' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";

                    break;

                case 2:         // No Of Carton
                    sHTML = "<input type='text' name='txtInvoicePackDetails_NoOfCarton_" + (iRow) + "' id='txtInvoicePackDetails_NoOfCarton_" + (iRow) + "' "
                    + " maxlength='6' value='" + iNoOfCarton + "' " + ((InvoicePackDetails_Mode > 0) ? " onblur='checkInteger(this,0)' onchange='InvoicePackDetails_CalcCartonTotal(" + (iRow) + ")' " : " readOnly ") + " "
                    + " class='InputBorder questext2' style='width:40px; text-align:center; background-color: transparent;' />";
                    break;

                case 3:         // Carton Series
                    sHTML = "";

                    if (InvoicePackDetails_PackingApplicable > 0) {
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries1_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries1_" + (iRow) + "' "
                        + " maxlength='50' value='" + sCartonSeries1 + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:90px; text-align:center; background-color: transparent;' />";
                        sHTML += "<span class='questext2'>&nbsp;to&nbsp;</span>";
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries2_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries2_" + (iRow) + "' "
                        + " maxlength='50' value='" + sCartonSeries2 + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:90px; text-align:center; background-color: transparent;' />";
                    }
                    else {
                        sHTML += "<input type='text' name='txtInvoicePackDetails_CartonSeries_" + (iRow) + "' id='txtInvoicePackDetails_CartonSeries_" + (iRow) + "' "
                        + " maxlength='100' value='" + sCartonSeries + "' " + ((InvoicePackDetails_Mode > 0) ? "" : " readOnly ") + " "
                        + " class='InputBorder questext2' style='width:100%; background-color: transparent;' />";
                    }
                    break;

                case 4:         // CBM
                    sHTML = "<input type='text' name='txtInvoicePackDetails_CBMPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_CBMPerCarton_" + (iRow) + "' "
                    + " readOnly maxlength=10 value='" + dCBMPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 5:         // Gross Weight
                    sHTML = "<input type='text' name='txtInvoicePackDetails_GrossWtPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_GrossWtPerCarton_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_GrossWtPerCarton','txtTotGWt'," + (iRow) + ") " : " readOnly ") + " "
                    + " maxlength=10 value='" + dGrossWtPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 6:         // Net Weight
                    sHTML = "<input type='text' name='txtInvoicePackDetails_NetWtPerCarton_" + (iRow) + "' id='txtInvoicePackDetails_NetWtPerCarton_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_NetWtPerCarton','txtTotNWt'," + (iRow) + ") " : " readOnly ") + " "
                    + " maxlength=10 value='" + dNetWtPerCarton + "' class='InputBorder questext2' style='width:100px; text-align:center; background-color: transparent;' />";
                    break;

                case 7:         // Packing Details
                    sHTML = "<img name='imgInvoicePackDetails_PackItems_" + (iRow) + "' id='imgInvoicePackDetails_PackItems_" + (iRow) + "' "
                    + " alt='Pack Items'  onclick='javascript:InvoicePackDetails_OpenItemWisePacking(" + iRow + ")' src='../sysImages/wizard.gif' "
                    + " style='cursor: pointer; " + (IsBlank(sPackID) ? "visibility:hidden;" : "") + "' />";

                    break;

                case 8:         // Container
                    sHTML = "<input type='text' name='txtInvoicePackDetails_Container_" + (iRow) + "' id='txtInvoicePackDetails_Container_" + (iRow) + "' "
                    + " " + ((InvoicePackDetails_Mode > 0) ? " onchange=InvoicePackDetails_OnContainerCheck(this.value) " : " readOnly ") + " "
                    + " maxlength=50 value='" + Container + "' class='InputBorder questext2' style='width:100px; text-align:left; background-color: transparent;' />";
                    break;
                
                case 9:             // Remove
                    sHTML = "<input type='checkbox' id='chkInvoicePackDetails_Remove_" + iRow + "' name='chkInvoicePackDetails_Remove_" + iRow + "' "
                    + " value='1' " + ((iRemove > 0) ? " checked " : "") + " " + (InvoicePackDetails_Mode > 0 ? "" : " disabled ") + " />";
                    break;

                default:
                    sHTML = "&nbsp;";
                    break;
            } // switch

            objCell.innerHTML = sHTML;
            objCell.noWrap = "nowrap";
            iWidth = ((i == 1 || i == 3) ? "30%" : "1%");
            sAlign = ((i == 0) ? "right" : "center");

            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

        }   // for
    }
    objRow.setAttribute("onclick", "InvoicePackDetails_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
function InvoicePackDetails_SwapRow(PackingApplicable, i, j) {

    if (PackingApplicable == 'True') {
        SwapValueByID('hdInvoicePackDetails_PackID', '', i, j);
        SwapValueByID('hdInvoicePackDetails_ProdID', '', i, j);
        SwapValueByID('hdInvoicePackDetails_SizeID', '', i, j);
        SwapValueByID('hdInvoicePackDetails_RowID', '', i, j);

        SwapValueByID('txtInvoicePackDetails_Length', '', i, j);
        SwapValueByID('txtInvoicePackDetails_Width', '', i, j);
        SwapValueByID('txtInvoicePackDetails_Height', '', i, j);

        SwapValueByID('txtInvoicePackDetails_NoOfCarton', '', i, j);

        SwapValueByID('txtInvoicePackDetails_CartonSeries', '', i, j);
        SwapValueByID('txtInvoicePackDetails_CartonSeries1', '', i, j);
        SwapValueByID('txtInvoicePackDetails_CartonSeries2', '', i, j);

        SwapValueByID('txtInvoicePackDetails_CBMPerCarton', '', i, j);
        SwapValueByID('txtInvoicePackDetails_GrossWtPerCarton', '', i, j);
        SwapValueByID('txtInvoicePackDetails_NetWtPerCarton', '', i, j);

        SwapAttributeByID('imgInvoicePackDetails_PackItems', '', 'visibility', i, j);
        SwapValueByID('chkInvoicePackDetails_Remove', 'chk', i, j);
    }
    else {
        SwapValueByID('hdInvoicePackDetails_PackID', '', i, j);
        SwapValueByID('hdInvoicePackDetails_RowID', '', i, j);

        SwapValueByID('txtInvoicePackDetails_Length', '', i, j);
        SwapValueByID('txtInvoicePackDetails_Width', '', i, j);
        SwapValueByID('txtInvoicePackDetails_Height', '', i, j);

        SwapValueByID('txtInvoicePackDetails_NoOfCarton', '', i, j);

        SwapValueByID('txtInvoicePackDetails_CartonSeries', '', i, j);
        SwapValueByID('txtInvoicePackDetails_CartonSeries1', '', i, j);
        SwapValueByID('txtInvoicePackDetails_CartonSeries2', '', i, j);

        SwapValueByID('txtInvoicePackDetails_CBMPerCarton', '', i, j);
        SwapValueByID('txtInvoicePackDetails_GrossWtPerCarton', '', i, j);
        SwapValueByID('txtInvoicePackDetails_NetWtPerCarton', '', i, j);

        SwapValueByID('txtInvoicePackDetails_Container', '', i, j);

        SwapAttributeByID('imgInvoicePackDetails_PackItems', '', 'visibility', i, j);
        SwapValueByID('chkInvoicePackDetails_Remove', 'chk', i, j);
    }
}
// ================================================================================================

// ============= Save Data ========================================================================
function InvoicePackDetails_Save(PackingApplicable) {
    var i, iCol, str = '', strFldSep = "!~|", IsChecked = 0;

    if (PackingApplicable == 'True') {
        for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {

            str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdInvoicePackDetails_RowID_' + i)
		    + strFldSep + GetValueByID('hdInvoicePackDetails_ProdID_' + i)
		    + strFldSep + GetValueByID('hdInvoicePackDetails_SizeID_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Length_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Width_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Height_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries1_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries2_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CBMPerCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_GrossWtPerCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_NetWtPerCarton_' + i)
		    + strFldSep + i
		    + strFldSep + GetValueByID('chkInvoicePackDetails_Remove_' + i, 'nchk');
        }
    }
    else {
        for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {

            str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdInvoicePackDetails_RowID_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Length_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Width_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_Height_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries1_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CartonSeries2_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_CBMPerCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_GrossWtPerCarton_' + i)
		    + strFldSep + GetValueByID('txtInvoicePackDetails_NetWtPerCarton_' + i)
		    + strFldSep + i
		    + strFldSep + GetValueByID('chkInvoicePackDetails_Remove_' + i, 'nchk')
            + strFldSep + GetValueByID('txtInvoicePackDetails_Container_' + i)
            ;
        }
    }
    SetValueByID('hdInvoicePackDetails_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function InvoicePackDetails_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnInvoicePackDetails_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = InvoicePackDetails_ListIndex <= InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records;
    }

    oObj = GetObjectByID('btnInvoicePackDetails_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = InvoicePackDetails_ListIndex <= InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records;
    }

    oObj = GetObjectByID('btnInvoicePackDetails_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = InvoicePackDetails_ListIndex < InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records - 1;
    }

    oObj = GetObjectByID('btnInvoicePackDetails_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = InvoicePackDetails_ListIndex < InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records - 1;
    }

    oObj = GetObjectByID('btnInvoicePackDetails_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = InvoicePackDetails_ListIndex < InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records;
    }
}
function InvoicePackDetails_ShuffleRow(PackingApplicable,sOffset) {
    var i, j, sNewIndex = 0, oTxt, sVal;
    // ------- Validate ListIndex --------------------------------------
    if (InvoicePackDetails_ListIndex < InvoicePackDetails_Heading_Rows) InvoicePackDetails_ListIndex = InvoicePackDetails_Heading_Rows;
    if (InvoicePackDetails_ListIndex >= InvoicePackDetails_Records) InvoicePackDetails_ListIndex = InvoicePackDetails_Records - 1;
    if (InvoicePackDetails_ListIndex < InvoicePackDetails_Heading_Rows || InvoicePackDetails_ListIndex >= InvoicePackDetails_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(InvoicePackDetails_ListIndex - InvoicePackDetails_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + InvoicePackDetails_Heading_Rows - 1;
        if (sNewIndex < InvoicePackDetails_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(InvoicePackDetails_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(InvoicePackDetails_Records - 1); }
    else // Up or Down
    { sNewIndex = InvoicePackDetails_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < InvoicePackDetails_Heading_Rows) sNewIndex = InvoicePackDetails_Heading_Rows;
    if (sNewIndex >= InvoicePackDetails_Records) sNewIndex = InvoicePackDetails_Records - 1;
    if (sNewIndex < InvoicePackDetails_Heading_Rows || sNewIndex >= InvoicePackDetails_Records || sNewIndex == InvoicePackDetails_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < InvoicePackDetails_ListIndex) {            // Moving Up
        for (i = InvoicePackDetails_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            InvoicePackDetails_SwapRow(PackingApplicable,i, j);
        }
    }
    else {          // Moving Down
        for (i = InvoicePackDetails_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            InvoicePackDetails_SwapRow(PackingApplicable,i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    InvoicePackDetails_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkInvoicePackDetails_Day_0_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================

// ============= Add A Row ========================================================================
// ------- Add A Row -----------------------------------------------
function InvoicePackDetails_AddRow(PackingApplicable, jCalledFrom) {
    if (PackingApplicable == 'True') {
        InvoicePackDetails_addItem(PackingApplicable, '', '', '', '', 0, 0, 0, 0, '', '', '', 0, 0, 0, 0);
        if (jCalledFrom < 2) return;

        // --- Focus on New Row ----------------
        InvoicePackDetails_SetIndex(getInteger(InvoicePackDetails_Records) - 1);
        SetAttributeByID('txtInvoicePackDetails_Length_' + (getInteger(InvoicePackDetails_Records) - 1), '', 'select', '');
    }
    else {
        InvoicePackDetails_addItem(PackingApplicable, '', '', '', '', 0, 0, 0, 0, '', '', '', 0, 0, 0, 0, 0, '');
        if (jCalledFrom < 2) return;

        // --- Focus on New Row ----------------
        InvoicePackDetails_SetIndex(getInteger(InvoicePackDetails_Records) - 1);
        SetAttributeByID('txtInvoicePackDetails_Length_' + (getInteger(InvoicePackDetails_Records) - 1), '', 'select', '');
    }
}
//------------------------------------------------------------------

// ------- Open Item wise Packing ----------------------------------
function InvoicePackDetails_OpenItemWisePacking(iRow) {
    var sPackID = GetValueByID('hdInvoicePackDetails_PackID_' + iRow);
    if (!IsBlank(sPackID)) 
        jsCallMasterForm('INVPACKE', sPackID);
}

//------------------------------------------------------------------

// ------- Generate Carton Series ----------------------------------
function InvoicePackDetails_GenerateCartonSeries() {
    var i, iStart = 1, sVal, sPrefix, sSuffix;

    sPrefix = allTrim(GetValueByID('txtCartonSeriesPrefix'));
    sSuffix = allTrim(GetValueByID('txtCartonSeriesSuffix'));

    for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {
        if (GetValueByID('chkInvoicePackDetails_Remove_' + i, 'chk')) continue;

        sVal = sPrefix + iStart + sSuffix;
        SetValueByID('txtInvoicePackDetails_CartonSeries1_' + i, '', sVal);

        iStart += getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i)) - 1;

        sVal = sPrefix + iStart + sSuffix;
        SetValueByID('txtInvoicePackDetails_CartonSeries2_' + i, '', sVal);

        iStart += 1;
    }
}
// -----------------------------------------------------------------
// ================================================================================================

// ============= Calculations =====================================================================
// ------- On Dimension Unit Changed -------------------------------
function InvoicePackDetails_OnDimensionUnitChanged(sSelectedValue) {

    SetRadioLabelByID('rdBoxDimnUnit', 'hdBoxDimnUnit', sSelectedValue);

    for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {
        InvoicePackDetails_CalcCBMValues(i, false);
    }
    InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_CBMPerCarton', 'txtTotCBM', 0);
}
// -----------------------------------------------------------------

// ------- Calculate CBM -------------------------------------------
function InvoicePackDetails_CalcCBMValues(iRow, bCalcTotal) {
    SetValueByID('txtInvoicePackDetails_Length_' + iRow, '', getNumeric(GetValueByID('txtInvoicePackDetails_Length_' + iRow)));
    SetValueByID('txtInvoicePackDetails_Width_' + iRow, '', getNumeric(GetValueByID('txtInvoicePackDetails_Width_' + iRow)));
    SetValueByID('txtInvoicePackDetails_Height_' + iRow, '', getNumeric(GetValueByID('txtInvoicePackDetails_Height_' + iRow)));

    var dCBMPerCarton = getNumeric(GetValueByID('txtInvoicePackDetails_Length_' + iRow))
        * getNumeric(GetValueByID('txtInvoicePackDetails_Width_' + iRow))
        * getNumeric(GetValueByID('txtInvoicePackDetails_Height_' + iRow));

    if (getInteger(GetValueByID('hdBoxDimnUnit')) > 0) dCBMPerCarton = dCBMPerCarton * (2.54 * 2.54 * 2.54);
    dCBMPerCarton = dCBMPerCarton / (100 * 100 * 100);

    if (AjaxObj != null) dCBMPerCarton = roundfloat(dCBMPerCarton, 3);

    SetValueByID('txtInvoicePackDetails_CBMPerCarton_' + iRow, '', dCBMPerCarton);

    if (bCalcTotal) InvoicePackDetails_CalcPackTotal('txtInvoicePackDetails_CBMPerCarton', 'txtTotCBM', iRow);
}
// -----------------------------------------------------------------

// ------- Calculate Totals ----------------------------------------
function InvoicePackDetails_CalcPackTotal(sFld, sTFld, iRow) {
    var dTotal = 0;

    SetValueByID(sFld + '_' + iRow, '', getNumeric(GetValueByID(sFld + '_' + iRow)));

    for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {
        if (GetValueByID('chkInvoicePackDetails_Remove_' + i, 'chk')) continue;
        dTotal += getNumeric(GetValueByID(sFld + '_' + i)) * getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i));
    }
    if (AjaxObj != null) dTotal = roundfloat(dTotal, 3);

    InvoicePackDetails_OnTotalValueCalc(sTFld, dTotal);
}
// -----------------------------------------------------------------

// ------- Focus on New Index --------------------------------------
function InvoicePackDetails_CalcCartonTotal(iRow) {
    var iTPack = 0, dTCBM = 0, dTGWt = 0, dTNWt = 0;

    SetValueByID('txtInvoicePackDetails_NoOfCarton_' + iRow, '', getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + iRow)));

    for (i = InvoicePackDetails_Heading_Rows; i < InvoicePackDetails_Records; i++) {
        if (GetValueByID('chkInvoicePackDetails_Remove_' + i, 'chk')) continue;
        iTPack += getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i));
        dTCBM += getNumeric(GetValueByID('txtInvoicePackDetails_CBMPerCarton_' + i)) * getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i));
        dTGWt += getNumeric(GetValueByID('txtInvoicePackDetails_GrossWtPerCarton_' + i)) * getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i));
        dTNWt += getNumeric(GetValueByID('txtInvoicePackDetails_NetWtPerCarton_' + i)) * getNumeric(GetValueByID('txtInvoicePackDetails_NoOfCarton_' + i));
    }     
    if (AjaxObj != null) {
        iTPack = roundfloat(iTPack, 0);
        dTCBM = roundfloat(dTCBM, 3);
        dTGWt = roundfloat(dTGWt, 3);
        dTNWt = roundfloat(dTNWt, 3);
    }

    InvoicePackDetails_OnTotalValueCalc('txtTotCarton', iTPack);
    InvoicePackDetails_OnTotalValueCalc('txtTotCBM', dTCBM);
    InvoicePackDetails_OnTotalValueCalc('txtTotGWt', dTGWt);
    InvoicePackDetails_OnTotalValueCalc('txtTotNWt', dTNWt);
}
// -----------------------------------------------------------------

// ------- Compute Totals ------------------------------------------
function InvoicePackDetails_OnTotalValueCalc(sFld, sVal) {
    SetValueByID(sFld + 'Old', '', sVal);
    if (getNumeric(GetValueByID(sFld + 'Dirty')) < 1)
        SetValueByID(sFld, '', sVal);
}
// -----------------------------------------------------------------

// ------- Feed Totals ---------------------------------------------
function InvoicePackDetails_OnTotalValueFed(sFld) {
    var oTxt, dOldValue, IsChanged;

    oTxt = GetObjectByID(sFld);
    if (oTxt == null) return;

    dOldValue = getNumeric(GetValueByID(sFld + 'Old'));

    oTxt.value = getNumeric(oTxt.value);
    if (getNumeric(oTxt.value) <= 0 && dOldValue > 0) oTxt.value = dOldValue;

    IsChanged = (getNumeric(oTxt.value) > 0 && dOldValue > 0 && getNumeric(oTxt.value) != dOldValue);

    SetValueByID(sFld + 'Dirty', '', (IsChanged ? 1 : 0));
    SetAttributeByID(sFld, '', 'fontWeight', (IsChanged ? 'bold' : 'normal'));
}

// -----------------------------------------------------------------
// ================================================================================================
