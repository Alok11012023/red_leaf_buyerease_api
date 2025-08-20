// ============= Constants ========================================================================
//------ Constants ------//
var tblPOItemEntryItemMatrix = null;
var POItemEntryItemMatrix_Cols = 0;
var POItemEntryItemMatrix_Heading_Rows = 0;
var POItemEntryItemMatrix_Records = 0;

var POItemEntryItemMatrix_ListIndex = -1;
var POItemEntryItemMatrix_Mode = 0;
var POItemEntryItemMatrix_ScreenType = 0;
var POItemEntryItemMatrix_SizeCount = 0;
var POItemEntryItemMatrix_Set = 0;
var POItemEntryItemMatrix_TnAOwner = 0;
var POItemEntryItemMatrix_ShowItemImage = 0;
var POItemEntryItemMatrix_ShowCommercial = 0;
var POItemEntryItemMatrix_POTypeID = 0;
var POItemEntryItemMatrix_IsColorWiseStyle = 0;
function POItemEntryItemMatrix_setVars(iMode, iScreenType, iSet, iTnAOwner, iShowItemImage, iShowCommercial, iPOTypeID, IsEnableMRP,IsColorWiseStyle) {
    var sVal;

    POItemEntryItemMatrix_Mode = iMode;
    POItemEntryItemMatrix_ScreenType = iScreenType;
    POItemEntryItemMatrix_Set = iSet;
    POItemEntryItemMatrix_TnAOwner = iTnAOwner;
    POItemEntryItemMatrix_ShowItemImage = iShowItemImage;
    POItemEntryItemMatrix_ShowCommercial = iShowCommercial;
    POItemEntryItemMatrix_POTypeID = iPOTypeID;
    POItemEntryItemMatrix_IsColorWiseStyle = IsColorWiseStyle;
    tblPOItemEntryItemMatrix = GetObjectByID('POItemEntryItemMatrix_Table');
    
    // ------- Put Heading ---------------------------------------------
    sVal = "Sr. No.|Comments";
    if (POItemEntryItemMatrix_Mode > 0) sVal += "|Remove";

    sVal = "&nbsp;"
        + "|<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('ITEMNAV') >Item<br />Code</a>"
        + "|Particulars"
        + "|<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('010') >Color</a>";

    if(iPOTypeID > 20) sVal += "|Price";

    sVal += "|Qty<br />per<br />Set|Total<br />Qty|MRP|T n A";
    
    // Size Columns
    if (SetSizesArray != undefined && SetSizesArray != null) {
        POItemEntryItemMatrix_SizeCount = SetSizesArray.length;
        for (i = 0; i < SetSizesArray.length; i++) {
            sVal += "|" + SetSizesArray[i].ds
            + "<input type='hidden' name='hdSetSizeID' id='hdSetSizeID' value='" + SetSizesArray[i].id + "' />"
        }
    }

    POItemEntryItemMatrix_putHeading(sVal, IsEnableMRP);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function POItemEntryItemMatrix_SetIndex(iNewIndex) {
    if (iNewIndex == POItemEntryItemMatrix_ListIndex) return;
    POItemEntryItemMatrix_ListIndex = iNewIndex;
    jsTableSelectRow(tblPOItemEntryItemMatrix, iNewIndex, POItemEntryItemMatrix_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function POItemEntryItemMatrix_putHeading(sHeading, IsEnableMRP) {
    if (tblPOItemEntryItemMatrix == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblPOItemEntryItemMatrix.rows[0];
	if (objRow == undefined) {
	    objRow = tblPOItemEntryItemMatrix.insertRow(POItemEntryItemMatrix_Records);
	    POItemEntryItemMatrix_Records++;
	}
	POItemEntryItemMatrix_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	POItemEntryItemMatrix_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		if (i == 3) {
		    objCell.setAttribute("id", "tdPOItemEntryItemMatrix_ColorColumn_" + 0);
		    if (POItemEntryItemMatrix_IsColorWiseStyle > 0) {objCell.style.display = "none"; }
		}
		if (i == 6)
		    objCell.style.display = ((IsEnableMRP == 0) ? "none" : ""); 

		iWidth = ((i == 2) ? "10%" : "2%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function POItemEntryItemMatrix_addItem(sPOItemDtlID, sItemID, sItemNo, sItemDescr, sColorID, sColorDescr, iIsColor,
        dItemPrice, iQtySet, iOrderQty, iQCSet, sTnAID, sTnAEndDt, sTnAMsg, sSizeString, sItemSizeComboString,IsEnableMRP,sMRPMsg,sPOMRPHdrID) {
    if (tblPOItemEntryItemMatrix == null) return;

    var i, iCol, iRow, iVal, sVal, sVal2, sHTML, sAlign, iWidth, objRow, objCell, aSzIDs;

    POItemEntryItemMatrix_Cols = 2 + ((POItemEntryItemMatrix_Mode > 0) ? 1 : 0);

    iRow = POItemEntryItemMatrix_Records;
    objRow = tblPOItemEntryItemMatrix.insertRow(iRow);
    POItemEntryItemMatrix_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPOItemDtlID == undefined || sPOItemDtlID == null || IsBlank(sPOItemDtlID))
        sPOItemDtlID = 'New_' + iRow;
    aSzIDs = sSizeString.split('|');

    for (i = 0, iCol = 0; i < 9 + POItemEntryItemMatrix_SizeCount; i++) {  // Check conditions i<9 instead of i<8 for Devine Sourcing on 30-Apr-2015 By Amit Tiwari
        if (i == 4 &&  POItemEntryItemMatrix_POTypeID < 20) continue;
        objCell = objRow.insertCell(iCol);
        iCol++;
        switch (i) {
            case 0: 			// Sr. No.
                iWidth = "1%"; sAlign = "right";
                sHTML = (iRow - POItemEntryItemMatrix_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdSubItemNo' name='hdSubItemNo' value='" + strTrans(sItemNo, "'", "&#039;") + "' />"
                    + "<input type='hidden' id='txtSubItemDescr' name='txtSubItemDescr' value='" + strTrans(sItemDescr, "'", "&#039;") + "' />"
                    + "<input type='hidden' id='hdSubItemCode' name='hdSubItemCode' value='" + sItemID + "' />"
                    + "<input type='hidden' id='hdColorID' name='hdColorID' value='" + sColorID + "' />"
                    + "<input type='hidden' id='hdIsColor' name='hdIsColor' value='" + iIsColor + "' />"
                    + "<input type='hidden' id='hdItemQCQty' name='hdItemQCQty' value='" + iQCSet + "' />"
                    + "<input type='hidden' id='hdRowIDItem' name='hdRowIDItem' value='" + sPOItemDtlID + "' />";
                break;
            case 1: 			// Item No
                iWidth = "1%"; sAlign = "left";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('SET','" + sItemID + "') >" + sItemNo + "</a>";
                break;
            case 2: 			// Item Descrption
                iWidth = "10%"; sAlign = "left";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('SET','" + sItemID + "') >" + strTrans(sItemDescr, '\n', '<br>') + "</a>";
                if (POItemEntryItemMatrix_ShowItemImage > 0) {
                    sHTML += "<br /><img name='imgDtlItemImg_" + sPOItemDtlID + "' id='imgDtlItemImg_" + sPOItemDtlID + "' "
                        + " src='../sysImages/blank.gif' "
                        + " style='cursor: pointer' alt='" + strTrans(sItemDescr, '\n', '<br>') + "' "
                        + " onclick=javascript:jsCallMasterForm('SET','" + sItemID + "') />";
                }
                break;
            case 3: 			// Color
                iWidth = "1%"; sAlign = "left";
                objCell.noWrap = "nowrap";
                objCell.setAttribute("id", "tdPOItemEntryItemMatrix_ColorColumn_" + iRow);
                sHTML = "<input type=text name=txtColorDescr id=txtColorDescr value='" + ((iIsColor > 0) ? strTrans(sColorDescr, "'", "&#039;") : "N.A.") + "' readOnly class='InputNoBorder questext2' style='background-color:transparent;width:80px'>";
                if (POItemEntryItemMatrix_Mode > 0 && iIsColor > 0 && IsBlank(sTnAEndDt))
                    sHTML += "<IMG style='cursor: pointer'  alt='' onclick='javascript:OpenColorHelp(" + iRow + ")' src='../sysImages/help.gif' name='imgCol' id='imgCol' />";
                // objCell.style.display = element.rows(0).cells(3).style.display;
                

                break;
            case 4: 			// Item Price
                iWidth = "1%"; sAlign = "center";
                sHTML = "<input type='text' name='txtItemPrice' id='txtItemPrice' value='" + dItemPrice + "' "
                    + " " + ((POItemEntryItemMatrix_Mode > 0) ? " maxlength=10 onblur='checkNumeric(this,0)' " : " readOnly ") + " "
                    + " class='InputNoBorder questext2' style='width:90px;Text-Align:center;background-color:transparent;" + ((POItemEntryItemMatrix_ShowCommercial > 0) ? "" : "visibility:hidden") + "' />";
                break;

            case 5: 			// Qty per set
                iWidth = "1%"; sAlign = "center";
                sHTML = "<input type='text' name='txtItemQty' id='txtItemQty' value='" + iQtySet + "' "
                    + " " + ((POItemEntryItemMatrix_Set < 1 && POItemEntryItemMatrix_Mode > 0) ? " maxlength=6 onblur='CalcOrderQty(" + iRow + ")' " : "  readOnly ") + " "
                    + " class='InputNoBorder questext2' style='width:40px;Text-Align:center;background-color:transparent;' />";
                break;
            case 6: 			// Order Qty 
                iWidth = "1%"; sAlign = "center";
                sHTML = "<input type='text' name='txtItemOrderQty' id='txtItemOrderQty' value='" + iOrderQty + "' "
                    + " " + ((POItemEntryItemMatrix_Mode > 0) ? " maxlength=10 onblur='checkNumeric(this,0)' " : " readOnly ") + " "
                    + " class='InputNoBorder questext2' style='width:70px;Text-Align:center;background-color:transparent;' />";
                break;

            case 7: 			// MRP
                iWidth = "1%"; sAlign = "center";
                // If Add Mode
                if (sPOItemDtlID.substring(0, 3) == 'New' || IsBlank(sPOItemDtlID))
                { sHTML = "&nbsp;"; break; }

                if (IsEnableMRP != '1')
                { sHTML = "&nbsp;"; break; }
                // If BOM is missing
                if (!IsBlank(sMRPMsg)) {
                    sHTML = "<a class='ErrorMessage' href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',1,'" + sPOMRPHdrID + "') >" + sMRPMsg + "</a>&nbsp;";
                    sHTML += "<img src='../sysimages/OrderTracking1.png' style='cursor: pointer' alt='General Order Tracking' onclick=javascript:jsCallMasterForm('GOT','" + sPOMRPHdrID + "') />";
                break; }
               
                // If MRP is yet not Generated
                if (IsBlank(sMRPMsg)) {
                    sHTML = "<a class='AncHomePage' href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',0) >Generate</a>&nbsp;";                    
                    break;
                }

            case 8: 			// TnA
                iWidth = "1%"; sAlign = "center";
                // If Add Mode
                if (sPOItemDtlID.substring(0, 3) == 'New' || IsBlank(sPOItemDtlID))
                { sHTML = "&nbsp;"; break; }

                // If Team, Ex Factory is missing
                if (!IsBlank(sTnAMsg))
                { sHTML = "<span class='ErrorMessage XXSmall'>" + sTnAMsg + "</span>&nbsp;"; break; }

                // --- If Production Route is missing ---------
                if (IsBlank(sTnAID))
                { sHTML = "<a class='ErrorMessage XXSmall'  href=javascript:jsCallMasterForm('SET','" + sItemID + "') >Production Route missing</a>&nbsp;"; break; }

                // If TnA is yet not Generated
                if (IsBlank(sTnAEndDt)) {
                    if (POItemEntryItemMatrix_TnAOwner > 0)
                        sHTML = "<a class='AncHomePage' href=javascript:jsCallMasterForm('NEW_CAL','" + sPOItemDtlID + "','" + (POItemEntryItemMatrix_POTypeID > 50 ? "302016000" : "301016000") + "') >Generate</a>&nbsp;";
                    else sHTML = "&nbsp;"
                    break;
                }

                // --- Open TnA -------------------------------
                sHTML = "<a class='AncHomePage' href=javascript:jsCallMasterForm('CAL','" + sPOItemDtlID + "','" + (POItemEntryItemMatrix_POTypeID > 50 ? "302016000" : "301016000") + "') >" + sTnAEndDt + "</a>&nbsp;";
                sHTML += "<img src='../sysimages/wizard.gif' style='cursor: pointer' alt='PO TnA Wizard...' onclick=javascript:jsCallMasterForm('POTNAWIZ','" + sPOItemDtlID + "','" + (POItemEntryItemMatrix_POTypeID > 50 ? "302016000" : "301016000") + "') />";
                break;

            default: 		// Any column
                iWidth = "1%"; sAlign = "center"; sVal = ""; sHTML = "";
                //alert(sItemSizeComboString);
                if (IsBlank(sItemSizeComboString)) sHTML += "-";
                // Check conditions i-8 instead of i-7 for Devine Sourcing on 30-Apr-2015 By Amit Tiwari Start
                else {
                    sVal = ""; sVal2 = "ItemSizeID_" + (i - 8) + "_" + (iRow - 1) + "";
                    if (POItemEntryItemMatrix_Mode > 0 && iRow > POItemEntryItemMatrix_Heading_Rows && POItemEntryItemMatrix_Set < 1)
                        sVal = "onchange=SetComboBoxByID('cbo" + sVal2 + "','hd" + sVal2 + "')";
                    sHTML += jsBuildComboString("cbo" + sVal2, sItemSizeComboString, ((aSzIDs.length > i - 8) ? aSzIDs[i - 8] : ""), (IsBlank(sVal) ? 0 : 2), "50px", true, sVal);
                }
                sHTML += "<input type='hidden' id='hd" + sVal2 + "' name='hd" + sVal2 + "' value='" + ((aSzIDs.length > i - 8) ? aSzIDs[i - 8] : "") + "' />";     // ((aSzIDs.length > (i - 7)) ? aSzIDs[i - 7] : "")
                break;
        } // switch
        if ((IsEnableMRP == 0) && (i == 7)) {
            objCell.innerHTML = sHTML;
            objCell.style.display = "none";
        }
        // Check conditions i-8 instead of i-7 for Devine Sourcing on 30-Apr-2015 By Amit Tiwari End
        else {
            objCell.innerHTML = sHTML;
            jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
            jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
        }

        if (POItemEntryItemMatrix_IsColorWiseStyle > 0 && i == 3) { objCell.style.display = "none"; }

    }   // for
    objRow.setAttribute("onclick", "POItemEntryItemMatrix_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function POItemEntryItemMatrix_HideColumn(sCol, bShow) {
    var i;

    for (i = 0; i < POItemEntryItemMatrix_Records; i++) {
        SetAttributeByID(sCol + '_' + i, '', 'display', (bShow ? '' : "none"));
    }

}

function POItemEntryItemMatrix_ItemSelected() {
    var strItemID, strItem;
	var arrText, arrTemp, strValue;

	// ----- Fetch Selected Value ------------------------------------
	strItem = GetValueByID('hdSetItem');
	strItemID = GetValueByID('hdSetitemids');
	SetValueByID('hdSetItem', '', ''); SetValueByID('hdSetitemids', '', '');
	if (IsBlank(strItemID)) return;

	arrText = strItem.split("|");
	if(arrText.length < 2) return;

	arrTemp = arrText[1].split("~");
	if (arrTemp.length < 5) return;

    POItemEntryItemMatrix_addItem('', arrTemp[3], arrTemp[0], arrTemp[1], '','', getNumeric(arrTemp[4]), 0.00, 1, getNumeric(GetValueByID('txtOrderQty')), 0, '', '', '', '', '',0,'');
    
    if(getInteger(arrTemp[4]) > 0) POItemEntryItemMatrix_HideColumn('tdPOItemEntryItemMatrix_ColorColumn',true);

    // --- Focus on New Row ----------------
    POItemEntryItemMatrix_SetIndex(POItemEntryItemMatrix_Records - 1);

}
// ================================================================================================
	