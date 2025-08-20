
var MRPCSMaterial_ScreenType = 0;
var MRPCSMaterial_OptionID = '';
var MRPCSMaterial_IsBOMColorSizeApplicability = 0;
var MRPCSMaterial_Mode = 0;
var MRPCSMaterial_MRPPackCalculation = 0;
var MRPCSMaterial_InnerItemTypeID = '';
var MRPCSMaterial_MaterItemTypeID = '';
var MRPCSMaterial_PackMatCount = 3;
var MRPCSMaterial_CalFormulaCount = 0;
var MRPCSMaterial_MatTypeString = "";
function Common_SetVar(sMatTypeString) {
    MRPCSMaterial_MatTypeString = sMatTypeString;
    
}
function MRPCSMAT_setVars(TblTypeID,iMode, iScreenType, iCsType, iIsBOMColorSizeApplicability, sOptionID, iPackCalculation) {
    var sVal;
    MRPCSMaterial_Mode = iMode;
    MRPCSMaterial_ScreenType = iScreenType;
    MRPCSMaterial_CSType = iCsType;
    MRPCSMaterial_OptionID = sOptionID;
    MRPCSMaterial_IsBOMColorSizeApplicability = iIsBOMColorSizeApplicability;
   
    MRPCSMaterial_MRPPackCalculation = iPackCalculation;
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
  
    // ------- Put Heading ---------------------------------------------


    sVal = "Sr.|<input type='checkBox' name='chkMRPCSMaterial_SelectAll_" + TblTypeID + "' id='chkMRPCSMaterial_SelectAll_" + TblTypeID + "' onclick=javaSCRIPT:MRPCSMaterial_SetArrayValueByID(this.checked,'" + TblTypeID + "') style='visibility:hidden' />"
           + "|Code|Particulars|Rate|Calculation|Weight(Kg.)|Consumption|Total Qty|Value|";
   
    MRPCSMaterial_putHeading(sVal, TblObj, TblTypeID);
    // -----------------------------------------------------------------
}

function MRPCSMaterial_putHeading(sHeading, TblObj, TblTypeID) {
    if (TblObj == null) return;

    var i, iWidth, objRow, objCell, aCells,ColLenght;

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

        if (i == 5)
            objCell.setAttribute("id", "tdCalFormula_" + TblTypeID + "_" + 0);

       // iWidth = ((i == 10) ? "20%" : (i == 3 ? "10%" : "5%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
function MRPCSMaterial_SetIndex(TblTypeID, iNewIndex) {
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    if (iNewIndex >= Tr_index) return;
    if (iNewIndex == Tr_index) return;
    jsTableSelectRow(TblObj, iNewIndex, 1);
}

function MRPCSMaterial_addItem(TblTypeID, sRowID, iSeqNo, sRate, dBaseConsumption, dWastePage, sConsumption, sComponentValue, iCompValueModified, iCompFormula, sCompID, sCompDescr,
        sItemTypeID, sItemNo, sCategoryID, sCategoryDs, iIsColor, iIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, iPackType,
        sCalFormulaID, sCalFormulaDs, dCalFormulaL, dCalFormulaW, dCalFormulaH, dCalFormulaNo, iIsIncluded, sAddOnInfo, iNumVal1, iNumVal2, iNumVal3, sColorSizeDetails, sWeight, iSupplier, sSupplierName, sRMaterialID, sRMaterialDescr, sBuy, sPackingMatCalType, sPackingMatCalValue, RMaterialQty, ItemOrderQty, iTotalQty, IsVPO, RawMaterialString, iCheckDuplicate) {
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length, TotalQty;
    
    var  i, iRow, iVal, sVal, bVal, NewInputMaterialDsc, NewInputMaterialIDs, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, sVal1, sVal2, sDspStyle, aRow, iColorCount = 0, iSizeCount = 0, iSelectedPackType;
    if (sSupplierName == undefined || sSupplierName == null) sSupplierName = '';

    if (iCheckDuplicate != undefined && iCheckDuplicate == 1) {
        var sKeyRow;
        sKeyRow = sCompID;
        sKeyRow += "|" + sColorID;
        sKeyRow += "|";
        sKeyRow += "|" + getNumeric(dCalFormulaL);
        sKeyRow += "|" + getNumeric(dCalFormulaW);
        sKeyRow += "|" + getNumeric(dCalFormulaH);
        if (IsDuplicateMat(TblTypeID, sKeyRow,Tr_index) == true)
            return;
    }
 
    iRow = Tr_index;
    objRow = TblObj.insertRow(iRow);
  

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    NewInputMaterialDsc = GetValueByID('hdNewInputMaterialDsc');
    NewInputMaterialIDs = GetValueByID('hdNewInputMaterialIDs');
    if (NewInputMaterialDsc == undefined || NewInputMaterialDsc == null || IsBlank(NewInputMaterialDsc)) {
        NewInputMaterialDsc = GetValueByID('hdOldInputMaterialDsc');
        NewInputMaterialIDs = GetValueByID('hdOldInputMaterialIDs');
    }
    NewInputMaterialDsc = NewInputMaterialDsc + "~" + sCompDescr;
    NewInputMaterialIDs = NewInputMaterialIDs + "~" + sCompID + "|" + "0";
    SetValueByID('hdNewInputMaterialDsc', '', NewInputMaterialDsc); SetValueByID('hdNewInputMaterialIDs', '', NewInputMaterialIDs);

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (Tr_index);
    if (getInteger(sCalFormulaID) > 0) MRPCSMaterial_CalFormulaCount += 1;
    iSelectedPackType = -1;
    if (getInteger(sItemTypeID) == 71) {
        if (MRPCSMaterial_PackMatCount > 0) MRPCSMaterial_PackMatCount--;
        iSelectedPackType = ((iPackType < 0) ? MRPCSMaterial_PackMatCount : iPackType);
    }
    if (getInteger(sItemTypeID) > 2)
        TotalQty = roundfloat(iTotalQty);
    else
        TotalQty = iTotalQty;
  //  iTotalQty = (sConsumption * getNumeric(GetValueByID('hdOverageValue')));
  //  if (getInteger(TblTypeID) == 12) {
   //     iTotalQty = (sConsumption * getNumeric(ItemOrderQty));
 //   }
   // if (getInteger(TblTypeID) == 71 || getInteger(TblTypeID) == 12) { if (getInteger(sPackingMatCalType) > 0) { iTotalQty = getNumeric(iTotalQty) / getNumeric(sPackingMatCalValue); } else { iTotalQty = getNumeric(iTotalQty) * getNumeric(sPackingMatCalValue); } iTotalQty = Math.ceil(iTotalQty); }
    //sComponeniTotalQtytValue = (iTotalQty * sRate);
    //  iTotalQty = roundfloat(iTotalQty, 4);

    for (i = 0; i < 12; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (Tr_index) + ".&nbsp;</span>";

                sHTML += "<input type='hidden' name='hdComponentDescr_" + TblTypeID + "_" + iRow + "' id='hdComponentDescr_" + TblTypeID + "_" + iRow + "' value='" + sCompDescr + "' />"
                    + "<input type='hidden' name='hdComponentID_" + TblTypeID + "_" + iRow + "' id='hdComponentID_" + TblTypeID + "_" + iRow + "' value='" + sCompID + "' />"
                    + "<input type='hidden' name='hdIsVPO_" + TblTypeID + "_" + iRow + "' id='hdIsVPO_" + TblTypeID + "_" + iRow + "' value='" + IsVPO + "' />"
                    + "<input type='hidden' name='hdRowID_" + TblTypeID + "_" + iRow + "' id='hdRowID_" + TblTypeID + "_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' name='hdComponentFormula_" + TblTypeID + "_" + iRow + "' id='hdComponentFormula_" + TblTypeID + "_" + iRow + "' value='" + iCompFormula + "' />"
                    + "<input type='hidden' name='hdComponentValueModified_" + TblTypeID + "_" + iRow + "' id='hdComponentValueModified_" + TblTypeID + "_" + iRow + "' value='" + iCompValueModified + "' />"
                    + "<input type='hidden' name='hdIsColor_" + TblTypeID + "_" + iRow + "' id='hdIsColor_" + TblTypeID + "_" + iRow + "' value='" + iIsColor + "' />"
                    + "<input type='hidden' name='hdIsSize_" + TblTypeID + "_" + iRow + "' id='hdIsSize_" + TblTypeID + "_" + iRow + "' value='" + iIsSize + "' />"
                    + "<input type='hidden' name='hdColorID_" + TblTypeID + "_" + iRow + "' id='hdColorID_" + TblTypeID + "_" + iRow + "' value='" + sColorID + "' />"
                    + "<input type='hidden' name='hdItemTypeID_" + TblTypeID + "_" + iRow + "' id='hdItemTypeID_" + TblTypeID + "_" + iRow + "' value='" + sItemTypeID + "' />"
                    + "<input type='hidden' name='hdItemNo_" + TblTypeID + "_" + iRow + "' id='hdItemNo_" + TblTypeID + "_" + iRow + "' value='" + sItemNo + "' />"
                    + "<input type='hidden' name='hdCategoryID_" + TblTypeID + "_" + iRow + "' id='hdCategoryID_" + TblTypeID + "_" + iRow + "' value='" + sCategoryID + "' />"
                    + "<input type='hidden' name='hdCategoryDs_" + TblTypeID + "_" + iRow + "' id='hdCategoryDs_" + TblTypeID + "_" + iRow + "' value='" + sCategoryDs + "' />"
                    + "<input type='hidden' name='hdUnitID_" + TblTypeID + "_" + iRow + "' id='hdUnitID_" + TblTypeID + "_" + iRow + "' value='" + sUnitID + "' />"
                    + "<input type='hidden' name='hdUnitDs_" + TblTypeID + "_" + iRow + "' id='hdUnitDs_" + TblTypeID + "_" + iRow + "' value='" + sUnitDs + "' />"
                    + "<input type='hidden' name='hdCalFormulaID_" + TblTypeID + "_" + iRow + "' id='hdCalFormulaID_" + TblTypeID + "_" + iRow + "' value='" + sCalFormulaID + "' />"
                    + "<input type='hidden' name='hdCalFormulaDs_" + TblTypeID + "_" + iRow + "' id='hdCalFormulaDs_" + TblTypeID + "_" + iRow + "' value='" + sCalFormulaDs + "' />"
                    + "<input type='hidden' name='hdSeqNo_" + TblTypeID + "_" + iRow + "' id='hdSeqNo_" + TblTypeID + "_" + iRow + "' value='" + iSeqNo + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_ColorCount_" + TblTypeID + "_" + iRow + "' id='hdColorSizeDetails_ColorCount_" + TblTypeID + "_" + iRow + "' value='" + iColorCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_SizeCount_" + TblTypeID + "_" + iRow + "' id='hdColorSizeDetails_SizeCount_" + TblTypeID + "_" + iRow + "' value='" + iSizeCount + "' />"
                    + "<input type='hidden' name='hdColorSizeDetails_" + TblTypeID + "_" + iRow + "' id='hdColorSizeDetails_" + TblTypeID + "_" + iRow + "' value='" + sColorSizeDetails + "' />";

                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkInclude_" + TblTypeID + "_" + iRow + "' name='chkInclude_" + TblTypeID + "_" + iRow + "'" + ((MRPCSMaterial_Mode < 1) ? " disabled " : "")
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  onclick=javascript:MRPCSMaterial_CalcCSMaterialCost('" + TblTypeID + "') ) />";
                break;
            case 2: 			// Code
                sHTML = "<a id='ancItemNo_" + TblTypeID + "_" + iRow + "' name='ancItemNo_" + TblTypeID + "_" + iRow + "' "
                    + " href=javascript:SetCheckBoxByID('chkInclude_" + TblTypeID + "_" + iRow + "','',true) class='questext'>" + sItemNo + "</a>&nbsp;";
                break;
            case 3: 			     // Particulars
                sHTML = "<a id='ancComponentDescr_" + TblTypeID + "_" + iRow + "' href=javascript:jsCallMasterForm('MATERIALENT','" + sItemTypeID + "','" + sCategoryID + "','" + sCompID + "') "
			                        + " class='questions'>" + sCompDescr + "</a>&nbsp;";
                sHelpAnchor = "javascript:jsOpenHelp('252','txtColor_" + TblTypeID + "_" + iRow + "','hdColorID_" + TblTypeID + "_" + iRow + "','','',-1,6)";


                str = "<br>";
                str += "<table cellspacing='0' cellpadding='0' border='0' width='100%'>";

                str += "<tr height='22'>";  // AddOnInfo Start
                str += "<td align='left' colspan='1' class='questext2'  width='1%'>AddOn:</td>";
                str += "<td align='left' colspan='3'>";
                str += "<input type='text' id='txtAddOnInfo_" + TblTypeID + "_" + iRow + "' name='txtAddOnInfo_" + TblTypeID + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((MRPCSMaterial_Mode == 0) ? " readonly " : "") + " "
                                    + " value='" + sAddOnInfo + "' style='width:80%; background-color: transparent' />";
                str += "</td>";
                str += "</tr>"; // AddOnInfo End

                str += "<tr height='22'>";  // CUnit Start
                str += "<td align='left' colspan='1' class='questext2'  width='1%'>Unit:</td>";
                str += "<td align='left' colspan='3'>";
                str += "<input Type='hidden' name='Mat_hdUnit_" + TblTypeID + "_" + iRow + "' id='Mat_hdUnit_" + TblTypeID + "_" + iRow + "' Value='" + sUnitID + "' />";
                str += "<Select name='Mat_CboUnit_" + TblTypeID + "_" + iRow + "' id='Mat_CboUnit_" + TblTypeID + "_" + iRow + "' class='InputBorder questext2' style='background-Color: transparent;' onchange=javascript:OnUnitChange('Mat_CboUnit_" + TblTypeID + "_" + iRow + "','hdUnitID_" + TblTypeID + "_" + iRow + "') ></select>";
                str += "</td>";
                str += "</tr>"; // CUnit End

                if (getInteger(sItemTypeID) == 12 || getInteger(sItemTypeID) == 71 || getInteger(sItemTypeID) == 11) {
                    str += "<tr height='22'>";  // Item Order Qty Start
                    str += "<td align='left' colspan='1' class='questext2'  width='1%'>Item Qty:</td>";
                    str += "<td align='left' colspan='3'>";
                    str += "<input type='text' id='txtItemOrderQty_" + TblTypeID + "_" + iRow + "' name='txtItemOrderQty_" + TblTypeID + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((MRPCSMaterial_Mode == 0) ? " readonly " : "") + " "
                                    + " value='" + ItemOrderQty + "' style='width:60px; background-color: transparent'  onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) />";
                    str += "</td>";
                    str += "</tr>"; // Item Order Qty End
                }


                bVal = (getInteger(iIsColor) > 0);

                str += "<tr " + (bVal ? "" : "style='display: none;'") + " >";  // Color Start
                str += "<td align='left' colspan='1' class='questext2'  width='1%'>Color:</td>";
                str += "<td align='left' colspan='2' >";
                str += "<input type='text' id='txtColor_" + TblTypeID + "_" + iRow + "' name='txtColor_" + TblTypeID + "_" + iRow + "' class='InputBorder questext2' "
                                    + " " + ((MRPCSMaterial_Mode == 0) ? " readonly " : " onchange=javascript:MRPCSMaterial_StyleCostsheetColorFed('" + TblTypeID + "'," + (iRow) + ") ") + " "
                                    + " value='" + sColorDs + "' style='width:80px; background-color: transparent' />";
                str += "</td>";
                str += "<td align='left' colspan='1'>";
                if (MRPCSMaterial_Mode > 0) {
                    str += "&nbsp;<img name='imgStyleCostsheetColorHelp_" + TblTypeID + "_" + iRow + "' id='imgStyleCostsheetColorHelp_" + TblTypeID + "_" + iRow + "' "
                                                + "style='cursor:pointer;  visibility:" + (MRPCSMaterial_ScreenType > 0 ? "visible" : "hidden") + "'"
                                                + " onclick=" + sHelpAnchor + " src='../sysImages/help.gif' />";
                    sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                        + " " + ((MRPCSMaterial_Mode > 0) ? true : false) + ", 'imgStyleCostsheetColorHelp_" + TblTypeID + "_" + iRow + "', 'imgStyleCostsheetColorHelp_" + TblTypeID + "_" + iRow + "', ##SHOW##)";
                    objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                    objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//
                }
                str += "</td>";
                str += "</tr>"; // Color End

                str += "<tr height='22' " + ((getInteger(iIsSize) > 0) ? "" : "style='display: none;'") + " >";  // Width Start
                str += "<td align='left' colspan='1' class='questext2' width='1%'>Width:</td>";
                str += "<td align='left' colspan='3'>";
                str += "<input type='text' name='txtMaterialWidth_" + TblTypeID + "_" + iRow + "' id='txtMaterialWidth_" + TblTypeID + "_" + iRow + "' "
                        		+ " " + ((MRPCSMaterial_Mode > 0) ? " onblur='checkNumeric(this,0)' " : " readonly ") + " "
                        		+ " value='" + sMaterialWidth + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:50px; background-color: transparent; text-align: right' />";
                str += "</td>";
                str += "</tr>"; // Width End





                if (getInteger(sItemTypeID) == 71 || getInteger(sItemTypeID) == 12) {
                    str += "<tr height='22'>";
                    str += "<td align='left' colspan='4'>";
                    str += jsBuildComboString("cboPackType_" + TblTypeID + "_" + iRow, "Add On~0|Inner~1|Master~2", iSelectedPackType,
                                MRPCSMaterial_Mode, "100px", true, "onchange=javascript:jsChangePackType('" + TblTypeID + "') ", "InputBorder questext2", "background-color: transparent");
                    str += "</td>";
                    str += "</tr>";
                    str += "<tr height='22'>";
                    str += "<td align='left' colspan='4'>";
                    str += "<div>";
                    str += jsBuildComboString("cboMaterialCalType_" + TblTypeID + "_" + iRow, "Multiple~0|Divide~1", sPackingMatCalType,
                                MRPCSMaterial_Mode, "100px", true, "onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) ", "InputBorder questext2", "background-color: transparent");

                    str += "<input type='text' name='txtPackingMatCalValue_" + TblTypeID + "_" + iRow + "' id='txtPackingMatCalValue_" + TblTypeID + "_" + iRow + "' "
        			+ " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
        			+ " value='" + sPackingMatCalValue + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />Per/-";
                    str += "</div>";
                    str += "</td>";
                    str += "</tr>";
                }
                str += "</table>";

                sHTML += str;

                break;
            case 4: 			// Rate
                sHTML = "<input type='text' name='txtRate_" + TblTypeID + "_" + iRow + "' id='txtRate_" + TblTypeID + "_" + iRow + "' "
        			+ " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
        			+ " value='" + sRate + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 5: 			// Calculation
                objCell.setAttribute("id", "tdCalFormula_" + TblTypeID + "_" + iRow);
                sHTML = ""; sVal1 = ""; sVal2 = "";
                sHTML += "<table>";
                sVal = ((getInteger(sCalFormulaID) % 2) > 0 ? "''&nbsp;&nbsp;&nbsp;" : "cm");

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaL_" + TblTypeID + "_" + iRow + "' name='trCalFormulaL_" + TblTypeID + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>L:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaL_" + TblTypeID + "_" + iRow + "' name='txtCalFormulaL_" + TblTypeID + "_" + iRow + "' "
                    + " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
                    + " value='" + dCalFormulaL + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitL_" + TblTypeID + "_" + iRow + "' name='tdCalFormulaUnitL_" + TblTypeID + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 10) ? "" : "none");
                sHTML += "<tr id='trCalFormulaW_" + TblTypeID + "_" + iRow + "' name='trCalFormulaW_" + TblTypeID + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>W:</td>"
                    + "<td width='98%'>"
                    + " <input type='text' id='txtCalFormulaW_" + TblTypeID + "_" + iRow + "' name='txtCalFormulaW_" + TblTypeID + "_" + iRow + "' "
                    + " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
                    + " value='" + dCalFormulaW + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitW_" + TblTypeID + "_" + iRow + "' name='tdCalFormulaUnitW_" + TblTypeID + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 20) ? "" : "none");
                sHTML += "<tr id='trCalFormulaH_" + TblTypeID + "_" + iRow + "' name='trCalFormulaH_" + TblTypeID + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>H:</td>"
                    + "<td width='98%'>"
                    + "<input type='text' id='txtCalFormulaH_" + TblTypeID + "_" + iRow + "' name='txtCalFormulaH_" + TblTypeID + "_" + iRow + "' "
                    + " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
                    + " value='" + dCalFormulaH + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align: right' /></td>"
                    + "<td id='tdCalFormulaUnitH_" + TblTypeID + "_" + iRow + "' name='tdCalFormulaUnitH_" + TblTypeID + "_" + iRow + "' width='1%' align='left'>" + sVal + "</td>"
                    + "</tr>";

                sDspStyle = ((getInteger(sCalFormulaID) > 0) ? "" : "none");
                sHTML += "<tr id='trCalFormulaNo_" + TblTypeID + "_" + iRow + "' name='trCalFormulaNo_" + TblTypeID + "_" + iRow + "' style='display:" + sDspStyle + ";' >"
                    + "<td width='1%' align='right'>No:</td>"
                    + "<td width='1%'>"
                    + " <input type='text' id='txtCalFormulaNo_" + TblTypeID + "_" + iRow + "' name='txtCalFormulaNo_" + TblTypeID + "_" + iRow + "' "
                    + " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
                    + " value='" + dCalFormulaNo + "' class='InputBorder questext2' "
                    + " style='width:70px; background-Color: transparent; text-align:right' />"
                    + "</td>"
                    + "<td width='1%' align='left'>&nbsp;</td></tr>";
                sHTML += "</table>";
                break;
            case 6:             // Weight
                sHTML = "<input type='text' name='txtWeight_" + TblTypeID + "_" + iRow + "' id='txtWeight_" + TblTypeID + "_" + iRow + "' "
        			+ " onchange='MRPCostsheetMaterial_OnChangeWeight(" + (iRow) + ")'  "
        			+ " value='" + sWeight + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:60px; background-color: transparent; text-align: right' />";
                break;
            case 7: 			// Consumption
                sHTML = "<span id='ancUnitDs_" + TblTypeID + "_" + iRow + "' class='questext2'>" + ((getInteger(sCalFormulaID) > 0) ? sCalFormulaDs : sUnitDs) + "&nbsp;</span>";
                sHTML += "<input type='text' name='txtBaseConsumption_" + TblTypeID + "_" + iRow + "' id='txtBaseConsumption_" + TblTypeID + "_" + iRow + "' "
        			+ " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
        			+ " value='" + dBaseConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
                sHTML += "<br /><span class='questext2'>&nbsp;Wastage:&nbsp;</span>";
                sHTML += "<input type='text' name='txtWastePage_" + TblTypeID + "_" + iRow + "' id='txtWastePage_" + TblTypeID + "_" + iRow + "' "
        			+ " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",true) " : " readonly ") + " "
        			+ " value='" + dWastePage + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:54px; background-Color: transparent; text-align: right' />&nbsp;%&nbsp;";

                sHTML += "<br /><span class='questext2'>&nbsp;Net:&nbsp;</span>";
                sHTML += "<input type='text' name='txtConsumption_" + TblTypeID + "_" + iRow + "' id='txtConsumption_" + TblTypeID + "_" + iRow + "' "
        			+ " readonly value='" + sConsumption + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-Color: transparent; text-align: right' />";
             
                break;

            case 8: 			//Total Qty here toFixed(0) means Qty not show in Decemal ()
                sHTML = "<input type='text' name='txtTotalQty_" + TblTypeID + "_" + iRow + "' id='txtTotalQty_" + TblTypeID + "_" + iRow + "' "
        			+ " value='" + TotalQty + "' maxlength='10' class='InputBorder questext2' readonly "
        			+ " style='width:70px; background-color: transparent; text-align: right' />";
                break;
            case 9: 			// Value
                sHTML = "<input type='text' name='txtComponentValue_" + TblTypeID + "_" + iRow + "' id='txtComponentValue_" + TblTypeID + "_" + iRow + "' "
        			+ " " + ((MRPCSMaterial_Mode > 0) ? " onchange=javascript:Mat_Calculation('" + TblTypeID + "'," + iRow + ",false)' " : "  ") + " "
        			+ " value='" + sComponentValue + "' maxlength='10' class='InputBorder questext2' "
        			+ " style='width:70px; background-color: transparent; text-align: right' readonly  />";
                sHTML += "<br/><input type='text' name='txtSupplierRef_" + TblTypeID + "_" + iRow + "' id='txtSupplierRef_" + TblTypeID + "_" + iRow + "' readonly "
        			            + " value='" + sSupplierName + "' maxlength='20' class='InputBorder questext2' "
        			            + " style='width:80px; background-color: transparent; text-align: right' />";
                sHTML += "<input type='hidden' name='hdSupplierRef_" + TblTypeID + "_" + iRow + "' id='hdSupplierRef_" + TblTypeID + "_" + iRow + "' value='" + iSupplier + "'/> ";
                sHTML += "<img title='Supplier Ref.' style='cursor: pointer' onclick=javascript:jsOpenHelp('994','txtSupplierRef_" + TblTypeID + "_" + iRow + "','hdSupplierRef_" + TblTypeID + "_" + iRow + "')  src='../sysImages/file.gif'  alt='Select Supplier' name='imgHelp' />";
                sHTML += "<br/>";
            
                break;

            case 10: 			// Take Decision

                if (TblTypeID == '02') {
                    sHTML = "<table cellspacing='0' cellpadding='0' border='0' width='100%'>";
                    sHTML += "<tr>";
                    sHTML += "<td align='left'>";
                  

                    sHTML += "<input type='hidden' id='hdBuy_" + TblTypeID + "_" + iRow + "' name='hdBuy_" + TblTypeID + "_" + iRow + "' value='" + sBuy + "'>";
                    sHTML += " " + "<input type='radio' id='rdBuy_" + TblTypeID + "_" + iRow + "_0' name='rdBuy_" + TblTypeID + "_" + iRow + "' value='0' " + ((getInteger(sBuy) == 0) ? 'checked' : '') + "  onclick=javascript:BuyMakeChange('" + TblTypeID + "'," + iRow + ",0) ><a class='questext Bold' href=javascript:BuyMakeChange('" + TblTypeID + "'," + iRow + ",0) >Buy</a>&nbsp;";
                    sHTML += " " + "<input type='radio' id='rdBuy_" + TblTypeID + "_" + iRow + "_1' name='rdBuy_" + TblTypeID + "_" + iRow + "' value='1' " + ((getInteger(sBuy) > 0) ? 'checked' : '') + "  onclick=javascript:BuyMakeChange('" + TblTypeID + "'," + iRow + ",1) ><a class='questext Bold' href=javascript:BuyMakeChange('" + TblTypeID + "'," + iRow + ",1)>Make</a>&nbsp;";
                  
                    sHTML += "</td>";
                    sHTML += "<td align='right'>";
                    sHTML += "<input type='hidden' id='hdRMatSave_" + TblTypeID + "_" + iRow + "' name='hdRMatSave_" + TblTypeID + "_" + iRow + "' value=''>";
                    sHTML += "<input type='text' id='txtRMatHelp_" + TblTypeID + "_" + iRow + "' name='txtRMatHelp_" + TblTypeID + "_" + iRow + "' class='InputNoBorder questext2' style='height=0px;width:0px;' readonly onfocus=javascript:RawMat_HelpSelected('" + TblTypeID + "'," + iRow + ") value=''>";
                    sHTML += "<input type='hidden' id='hdRMatHelp_" + TblTypeID + "_" + iRow + "' name='hdRMatHelp_" + TblTypeID + "_" + iRow + "' value=''>";
                    sHTML += "<img title='Select Raw Material' id='RMimgHelp_" + TblTypeID + "_" + iRow + "'  onclick=javascript:RawMaterial_Help('" + TblTypeID + "'," + iRow + ") alt='' src='../sysImages/help.gif' name='imgHelp' style='visibility:" + ((getInteger(sBuy) == 0) ? 'hidden' : 'visible') + ";'/>";
                 
                    sHTML += "</td>";
                    sHTML += "</tr>";

                    sHTML += "<tr><td colspan='2' align='left'>";
                    sHTML += "<table id='TBL_RMAT_" + TblTypeID + "_" + iRow + "' name='TBL_RMAT_" + TblTypeID + "_" + iRow + "'' cellspacing='0' cellpadding='0' border='0' Width='100%' style='background-color: transparent;display:" + ((getInteger(sBuy) == 0) ? 'none' : 'block') + "' >";
                    sHTML += "<tr height='20'  class='silver'>";
                    sHTML += "<td align='center' width='1%' style='border-top: 1px solid silver; border-bottom: 1px solid silver;'>S.No</td>";
                    sHTML += "<td align='center' width='1%' style='border-left: 1px solid silver; border-top: 1px solid silver; border-bottom: 1px solid silver;'></td>";
                    sHTML += "<td align='center' width='1%' style='border-left: 1px solid silver; border-top: 1px solid silver; border-bottom: 1px solid silver;'>Raw Material</td>";
                    sHTML += "<td align='center' width='1%' style='border-top: 1px solid silver; border-bottom: 1px solid silver; border-left: 1px solid silver;'>Qty</td>";
                    sHTML += "<td align='center' style='border-top: 1px solid silver; border-bottom: 1px solid silver; border-left: 1px solid silver;'>Process</td>";
                    sHTML += "</td></tr>";
                    sHTML += "</table>";

                    sHTML += "</tr>";
                    sHTML += "</table>";
                }
                if (TblTypeID != '02') { sHTML = ""; continue; }


                break;

            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
      //  iWidth = ((i == 10) ? "20%" : ((i == 3 || i == 9) ? "10%" : "5%"));
        sAlign = ((i == 0 || i == 5) ? "center" : ((i >= 6 && i < 9) ? "right" : "left"));
        FillComboFromArray('Mat_CboUnit_' + TblTypeID + '_' + iRow, UnitArray, 'hdUnitID_' + TblTypeID + '_' + iRow, 'Select Unit', sUnitID);
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), 0, 1);
        SetArrayAttributeByID('tdCalFormula_' + TblTypeID + '_' + iRow, 'html', 'display', (MRPCSMaterial_CalFormulaCount > 0 ? "" : "none"), (Tr_index - 1));
    }   // for
    objRow.setAttribute("onclick", "MRPCSMaterial_SetIndex('" + TblTypeID + "','" + iRow + "');"); 	//-- assign listindex --//

    SetAttributeByID('chkMRPCSMaterial_SelectAll_' + TblTypeID, 'chk', 'visibility', (MRPCSMaterial_Mode > 0 && Tr_index > 0 ? "visible" : "hidden"));

    var IFlag = (sRowID.length == 10 ? 0 : 1);
    if (RawMaterialString == undefined) { RawMaterialString = ""; }

    
    if (IsBlank(RawMaterialString) && IFlag == 1 && TblTypeID == "02") {

        RawMaterialString = MRPEDITranx.GetRawMaterial(sCompID, 1).value;
       
    }

    Add_RawMaterialString(RawMaterialString, TblTypeID, iRow);
    if (sRowID == "") {
        Mat_Calculation(TblTypeID, iRow, true);
    }
    
}

function BuyMakeChange(TblTypeID, iRow,RDNType) {
    SetRadioLabelByID('rdBuy_' + TblTypeID + '_' + iRow, 'hdBuy_' + TblTypeID + '_' + iRow, RDNType);
    TotalMaterialCostingCalculation(TblTypeID, iRow);
    if (RDNType == 0) {
        SetAttributeByID('TBL_RMAT_' + TblTypeID + '_' + iRow, '', 'display', 'none');
        SetAttributeByID('RMimgHelp_' + TblTypeID + '_' + iRow, '', 'visibility', 'hidden');
    }
    else {
        SetAttributeByID('TBL_RMAT_' + TblTypeID + '_' + iRow, '', 'display', 'block');
        SetAttributeByID('RMimgHelp_' + TblTypeID + '_' + iRow, '', 'visibility', 'visible');
    }
    //
}

function MRPCSMaterial_SetArrayValueByID(IsChecked, TblTypeID) {
   
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length; 
    SetArrayValueByID('chkInclude_' + TblTypeID, 'chk', IsChecked, Tr_index, false);
    MRPCSMaterial_CalcCSMaterialCost(TblTypeID);
}



function MatType_HelpSelected(TblTypeID) {
   
    var i, oTxt, sKeyRow, sOneRow, jComponentID, jComponentDs = '', arrIDs, strIDs, str,sRawMaterialString='';

    // ----- Fetch Selected Value ------------------------------------
    jComponentDs = GetValueByID('txtMatTypeDS_' + TblTypeID);
    strIDs = GetValueByID('hdMatTypeID_' + TblTypeID);
    SetValueByID('txtMatTypeDS_' + TblTypeID, '', ''); SetValueByID('hdMatTypeID_' + TblTypeID, '', '');

    if (IsBlank(jComponentDs) || IsBlank(strIDs)) return;
    arrIDs = strIDs.split("|");
    jComponentID = arrIDs[0];

    if (AjaxObj == null) return;
    str = MRPEDITranx.GetSelectedMaterialString(jComponentID).value;
    
    arrIDs = str.split("|");
    if (arrIDs.length < 26) return;

    sKeyRow = jComponentID;
    sKeyRow += "|" + arrIDs[14];
    sKeyRow += "|";
    sKeyRow += "|" + getNumeric(arrIDs[21]);
    sKeyRow += "|" + getNumeric(arrIDs[22]);
    sKeyRow += "|" + getNumeric(arrIDs[23]);
    
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    
    if (IsDuplicateMat(TblTypeID, sKeyRow,Tr_index) == true)
        return;

//    // --- Check If Duplicate --------------
//    for (i = 1; i < Tr_index; i++) {
//        // Validate Duplicacy
//        sOneRow = GetValueByID('hdComponentID_' + TblTypeID + '_' + i);
//        sOneRow += "|" + GetValueByID('hdColorID_' + TblTypeID + '_' + i);
//        sOneRow += "|" + GetValueByID('txtAddOnInfo_' + TblTypeID + '_' + i);
//        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaL_' + TblTypeID + '_' + i));
//        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaW_' + TblTypeID + '_' + i));
//        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaH_' + TblTypeID + '_' + i));

//        // Validate Duplicacy
//        if (allTrim(sKeyRow) == allTrim(sOneRow)) {
//            MRPCSMaterial_SetIndex(TblTypeID, i);
//            SetValueByID('chkInclude_' + TblTypeID + '_' + i, 'chk', true);
//            return;
//        }
//    }

    // --- Insert Row ----------------------
    var iOQty = getNumeric(GetValueByID('txtOverageValue'));
    MRPCSMaterial_addItem(TblTypeID, '', Tr_index, arrIDs[1], arrIDs[2], 0, arrIDs[2], arrIDs[3], arrIDs[4], arrIDs[5], arrIDs[6], arrIDs[7],
    arrIDs[8],arrIDs[9], arrIDs[10], arrIDs[11], arrIDs[12], arrIDs[13], arrIDs[14], arrIDs[15], arrIDs[16], arrIDs[17], arrIDs[18],-1,
    arrIDs[19], arrIDs[20], arrIDs[21], arrIDs[22], arrIDs[23], arrIDs[24], arrIDs[25], '', 0, 0,
     0, '', '0.000', '','','','', 0, 0, 1,0, iOQty,0,0,'');
}

function IsDuplicateMat(TblTypeID, sKeyRow,Tr_index ) {
    var sOneRow;

    // --- Check If Duplicate --------------
    for (i = 1; i < Tr_index; i++) {
        // Validate Duplicacy
        sOneRow = GetValueByID('hdComponentID_' + TblTypeID + '_' + i);
        sOneRow += "|" + GetValueByID('hdColorID_' + TblTypeID + '_' + i);
        sOneRow += "|" + GetValueByID('txtAddOnInfo_' + TblTypeID + '_' + i);
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaL_' + TblTypeID + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaW_' + TblTypeID + '_' + i));
        sOneRow += "|" + getNumeric(GetValueByID('txtCalFormulaH_' + TblTypeID + '_' + i));

        // Validate Duplicacy
        if (allTrim(sKeyRow) == allTrim(sOneRow)) {
            MRPCSMaterial_SetIndex(TblTypeID, i);
            SetValueByID('chkInclude_' + TblTypeID + '_' + i, 'chk', true);
            return true;
        }
    }
    return false;
}
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Mat CostSheet Save Start::::::::::::::::::::::::::::::::::::::::::::::://
function MRPCSMaterial_Save(TblTypeID) {
    if (!ValidationCostSheetSave(TblTypeID)) { return false; }
    var i, str = '', allRowStr = '', oneRowStr = '', jFldSep = '|', sMsg = '', iNumVal3 = 0, sVal, iColorCount = 0, iSizeCount = 0,sItemOrderQty="";
    var sSel, sComponentID, sComponentDescr, sAddOnInfo, sCSRowID, sRate, sBaseConsumption, sWastePage, sConsumption, sComponentValue, sComponentValueModified, sComponentFormula, sWeight;
    var sItemTypeID, sItemNo, sCategoryID, sCategoryDs, sIsColor, sIsSize, sColorID, sColorDs, sMaterialWidth, sUnitID, sUnitDs, sIsIncluded,
            sNumVal1, sCalFormulaID, sCalFormulaL, sCalFormulaW, sCalFormulaH, sCalFormulaNo, sColorSizeDetails, sPackType, sBuy, sRMaterial, sRMaterialDescr, sSupplierRef, sSupplier, iPackingMatCalValue, iPackingMatCalType,sRMaterialQty,sMaterialQty;
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
   
    for (i = 1; i < Tr_index; i++) {
        sComponentID = 'hdComponentID_' + TblTypeID + '_' + i;
        if (GetValueByID(sComponentID) == null) return '';
       

        sComponentDescr = 'hdComponentDescr_' + TblTypeID + '_' + i;
        sCSRowID = 'hdRowID_' + TblTypeID + '_' + i;
        sRate = 'txtRate_' + TblTypeID + '_' + i;
        sBaseConsumption = 'txtBaseConsumption_' + TblTypeID + '_' + i;
        sWastePage = 'txtWastePage_' + TblTypeID + '_' + i;
        sConsumption = 'txtConsumption_' + TblTypeID + '_' + i;
        sComponentValue = 'txtComponentValue_' + TblTypeID + '_' + i;
        sComponentValueModified = 'hdComponentValueModified_' + TblTypeID + '_' + i;
        sComponentFormula = 'hdComponentFormula_' + TblTypeID + '_' + i;
        sItemTypeID = 'hdItemTypeID_' + TblTypeID + '_' + i;
        sItemNo = 'hdItemNo_' + TblTypeID + '_' + i;
        sCategoryID = 'hdCategoryID_' + TblTypeID + '_' + i;
        sCategoryDs = 'hdCategoryDs_' + TblTypeID + '_' + i;
        sIsColor = 'hdIsColor_' + TblTypeID + '_' + i;
        sIsSize = 'hdIsSize_' + TblTypeID + '_' + i;
        sColorID = 'hdColorID_' + TblTypeID + '_' + i;
        sColorDs = 'txtColor_' + TblTypeID + '_' + i;
        sMaterialWidth = 'txtMaterialWidth_' + TblTypeID + '_' + i;
        sAddOnInfo = 'txtAddOnInfo_' + TblTypeID + '_' + i;
        sUnitID = 'hdUnitID_' + TblTypeID + '_' + i;
        sUnitDs = 'hdUnitDs_' + TblTypeID + '_' + i;
        sIsIncluded = 'chkInclude_' + TblTypeID + '_' + i;
        sNumVal1 = 'txtNumVal1_' + TblTypeID + '_' + i;
        sCalFormulaID = 'hdCalFormulaID_' + TblTypeID + '_' + i;
        sCalFormulaDs = 'hdCalFormulaDs_' + TblTypeID + '_' + i;
        sCalFormulaL = 'txtCalFormulaL_' + TblTypeID + '_' + i;
        sCalFormulaW = 'txtCalFormulaW_' + TblTypeID + '_' + i;
        sCalFormulaH = 'txtCalFormulaH_' + TblTypeID + '_' + i;
        sCalFormulaNo = 'txtCalFormulaNo_' + TblTypeID + '_' + i;
        sColorSizeDetails = 'hdColorSizeDetails_' + TblTypeID + '_' + i;
        sWeight = 'txtWeight_' + TblTypeID + '_' + i;
        sPackType = 'cboPackType_' + TblTypeID + '_' + i;
        sBuy = 'hdBuy_' + TblTypeID + '_' + i;
        sRMaterial = 'hdRMaterial_' + TblTypeID + '_' + i;
        sRMaterialDescr = 'txtRMaterial_' + TblTypeID + '_' + i;
        sSupplierRef = 'hdSupplierRef_' + TblTypeID + '_' + i;
        sSupplier = 'txtSupplierRef_' + TblTypeID + '_' + i;
        iPackingMatCalType = 'cboMaterialCalType_' + TblTypeID + '_' + i;
        iPackingMatCalValue = 'txtPackingMatCalValue_' + TblTypeID + '_' + i;
        sMaterialQty = 'txtTotalQty_' + TblTypeID + '_' + i;
        sRMaterialQty = 'txtRMaterialQty_' + TblTypeID + '_' + i;
        sItemOrderQty = 'txtItemOrderQty_' + TblTypeID + '_' + i;
     
        str += ((str == '') ? "" : "~");
        str += GetValueByID(sCSRowID); //RowID  0
        str += jFldSep + 1;  // Component Type 1
        str += jFldSep + (i + 1);    // SeqNo 2

        str += jFldSep;            // Rate--3
        str += GetValueByID(sRate);

        str += jFldSep;            // Consumption--4
        str += GetValueByID(sConsumption);

        str += jFldSep;            // ComponentValue--5
        str += GetValueByID(sComponentValue);

        str += jFldSep;            // ComponentValueModified--6
        str += GetValueByID(sComponentValueModified);

        str += jFldSep;            // ComponentFormula--7
        str += GetValueByID(sComponentFormula);

        str += jFldSep;            // ComponentID--8
        str += GetValueByID(sComponentID);

        str += jFldSep;            // ComponentDescr--9
        str += GetValueByID(sComponentDescr);

        str += jFldSep;            // ItemTypeID--10
        str += GetValueByID(sItemTypeID);

        str += jFldSep;            // ItemNo--11
        str += GetValueByID(sItemNo);

        str += jFldSep;            // CategoryID--12
        str += GetValueByID(sCategoryID);

        str += jFldSep;            // CategoryDs--13
        str += GetValueByID(sCategoryDs);

        str += jFldSep;            // IsColor--14
        str += GetValueByID(sIsColor);

        str += jFldSep;            // IsSize--15
        str += GetValueByID(sIsSize);

        str += jFldSep;            // ColorID--16
        str += GetValueByID(sColorID);

        str += jFldSep;            // ColorDs--17
        str += GetValueByID(sColorDs);

        str += jFldSep;            // MaterialWidth--18
        str += GetValueByID(sMaterialWidth);

        str += jFldSep;            // UnitID--19
        str += GetValueByID(sUnitID);

        str += jFldSep;            // UnitDs--20
        str += GetValueByID(sUnitDs);

        str += jFldSep;            // IsIncluded--21
        str += GetValueByID(sIsIncluded, 'nchk');

        str += jFldSep;            // AddOnInfo--22
        str += GetValueByID(sAddOnInfo);

        str += jFldSep;            // NumVal1--23
        str += GetValueByID(sNumVal1);

        str += jFldSep;            // Base Consumption--24
        str += GetValueByID(sBaseConsumption);

        str += jFldSep;            // Waste %age--25
        str += GetValueByID(sWastePage);

        str += jFldSep;            // CalFormulaID--26
        str += GetValueByID(sCalFormulaID);

        str += jFldSep;            // CalFormulaDs--27
        str += GetValueByID(sCalFormulaDs);

        str += jFldSep;            // CalFormulaL--28
        str += GetValueByID(sCalFormulaL);

        str += jFldSep;            // CalFormulaW--29
        str += GetValueByID(sCalFormulaW);

        str += jFldSep;            // CalFormulaH--30
        str += GetValueByID(sCalFormulaH);

        str += jFldSep;            // CalFormulaNo--31
        str += GetValueByID(sCalFormulaNo);

        str += jFldSep;            // numVal2--32
        str += 0;

        str += jFldSep;            // Is [Color] + [Size] wise--33
        str += iNumVal3;

        str += jFldSep;            // Color Size Details--34
        str += GetValueByID(sColorSizeDetails) + ')FLD(' + iColorCount + ')FLD(' + iSizeCount;

        str += jFldSep;            // Weight--35
        str += GetValueByID(sWeight);

        str += jFldSep;            // Pack Type--36
        str += GETValue(GetValueByID(sPackType, 'vcbo'));

        str += jFldSep;            // Buy Decision--37
        if (TblTypeID == '02') { str += GetValueByID(sBuy); }
        else {str += '0'; }

        str += jFldSep;            // RMaterialID --38
        str += GETValue(GetValueByID(sRMaterial));
        str += jFldSep;            // RMaterial Descr --39
        str += GETValue(GetValueByID(sRMaterialDescr));
        str += jFldSep;            // Supplier Ref. sSupplier--40
        str += GETValue(GetValueByID(sSupplierRef));
        str += jFldSep;            // Supplier  --41
        str += GETValue(GetValueByID(sSupplier));

        str += jFldSep;            // Material QTY--42
        str += GetValueByID(sMaterialQty);

        str += jFldSep;            // Raw Material QTY--43
        str += GetValueByID(sRMaterialQty);

        str += jFldSep;            // Packing Mat Cal Type Type--44
        str += GETValue(GetValueByID(iPackingMatCalType, 'vcbo'));

        str += jFldSep;            // PackingMat Cal Value  --45
        str += GETValue(GetValueByID(iPackingMatCalValue));

        str += jFldSep;            // Material Type  --46
        str += TblTypeID;

        str += jFldSep;            // Table Type --47
        str += TblTypeID;

        str += jFldSep;            // RowID  --48
        str += i;

        str += jFldSep;            // Item Order Qty--49
        str += GetValueByID(sItemOrderQty);
        //Validation Start

        //Raw Material String
        SetValueByID('hdRMatSave_' + TblTypeID + '_' + i, '', RMat_Save(TblTypeID, i));
        //Raw Material String
       
        
        //Validation ENd

    }
   
    SetValueByID('hdMatTypeSave_' + TblTypeID, '', str);
    return true;
}

function GETValue(ObjValue) {
    if (ObjValue == undefined || ObjValue == null || ObjValue == 'undefined') { return ''; }
    else { return ObjValue; }
}

//:::::::::::::::::::::::::::::::::::::::::::::::::::::Mat CostSheet Save End:::::::::::::::::::::::::::::::::::::::::::::::://




//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
function RawMaterial_Help(TblTypeID, iRow) {

    var sURL, sParam, sSearchOn, strPRowID;
    strPRowID = GetValueByID('hdComponentID_' + TblTypeID + '_' + iRow);
    sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
    sParam = "OptionID=301068000&IdField=hdRMatHelp_" + TblTypeID + "_" + iRow + "&TextField=txtRMatHelp_" + TblTypeID + "_" + iRow + "&ItemTypeID=hdItemTypeID_" + TblTypeID + "_" + iRow + "&ItemCatgID=hdCategoryID_" + TblTypeID + "_" + iRow + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}
function RawMat_HelpSelected(TblTypeID, iRow) {
    var objCell, sHTML, TblString = TblTypeID + '_' + iRow, iIsIncluded = 0;

    var RMatID = "", RMatNo = "", RMatDescr = "", IsColor, IsSize, sColorID, sColorDS, sWidth, Rate = 0, sCatID = "",CUnit,CUnitDs,PUnit,PUnitDs,IsCalType=0,IsWastage=0,SProcess="";
    
    var RMaterialIDstr = GetValueByID('hdRMatHelp_' + TblString);
    SetValueByID('hdRMatHelp_' + TblString, '', '');
    SetValueByID('hdRMatHelp_' + TblString, '', '');

    arrIDs = RMaterialIDstr.split("|");
    RMatID = arrIDs[0];
    if (RMatID == "") { return; }

    var str = MRPEDITranx.GetRawMaterial(RMatID, 0).value;
  
    arrIDs = str.split("~");
    if (arrIDs.length < 21) { return; }

    RMatID = arrIDs[3];
    RMatNo = arrIDs[4];
    RMatDescr = arrIDs[5];
    sCatID = arrIDs[6];
    CUnit = arrIDs[7];
    CUnitDs = arrIDs[8];
    PUnit = arrIDs[9];
    PUnitDs = arrIDs[10];

    IsCalType = getInteger(arrIDs[16]);
    IsWastage = getNumeric(arrIDs[17]);

    IsColor = getInteger(arrIDs[11]);
    IsSize = getInteger(arrIDs[12]);
    sColorID = arrIDs[13];
    sColorDS = arrIDs[14];
    sWidth = arrIDs[15];
    Rate = arrIDs[20];
    SProcess = arrIDs[23];
    //Check Duplicate Record
    var TblObj = GetObjectByID('TBL_RMAT_' + TblTypeID + '_' + iRow);
    if (TblObj == null) return;
    var RM_TrIndex = TblObj.rows.length;
    for (var RM = 1; RM < RM_TrIndex; RM++) {
        var RM_ID = GetValueByID('hdRMatID_' + TblTypeID + '_' + iRow + '_' + RM);
        var RM_IsColor = getInteger(GetValueByID('hdRMatIsColor_' + TblTypeID + '_' + iRow + '_' + RM));
        if (RM_ID == RMatID && RM_IsColor == IsColor) {
            RM_SetIndex(TblTypeID + '_' + iRow, RM);
            return;
        }
    }
    //Check Duplicate Record

    RM_AddItem(TblTypeID, iRow, "", RMatID, RMatNo, RMatDescr, sCatID, CUnit, CUnitDs, PUnit, PUnitDs, IsColor, IsSize, sColorID, sColorDS, sWidth, Rate, 0, IsCalType, IsWastage, 0, 0, SProcess,0, 1);
}

function RM_AddItem(TblTypeID, iRow, RMat_RowID, RMatID, RMatNo, RMatDescr, sCatID, CUnit, CUnitDs, PUnit, PUnitDs, IsColor, IsSize, sColorID, sColorDS, sWidth, Rate, TAmount, RMatCalType, RMatQtyCalculation, RMatQty, TotalReqQty, sProcess, RM_IsVPO, iIsIncluded) {
    var objCell, sHTML, TblString = TblTypeID + '_' + iRow;
    var TblObj = GetObjectByID('TBL_RMAT_' + TblString);
    if (TblObj == null) return;
    var RM_TrIndex = TblObj.rows.length;

    var objRow = TblObj.insertRow(RM_TrIndex);
    objRow.setAttribute("ID", RM_TrIndex); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (i = 0; i < 5; i++) {
        objCell = objRow.insertCell(i);
        switch (i) { //Switch Start
            case 0:
                sHTML = "<span class='questext2'>" + (RM_TrIndex) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdRMatRowID_" + TblString + "_" + RM_TrIndex + "' name='hdRMatRowID_" + TblString + "_" + RM_TrIndex + "' value='" + RMat_RowID + "' />";
                sHTML += "<input type='hidden' id='hdRMatID_" + TblString + "_" + RM_TrIndex + "' name='hdRMatID_" + TblString + "_" + RM_TrIndex + "' value='" + RMatID + "' />";
                sHTML += "<input type='hidden' id='hdRMatDescr_" + TblString + "_" + RM_TrIndex + "' name='hdRMatDescr_" + TblString + "_" + RM_TrIndex + "' value='" + RMatDescr + "' />";
                sHTML += "<input type='hidden' id='hdRMatCatID_" + TblString + "_" + RM_TrIndex + "' name='hdRMatCatID_" + TblString + "_" + RM_TrIndex + "' value='" + sCatID + "' />";
                sHTML += "<input type='hidden' id='hdRMatIsColor_" + TblString + "_" + RM_TrIndex + "' name='hdRMatIsColor_" + TblString + "_" + RM_TrIndex + "' value='" + IsColor + "' />";
                sHTML += "<input type='hidden' id='hdRMatIsSize_" + TblString + "_" + RM_TrIndex + "' name='hdRMatIsSize_" + TblString + "_" + RM_TrIndex + "' value='" + IsSize + "' />";
                sHTML += "<input type='hidden' id='hdRMatCalType_" + TblString + "_" + RM_TrIndex + "' name='hdRMatCalType_" + TblString + "_" + RM_TrIndex + "' value='" + RMatCalType + "' />";
                sHTML += "<input type='hidden' id='hdRMIsVPO_" + TblString + "_" + RM_TrIndex + "' name='hdRMIsVPO_" + TblString + "_" + RM_TrIndex + "' value='" + RM_IsVPO + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='RMchkInclude_" + TblString + "_" + RM_TrIndex + "' name='RMchkInclude_" + TblString + "_" + RM_TrIndex + "'"
                        + " " + ((iIsIncluded == 1) ? " checked " : "") + " value='1' onclick=javascript:RM_QtyCalculation(1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ")  />";
                break;
            case 2:
                sHTML = "<a id='ancRMatDescr_" + TblString + "_" + RM_TrIndex + "' name='ancRMatDescr_" + TblString + "_" + RM_TrIndex + "' "
                    + "  class='questext'>" + RMatDescr + "</a>&nbsp;";


                sHTML += "<div id='RMdivColor_" + TblTypeID + "_" + RM_TrIndex + "' " + (IsColor ? "" : "style='display: none;'") + ">";
                sHTML += "<span class='questext2'>Color:&nbsp;</span>";
                sHTML += "<input type='text' id='txtRMColor_" + TblString + "_" + RM_TrIndex + "' name='txtRMColor_" + TblString + "_" + RM_TrIndex + "' class='InputBorder questext2' value='" + sColorDS + "' style='width:60px; background-color: transparent' readonly />";
                sHTML += "<input type='hidden' id='hdRMColorID_" + TblString + "_" + RM_TrIndex + "' name='hdRMColorID_" + TblString + "_" + RM_TrIndex + "' class='InputBorder questext2' value='" + sColorID + "'/>";
                sHTML += "&nbsp;<img name='imgRMColorHelp_" + TblString + "_" + RM_TrIndex + "' id='imgRMColorHelp_" + TblString + "_" + RM_TrIndex + "' "
                                                + "style='cursor:pointer;' src='../sysImages/help.gif' onclick=javascript:jsOpenHelp('252','txtRMColor_" + TblString + "_" + RM_TrIndex + "','hdRMColorID_" + TblString + "_" + RM_TrIndex + "','','',-1,6) />";
                sHTML += "</div>";


                // Size
                sHTML += "<br><div id='RMdivSize_" + TblString + "_" + RM_TrIndex + "' " + ((IsSize > 0) ? "" : "style='display: none;'") + " style='padding-top:5px;'>";
                sHTML += "<span class='questext2'>Width:&nbsp;</span>";
                sHTML += "<input type='text' name='txtRMWidth_" + TblString + "_" + RM_TrIndex + "' id='txtRMWidth_" + TblString + "_" + RM_TrIndex + "' "
                        		+ " value='" + sWidth + "' maxlength='10' class='InputBorder questext2' "
                        		+ " style='width:50px; background-color: transparent; text-align: right' onblur='checkNumeric(this,0)' />";
                sHTML += "</div>";

                sHTML += "<br><div id='RMUnit_" + TblString + "_" + RM_TrIndex + "' style='padding-top:5px;' >";
                sHTML += "<input Type='hidden' name='RM_hdUnit_" + TblString + "_" + RM_TrIndex + "' id='RM_hdUnit_" + TblString + "_" + RM_TrIndex + "' Value='"+CUnit+"' />";
                sHTML += "<Select name='RM_CboUnit_" + TblString + "_" + RM_TrIndex + "' id='RM_CboUnit_" + TblString + "_" + RM_TrIndex + "' class='InputBorder questext2' style='background-Color: transparent;' onchange=javascript:OnUnitChange('RM_CboUnit_" + TblString + "_" + RM_TrIndex + "','RM_hdUnit_" + TblString + "_" + RM_TrIndex + "') ></select>";
                sHTML += "</div>";
                break;
            case 3:
                sHTML = "<table width='100%' cellspacing='0' border='0' cellpadding='0'>";
                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>";
                sHTML += jsBuildComboString("cboQtyCal_" + TblString + "_" + RM_TrIndex, "Qty~0|%~1", RMatCalType, true, "45px", true, "onchange=javascript:RM_QtyCalculation(1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ")", "InputBorder questext2", "background-color: transparent;");
                sHTML += "</td>";
                sHTML += "<td align='rignt' valign='top'>";
                sHTML += "<input type='text' id='txtRMatQtyConsumation_" + TblString + "_" + RM_TrIndex + "' name='txtRMatQtyConsumation_" + TblString + "_" + RM_TrIndex + "' class='InputBorder questext2' value='" + RMatQtyCalculation + "' style='width:60px; background-color: transparent; text-align: right;' onchange=javascript:RM_QtyCalculation(1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ") >";
                sHTML += "</td>";

                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>Total Qty:</td>";
                sHTML += "<td align='rignt' valign='top'>";
                sHTML += "<input type='text' id='txtRMatQty_" + TblString + "_" + RM_TrIndex + "' name='txtRMatQty_" + TblString + "_" + RM_TrIndex + "' class='InputNoBorder questext2' readonly value='" + RMatQty + "' style='width:60px;margin-bottom:5px; background-color: transparent; text-align: right'>";
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>Rate:</td>";
                sHTML += "<td align='rignt' valign='top'>";
                sHTML += "<input type='text' id='txtRMatRate_" + TblString + "_" + RM_TrIndex + "' name='txtRMatRate_" + TblString + "_" + RM_TrIndex + "' class='InputBorder questext2' value='" + Rate + "' style='width:60px;margin-bottom:5px; background-color: transparent; text-align: right' onchange=javascript:RM_QtyCalculation(1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ")><br>";
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>Req Qty:</td>";
                sHTML += "<td align='rignt' valign='top'>";
                sHTML += "<input type='text' id='txtRMatReqQty_" + TblString + "_" + RM_TrIndex + "' name='txtRMatReqQty_" + TblString + "_" + RM_TrIndex + "' class='InputNoBorder questext2' readonly value='" + TotalReqQty + "' style='width:60px;margin-bottom:5px; background-color: transparent; text-align: right'><br>";
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>Value:</td>";
                sHTML += "<td align='rignt' valign='top'>";
                sHTML += "<input type='text' id='txtRMatTAmt_" + TblString + "_" + RM_TrIndex + "' name='txtRMatTAmt_" + TblString + "_" + RM_TrIndex + "' class='InputNoBorder questext2' readonly value='" + TAmount + "' style='width:60px;margin-bottom:5px; background-color: transparent; text-align: right'>";
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "</table>";
                break;
            case 4:
                sHTML = "<table width='100%' id='divProcess_" + TblString + "_" + RM_TrIndex + "'>";
                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>";
                sHTML += "<table id='TBLRMProcess_" + TblString + "_" + RM_TrIndex + "' name='TBLRMProcess_" + TblString + "_" + RM_TrIndex + "' cellspacing='0' cellpadding='0' border='0' width='100%'>";
                sHTML += "</table>";
                sHTML += "</td>";
                sHTML += "<td align='center' valign='top' width='1%'>";

                sHTML += "<input type='button' id='RMbtnAddProcess_" + TblString + "_" + RM_TrIndex + "' name='RMbtnAddProcess_" + TblString + "_" + RM_TrIndex + "' onclick=javascript:MatProcess_OpenActivityHelp('" + TblString + "','" + RM_TrIndex + "') value='Add Process' class='InputButtonBorder XXSmall' style='width:70px' />";
                sHTML += " <br><input type='button' id='btnMaterialProcess_Shuffle_Up_" + TblString + "_" + RM_TrIndex + "' name='btnMaterialProcess_Shuffle_Up_" + TblString + "_" + RM_TrIndex + "' onclick=javascript:MatProcess_ShuffleRow(-1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ") value='Up' class='InputButtonBorder XXSmall' style='width:60px' />";
                sHTML += " <br><input type='button' id='btnMaterialProcess_Shuffle_Dn_" + TblString + "_" + RM_TrIndex + "' name='btnMaterialProcess_Shuffle_Dn_" + TblString + "_" + RM_TrIndex + "' onclick=javascript:MatProcess_ShuffleRow(1,'" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ") value='Down' class='InputButtonBorder XXSmall' style='width:60px' />";
                sHTML += " <br/><input type='hidden' name='hdMatProcessHelp_ID_" + TblString + "_" + RM_TrIndex + "' id='hdMatProcessHelp_ID_" + TblString + "_" + RM_TrIndex + "' value='' />";
                sHTML += " <input type='hidden' name='hdMatProcessHelp_DS_" + TblString + "_" + RM_TrIndex + "' id='hdMatProcessHelp_DS_" + TblString + "_" + RM_TrIndex + "' value='' />";
                sHTML += " <input type='button' name='btnMatProcess_AddRow_" + TblString + "_" + RM_TrIndex + "' id='btnMatProcess_AddRow_" + TblString + "_" + RM_TrIndex + "' onclick=javascript:RMatProcess_HelpSelected('" + TblTypeID + "'," + iRow + "," + RM_TrIndex + ") style='width:0px;height:0px;visibility:hidden'>";

                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += "</table>";
                break;
            default:
                sHTML = "";
                break;

        } //Switch End
        FillComboFromArray('RM_CboUnit_' + TblString + '_' + RM_TrIndex,UnitArray, 'RM_hdUnit_' + TblString + '_' + RM_TrIndex,'Select Unit',CUnit);
        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", (i == 3 ? "right" : "center"), "top", "");
        jsTableSetCellBorder(objCell, (i == 0 ? 0 : 1), 0, 0, 1);
    }
    objRow.setAttribute("onclick", "RM_SetIndex('" + TblString + "'," + RM_TrIndex + ");");  	//-- assign listindex --//
    objRow.setAttribute("style", "background-color: transparent;");  	//--BackGround --//
    RMatProcessBind(sProcess, TblTypeID, iRow, RM_TrIndex);
    if (RMat_RowID == "") {
        RM_QtyCalculation(1, TblTypeID, iRow, RM_TrIndex);
    }

}
function RM_SetIndex(mRow, iNewIndex) {
    var TBL_RMAT = GetObjectByID('TBL_RMAT_' + mRow);
    if (TBL_RMAT == null) return;
    var RM_TR_Index = TBL_RMAT.rows.length;
    if (iNewIndex > RM_TR_Index) return;
    jsTableSelectRow(TBL_RMAT, iNewIndex, 1, "#FFFFE0");
  
}

function RMat_Save(TblTypeID, iRow) {
    if (TblTypeID != "02") {return ""; }
    var TblString = TblTypeID + '_' + iRow;
    var str = "", RMat_RowID,RMatID, sRMColorID, sRMWidth, IsColor, IsSize, RMQtyCalType = 0, RMQtyPercentage = 0, RMTQty = 0,IsSeleced=0,Rate=0,TAmt=0,TotalReqQty=0,sCUnitID="";
    var TblObj = GetObjectByID('TBL_RMAT_' + TblString);
    if (TblObj == null) return;
    var RM_TrIndex = TblObj.rows.length;
    for (var r = 1; r < RM_TrIndex; r++) {
        if (str != "") {str += "|"; }
        IsSeleced = GetValueByID('RMchkInclude_' + TblString + '_' + r, 'nchk')
        RMat_RowID = GetValueByID('hdRMatRowID_' + TblString + "_" + r);
        RMatID = GetValueByID('hdRMatID_' + TblString + "_" + r);
        IsColor = GetValueByID('hdRMatIsColor_' + TblString + "_" + r);
        IsSize = GetValueByID('hdRMatIsSize_' + TblString + "_" + r);
        sRMColorID = GetValueByID('hdRMColorID_' + TblString + "_" + r);
        sRMWidth = GetValueByID('txtRMWidth_' + TblString + "_" + r);
        RMQtyPercentage = GetValueByID('txtRMatQtyConsumation_' + TblString + "_" + r);
        RMTQty = GetValueByID('txtRMatQty_' + TblString + "_" + r);
        Rate = GetValueByID('txtRMatRate_' + TblString + "_" + r);
        TAmt = GetValueByID('txtRMatTAmt_' + TblString + "_" + r);
        TotalReqQty = GetValueByID('txtRMatReqQty_' + TblString + "_" + r);
        RMQtyCalType = getInteger(GetValueByID('cboQtyCal_' + TblString + "_" + r, 'vcbo'));
        sCUnitID = GetValueByID('RM_hdUnit_' + TblString + "_" + r);
        str += IsSeleced; //0
        str += "~" + RMat_RowID; //1
        str += "~" + RMatID; //2
        str += "~" + sCUnitID; //3
        str += "~" + IsColor; //4
        str += "~" + IsSize; //5
        str += "~" + sRMColorID; //6
        str += "~" + sRMWidth; //7
        str += "~" + RMQtyCalType; //8
        str += "~" + RMQtyPercentage; //9
        str += "~" + RMTQty; //10
        str += "~" + Rate; //11
        str += "~" + TAmt; //12
        str += "~" + TotalReqQty; //13-Total Required Qty
        

        str += "~" + RMatProcess_Save(TblString + '_' + r); //14
        
     }
    return str;
}
function Add_RawMaterialString(RMString, TblTypeID, iRow) {
    
    if (RMString == "") return true;
    var sRM_RowID, RMatID, RMatNo, RMatDescr, sCatID, IsColor, IsSize, sColorID, sColorDS, Rate, RMatQty, RMatQtyCalType, RMatQtyCal, IsSelect, TAmount = 0, sProcess = "", RequiredQty = 0;
    var CUnit, CUnitDs, PUnit, PUnitDs,RM_IsVPO=0;
    var sHTML = "", MainArray, SubArray;
    MainArray = RMString.split("|");
    
    for (var m = 0; m < MainArray.length; m++) {
        if (MainArray[m] == '') continue;
        SubArray = MainArray[m].split("~");

        if (SubArray.length > 22) {
            
            IsSelect = getInteger(SubArray[0]);
            sRM_RowID = SubArray[1];
            RMatID = SubArray[3];
            RMatNo = SubArray[4];
            RMatDescr = SubArray[5];
            sCatID = SubArray[6];

            CUnit = SubArray[7];
            CUnitDs = SubArray[8];
            PUnit = SubArray[9];
            PUnitDs = SubArray[10];

            IsColor = getInteger(SubArray[11]);
            IsSize = getInteger(SubArray[12]);
            sColorID = SubArray[13];
            sColorDS = SubArray[14];
            sWidth = SubArray[15];
            
            RMatQtyCalType = getInteger(SubArray[16]);
            RMatQtyCal = getNumeric(SubArray[17]);
            RMatQty = getNumeric(SubArray[18]);
            RequiredQty = getNumeric(SubArray[19]);
            
            Rate = getNumeric(SubArray[20]);
            TAmount = getNumeric(SubArray[21]);
            RM_IsVPO = getNumeric(SubArray[22]);
            sProcess = SubArray[23];

            RM_AddItem(TblTypeID, iRow, sRM_RowID, RMatID, RMatNo, RMatDescr, sCatID, CUnit, CUnitDs, PUnit, PUnitDs, IsColor, IsSize, sColorID, sColorDS, sWidth, Rate, TAmount, RMatQtyCalType, RMatQtyCal, RMatQty, RequiredQty, sProcess, RM_IsVPO, IsSelect);
            
        }
    }
    return true;
}

//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://




//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://

function MatProcess_OpenActivityHelp(TblTypeID, iRow) {
    var sHelpNo = '', sSearchOn = '';
    sHelpNo = '228';
    sSearchOn = "numVal3=8";
    jsOpenHelp(sHelpNo, 'hdMatProcessHelp_DS_' + TblTypeID + '_' + iRow, 'hdMatProcessHelp_ID_' + TblTypeID + '_' + iRow, 'btnMatProcess_AddRow_' + TblTypeID + '_' + iRow, sSearchOn, -1, 6);
}


function RMatProcessBind(ProcessString, TblTypeID, Mat_iRow, RMat_iRow) {
    
    if (ProcessString == undefined || ProcessString == '') return true;
    var sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, iSelected, iProcessor, sProcessorName, mRow, sFlag,TotalValue=0,Row_ID="";
    var sHTML = "", MainArray, SubArray;
    MainArray = ProcessString.split("!");
    for (var m = 0; m < MainArray.length; m++) {
        if (MainArray[m] == '') continue;
        SubArray = MainArray[m].split("^");
        
        if (SubArray.length > 9) {
            sProcessID = SubArray[0];
            sProcessDescr = SubArray[1];
            sAddOnInfo = SubArray[2];
            iRate = SubArray[3];
            iWastepage = SubArray[4];
            iSelected = SubArray[5];
            iProcessor = SubArray[6];
            sProcessorName = SubArray[7];
            TotalValue = SubArray[8];
            Row_ID = SubArray[9];
            mRow = TblTypeID + '_' + Mat_iRow + '_' + RMat_iRow;

            RMatProcess_addItem(Row_ID,sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, iSelected, iProcessor, sProcessorName, TotalValue, TblTypeID, Mat_iRow, RMat_iRow, 0)
        }
    }
   
    return true;
}


function RMatProcess_HelpSelected(TblTypeID,iMat_RowID, iRMat_RowID) {

    var i, sActID, sActDescr, strIDs, arrIDs, aIDs, LastStr = '', tblMatProcess;
    LastStr = TblTypeID + '_' + iMat_RowID + '_' + iRMat_RowID;

    sActDescr = GetValueByID('hdMatProcessHelp_DS_' + LastStr);
    strIDs = GetValueByID('hdMatProcessHelp_ID_' + LastStr);

    if (IsBlank(strIDs)) return;

    SetValueByID('hdMatProcessHelp_ID_' + LastStr, '', ''); SetValueByID('hdMatProcessHelp_DS_' + LastStr, '', '');

    arrIDs = strIDs.split("|");
    aIDs = arrIDs[0].split("~");
    sActID = aIDs[0]; if (aIDs.length > 1) sSubID = aIDs[1];

    tblMatProcess = GetObjectByID('TBLRMProcess_' + LastStr);
    if (tblMatProcess == null) return;
    var PrTr_index = tblMatProcess.rows.length;

    // --- Check If Duplicate --------------
    for (i = 0; i < PrTr_index; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdMaterialProcess_ID_' + LastStr + "_" + i) == sActID) {
            RM_PR_SetIndex(LastStr + "_" + i, i);
            return;
        }
    }

    // --- Insert New Row ----------------------
    RMatProcess_addItem("",sActID, sActDescr, '', '', '', 1, '', '',0, TblTypeID, iMat_RowID, iRMat_RowID, 1);

    // MaterialProcess_SetIndex(iRow, MaterialProcess_Records - 1);
}

function RMatProcess_addItem(Row_ID,sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, iSelected, iProcessor, sProcessorName,TotalValue, TblTypeID, Mat_TbRow,RMat_TbRow, sFlag) {
    var tblMatProcess, mRow;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, iFlag;
    mRow = TblTypeID + '_' + Mat_TbRow + '_' + RMat_TbRow;
    tblMatProcess = GetObjectByID('TBLRMProcess_' + mRow);
    if (tblMatProcess == null) return;
    var PrTr_index = tblMatProcess.rows.length;
   
    if (sProcessorName == undefined || sProcessorName == null) sProcessorName = '';
    iRow = PrTr_index;
    objRow = tblMatProcess.insertRow(iRow);
    objRow.setAttribute("id", "trMaterialProcess_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (i = 0; i < 4; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (PrTr_index + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMaterialProcess_Descr_" + mRow + "_" + iRow + "' id='hdMaterialProcess_Descr_" + mRow + "_" + iRow + "' value='" + sProcessDescr + "' />";
                sHTML += "<input type='hidden' name='hdMaterialProcess_RowID_" + mRow + "_" + iRow + "' id='hdMaterialProcess_RowID_" + mRow + "_" + iRow + "' value='" + Row_ID + "' />";
                sHTML += "<input type='hidden' name='hdMaterialProcess_ID_" + mRow + "_" + iRow + "' id='hdMaterialProcess_ID_" + mRow + "_" + iRow + "' value='" + sProcessID + "' />";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' onclick=javascript:CalculateProcessAndRMQty('" + TblTypeID + "'," + Mat_TbRow + "," + RMat_TbRow + ",1) id='chkMaterialProcess_Include_" + mRow + "_" + iRow + "' name='chkMaterialProcess_Include_" + mRow + "_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // Process                
                sHTML = "<input type='text' name='txtMaterialProcess_Descr_" + mRow + "_" + iRow + "' id='txtMaterialProcess_Descr_" + mRow + "_" + iRow + "' "
                + " value='" + sProcessDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' /><br/>";



                sHTML += "<input PlaceHolder='Add On' title='Add On Info' type='text' name='txtMaterialProcess_AddOnInfo_" + mRow + "_" + iRow + "' id='txtMaterialProcess_AddOnInfo_" + mRow + "_" + iRow + "' "
                + " maxlength='500' value='" + sAddOnInfo + "' " + " "
                + " class='InputBorder questext2' style='text-align:left;" + "; background-Color: transparent;' /><br>";



                sHTML += "<input type='text' PlaceHolder='Processor' name='txtProcessRef_" + mRow + "_" + iRow + "' id='txtProcessRef_" + mRow + "_" + iRow + "' readonly "
        			            + " value='" + sProcessorName + "' maxlength='20' class='InputBorder questext2'  "
        			            + " style='width:85%; background-color: transparent; text-align: right' />";
                sHTML += "<input type='hidden' name='hdProcessRef_" + mRow + "_" + iRow + "' id='hdProcessRef_" + mRow + "_" + iRow + "' value='" + iProcessor + "'/> ";
                sHTML += "<img title='Processor Ref.' style='cursor: pointer' onclick=javascript:jsOpenHelp('993','txtProcessRef_" + mRow + "_" + iRow + "','hdProcessRef_" + mRow + "_" + iRow + "')  src='../sysImages/file.gif'  alt='Select Processor' name='imgHelp' />";
                break;

            case 3:             // Wastage                
                sHTML = "Wastage:<input title='Wastage in Percent' type='text' name='txtMaterialProcess_Wastage_" + mRow + "_" + iRow + "' onchange=javascript:CalculateProcessAndRMQty('" + TblTypeID + "'," + Mat_TbRow + "," + RMat_TbRow + ",1) id='txtMaterialProcess_Wastage_" + mRow + "_" + iRow + "' "
                + " maxlength=10 value='" + iWastepage + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:55px; text-align:center;" + "; background-Color: transparent;' /><br>";

                sHTML += "<span style='margin-left:3px;'>Rate:<input title='Rate' placeholder='Rate' type='text' name='txtMaterialProcess_Rate_" + mRow + "_" + iRow + "' onchange=javascript:CalculateProcessAndRMQty('" + TblTypeID + "'," + Mat_TbRow + "," + RMat_TbRow + ",1) id='txtMaterialProcess_Rate_" + mRow + "_" + iRow + "' "
                + " maxlength=10 value='" + iRate + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:55px; text-align:center;" + "; background-Color: transparent;' /></span><br>";
                sHTML += "&nbsp;<span style='margin-padding:5px;'>Value:<input title='Rate' placeholder='Rate' type='text' name='txtMaterialProcess_Value_" + mRow + "_" + iRow + "' onchange=javascript:CalculateProcessAndRMQty('" + TblTypeID + "'," + Mat_TbRow + "," + RMat_TbRow + ",1) id='txtMaterialProcess_Value_" + mRow + "_" + iRow + "' "
                + " maxlength=10 value='" + TotalValue + "' " + " "
                + " class='InputBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:55px; text-align:center;" + "; background-Color: transparent;' /></span>";

                break;

            default:
                sHTML = "";
                break;

        }

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3) ? "10%" : "5%");
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : ((i == 3) ? "right" : "center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);
    }
    objRow.setAttribute("onclick", "RM_PR_SetIndex('" + mRow + "'," + iRow + ");");  	//-- assign listindex --//
    objRow.setAttribute("style", "background-color: transparent;");  	//--BackGround --//

}
function RM_PR_SetIndex(mRow, iNewIndex) {
    var TBL_RMAT = GetObjectByID('TBLRMProcess_' + mRow);
    if (TBL_RMAT == null) return;
    var RM_TR_Index = TBL_RMAT.rows.length;
    if (iNewIndex > RM_TR_Index) return;
    for (var Row = 0; Row < RM_TR_Index; Row++) {
        var TR = TBL_RMAT.rows[Row];
        if (iNewIndex == Row) {
            TR.className = 'selected';
        }
        else {
            TR.className = 'Normal';
        }

    }
    jsTableSelectRow(TBL_RMAT, iNewIndex, 0, "#E4E7EA");
   
}
function MatProcess_ShuffleRow(Type, TblTypeID,Mat_Row,RMat_Row) {
    var mRow = TblTypeID + '_' + Mat_Row + '_' + RMat_Row;
    var tblMatProcess = GetObjectByID('TBLRMProcess_' + mRow);
    if (tblMatProcess == null) return;
    var PrTr_index = tblMatProcess.rows.length;
    var SelectedIndex, MoveIndex;
    for (var P = 0; P < PrTr_index; P++) {
        var PR_TR = tblMatProcess.rows[P];
        
        if (PR_TR.className == 'selected') {
            SelectedIndex = P;
        }
    }
    if (Type < 0) {
    //Up
        MoveIndex = (SelectedIndex == 0 ? 0 : SelectedIndex - 1);
    }
    else {
        //Down
        MoveIndex = (SelectedIndex < (PrTr_index - 1) ? SelectedIndex + 1 : (PrTr_index - 1));
    }

    MatProcess_SwapRow(mRow, SelectedIndex, MoveIndex);
    RM_PR_SetIndex(mRow, MoveIndex);
}
function MatProcess_SwapRow(TBlString,i, j) {
    SwapValueByID('txtMaterialProcess_Descr_' + TBlString, '', i, j);
    SwapValueByID('txtMaterialProcess_AddOnInfo_' + TBlString, '', i, j);
    SwapValueByID('txtProcessRef_' + TBlString, '', i, j);
    SwapValueByID('hdProcessRef_' + TBlString, '', i, j);
    SwapValueByID('txtMaterialProcess_Wastage_' + TBlString, '', i, j);
    SwapValueByID('txtMaterialProcess_Rate_' + TBlString, '', i, j);
    SwapValueByID('txtMaterialProcess_Value_' + TBlString, '', i, j);
    SwapValueByID('chkMaterialProcess_Include_' + TBlString, 'chk', i, j);
    SwapValueByID('hdMaterialProcess_Descr_' + TBlString, '', i, j);
    SwapValueByID('hdMaterialProcess_RowID_' + TBlString, '', i, j);
    SwapValueByID('hdMaterialProcess_ID_' + TBlString, '', i, j);
}
function RMatProcess_Save(mRow) {
    var tblMatProcess = GetObjectByID('TBLRMProcess_' + mRow);
    if (tblMatProcess == null) return '';
    
    var PrTr_index = tblMatProcess.rows.length;
    var P, PRstr = '', strFldSep = "^";
  
    for (P = 0; P < PrTr_index; P++) {
        PRstr += (IsBlank(PRstr) ? "" : "!")
		    + GetValueByID('hdMaterialProcess_ID_' + mRow + '_' + P)
		    + strFldSep + GetValueByID('hdMaterialProcess_Descr_' + mRow + '_' + P)
		    + strFldSep + GetValueByID('txtMaterialProcess_AddOnInfo_' + mRow + '_' + P)
            + strFldSep + GetValueByID('txtMaterialProcess_Rate_' + mRow + '_' + P)
            + strFldSep + GetValueByID('txtMaterialProcess_Wastage_' + mRow + '_' + P)
            + strFldSep + GetValueByID('chkMaterialProcess_Include_' + mRow + '_' + P, 'nchk')
            + strFldSep + GetValueByID('hdProcessRef_' + mRow + '_' + P)
            + strFldSep + GetValueByID('txtProcessRef_' + mRow + '_' + P)
            + strFldSep + GetValueByID('txtMaterialProcess_Value_' + mRow + '_' + P)
            + strFldSep + GetValueByID('hdMaterialProcess_RowID_' + mRow + '_' + P);
        
    }
    return PRstr;
}
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Raw Material Process Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://


//:::::::::::::::::::::::::::::::::::::::::::::::::::::Common Calculation Working Start(Deepak)::::::::::::::::::::::::::::::::::::::::::::://
function AllTable_Mat_Calculation() {

    var SpliT_MatType = MRPCSMaterial_MatTypeString.split("~");

    if (SpliT_MatType.length < 1) {return; }
    for (var Type = 0; Type < SpliT_MatType.length; Type++) {
        var TblType = SpliT_MatType[Type];
        var TblObj = GetObjectByID('Tbl_Mat_' + TblType);
        
        if (TblObj == null) return;
        var Tr_index = TblObj.rows.length;
        for (var iMat = 1; iMat < Tr_index; iMat++) {
            Mat_Calculation(TblType, iMat, true);

        } 


    }
    
}

function Mat_CalculationBasedOnFormula(TblTypeID, jIdx) {
    var iCalFormulaID, iTotal, iDivBy, iCalBase, iCalL, iCalW, iCalH, iCalNo,
            sBaseConsumption, sCalID, sCalL, sCalW, sCalH, sCalNo, sPackType, sTotalQty, iTotalQty;

    sBaseConsumption = 'txtBaseConsumption_' + TblTypeID + '_' + jIdx;
    sCalID = 'hdCalFormulaID_' + TblTypeID + '_' + jIdx;
    sCalL = 'txtCalFormulaL_' + TblTypeID + '_' + jIdx;
    sCalW = 'txtCalFormulaW_' + TblTypeID + '_' + jIdx;
    sCalH = 'txtCalFormulaH_' + TblTypeID + '_' + jIdx;
    sCalNo = 'txtCalFormulaNo_' + TblTypeID + '_' + jIdx;
    sTotalQty = 'txtTotalQty_' + TblTypeID + '_' + jIdx;
   
    iCalFormulaID = getInteger(GetValueByID(sCalID));
    if (iCalFormulaID < 1) return;

    iCalL = getNumeric(GetValueByID(sCalL));
    iCalW = getNumeric(GetValueByID(sCalW));
    iCalH = getNumeric(GetValueByID(sCalH));
    iCalNo = getNumeric(GetValueByID(sCalNo));
    if (iCalNo < 1) { iCalNo = 1; }

    SetValueByID(sCalL, '', iCalL);
    SetValueByID(sCalW, '', iCalW);
    SetValueByID(sCalH, '', iCalH);
    SetValueByID(sCalNo, '', iCalNo);

    iCalBase = ((iCalFormulaID % 2) > 0 ? 12 : 100);
    iDivBy = 1;
    if (iCalFormulaID > 40) {

        iCalBase = ((iCalFormulaID > 45) ? 2.54 : 1);
        iTotal = ((((iCalL / iCalBase) + (iCalW / iCalBase)) * 2) + 1.5) * ((iCalH / iCalBase) + (iCalW / iCalBase));
        iDivBy = 2400;

        iDivBy *= iCalNo;
    }
    else {
        if (iCalFormulaID > 30) {
            iTotal = 2 * ((iCalL * iCalW) + (iCalW * iCalH) + (iCalH * iCalL));
            iDivBy = iCalBase * iCalBase;
        }
        else {
            iTotal = iCalL; iDivBy = iCalBase;
            if (iCalFormulaID > 10) {
                iTotal *= iCalW;
                iDivBy *= iCalBase;

                if (iCalFormulaID > 20) {
                    iTotal *= iCalH;
                    iDivBy *= iCalBase;
                }
            }
        }

        iTotal *= iCalNo;
    }
    iTotal = roundfloat(iTotal / iDivBy, 4);
    SetValueByID(sBaseConsumption, '', iTotal);
}


function Mat_Calculation(TblTypeID, Mat_Row, jForce) {
    var TotalItem_sOverage = 0, M_Rate = 0;
    var M_sBaseConsumption, M_sWastePage = 0, M_sConsumption = 0,
    TotalItem_sOverage = getNumeric(GetValueByID('txtOverageValue')); //Total Item Qty
    if (TblTypeID == '12' || TblTypeID == '71' || TblTypeID == '11') {
       TotalItem_sOverage = getNumeric(GetValueByID('txtItemOrderQty_' + TblTypeID + '_' + Mat_Row)); //Total Item Qty
     }
  
  
    M_Rate = 'txtRate_' + TblTypeID + '_' + Mat_Row; //Material Rate If Material Buy
    M_sBaseConsumption = 'txtBaseConsumption_' + TblTypeID + '_' + Mat_Row;
    M_sWastePage = 'txtWastePage_' + TblTypeID + '_' + Mat_Row;
    M_sConsumption = 'txtConsumption_' + TblTypeID + '_' + Mat_Row;

    //If Material Calculation Formula Applicable//
    Mat_CalculationBasedOnFormula(TblTypeID, Mat_Row);
    //If Material Calculation Formula Applicable//
    
    //Mat Type 71 Calculation Start
    if (TblTypeID == '71' || TblTypeID == '12') {
        var BaseConsum = getNumeric(GetValueByID(M_sBaseConsumption));
        if (BaseConsum == 0) { SetValueByID(M_sBaseConsumption, '', 1); }
        var sCboMatCalType = 'cboMaterialCalType_' + TblTypeID + '_' + Mat_Row;
        var sCboMatCalValue = 'txtPackingMatCalValue_' + TblTypeID + '_' + Mat_Row;
        var CalValue = getNumeric(GetValueByID(sCboMatCalValue));
        var CatType = getInteger(GetValueByID(sCboMatCalType, 'vcbo'));

        if (CatType > 0) {
            if (getNumeric(CalValue) > 0) {
                TotalItem_sOverage = getNumeric(TotalItem_sOverage) / getNumeric(CalValue);
            }
            else {
                SetValueByID('txtPackingMatCalValue_' + TblTypeID + '_' + Mat_Row, '', 1);
            }

        }
        else {
            TotalItem_sOverage = getNumeric(TotalItem_sOverage) * getNumeric(CalValue);
        }

        TotalItem_sOverage = Math.ceil(TotalItem_sOverage);
    }
    //Mat Type 71 Calculation End
  
    var M_dRate = getNumeric(GetValueByID(M_Rate));
    var M_dBaseConsumption = getNumeric(GetValueByID(M_sBaseConsumption));
    var M_dWastePage = getPercentage(GetValueByID(M_sWastePage))
    var M_dConsumption = roundfloat(M_dBaseConsumption * (100 + M_dWastePage) / 100, 4);
    var iTotalQty = M_dConsumption * TotalItem_sOverage;
    var Mat_Value = roundfloat(M_dConsumption * M_dRate * TotalItem_sOverage, 2);
    iTotalQty = roundfloat(iTotalQty,4);
    //Set Value In TextBox & HiddenFeild Start
    SetValueByID(M_Rate, '', M_dRate);
    SetValueByID(M_sBaseConsumption, '', M_dBaseConsumption);
    SetValueByID(M_sWastePage, '', M_dWastePage);
    SetValueByID(M_sConsumption, '', M_dConsumption);
    SetValueByID('txtTotalQty_' + TblTypeID + '_' + Mat_Row, '', iTotalQty);
    //Set Value In TextBox & HiddenFeild Start


    if (TblTypeID == "02") {
        RM_QtyCalculation(0, TblTypeID, Mat_Row);
        TotalMaterialCostingCalculation(TblTypeID, Mat_Row)
    }
    else {
        var TQty_T = getNumeric(GetValueByID('txtTotalQty_' + TblTypeID + "_" + Mat_Row));
        var Rate_T = getNumeric(GetValueByID('txtRate_' + TblTypeID + "_" + Mat_Row));
        var TValue_T = getNumeric(TQty_T * Rate_T);
        TValue_T = roundfloat(TValue_T, 2);
        SetValueByID('txtComponentValue_' + TblTypeID + "_" + Mat_Row, '', TValue_T);
        TotalAmount(TblTypeID);
    }

    CalcMRPCSCost(1);
   
}

function TotalMaterialCostingCalculation(TblTypeID, Mat_iRow) {

    var sBuy = 'hdBuy_' + TblTypeID + '_' + Mat_iRow;
    var iBuyValue = 0,TQty=0,TValue=0,Rate=0,RM_ProcessCost=0,PR_CS=0;
    if (TblTypeID == "02") {
        iBuyValue = getInteger(GetValueByID(sBuy));
    }
    
    if (iBuyValue > 0) {

        var TblString = TblTypeID + '_' + Mat_iRow;
        var TblObj = GetObjectByID('TBL_RMAT_' + TblString);
        if (TblObj == null) { }
        var RM_Tr_Index = TblObj.rows.length;
        for (var R = 1; R < RM_Tr_Index; R++) {

        //If Raw Material Seleted Start
            if (getInteger(GetValueByID('RMchkInclude_' + TblString + '_' + R, 'nchk')) == 1) {

                RM_ProcessCost = 0;
                var TBL_RM_Process = GetObjectByID('TBLRMProcess_' + TblString + "_" + R);
                if (TBL_RM_Process != null) {
                    var RMPR_Tr_Index = TBL_RM_Process.rows.length;
                    for (var PR = 0; PR < RMPR_Tr_Index; PR++) {
                        //If Process Selected Start 
                        if (getInteger(GetValueByID('chkMaterialProcess_Include_' + TblString + '_' + R + '_' + PR, 'nchk')) == 1) {
                            PR_CS = getNumeric(GetValueByID('txtMaterialProcess_Value_' + TblString + "_" + R + "_" + PR));
                            RM_ProcessCost += PR_CS;
                        }
                        //If Process Selected End
                    }
                }

                var RMat_Amt = getNumeric(GetValueByID('txtRMatTAmt_' + TblString + "_" + R));
                TValue += getNumeric(RMat_Amt) + getNumeric(RM_ProcessCost);

            }

            //If Raw Material Seleted End
            
        }
       
    }
    else {
         
        TQty = getNumeric(GetValueByID('txtTotalQty_' + TblTypeID + "_" + Mat_iRow));
        Rate = getNumeric(GetValueByID('txtRate_' + TblTypeID + "_" + Mat_iRow));
        TValue = getNumeric(TQty * Rate);
        
    }
    TValue = roundfloat(TValue, 2);
    SetValueByID('txtComponentValue_' + TblTypeID + "_" + Mat_iRow, '', TValue);
    TotalAmount(TblTypeID);
   
 }

function TotalAmount(TblTypeID) {
    var TAmount = 0,Value=0;
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    for (var iTRow = 1; iTRow < Tr_index; iTRow++) {

        Value = getNumeric(GetValueByID('txtComponentValue_' + TblTypeID + "_" + iTRow));
        TAmount += Value;

    }
    SetValueByID('txtCSCost_' + TblTypeID, '', TAmount);

}

function RM_QtyCalculation(CType, TblTypeID, iRow, Index) {
    var TblString = TblTypeID + '_' + iRow;
    var RMatCalType = 0, RMQtyPercentage = 0, TotalQty = 0, Rate = 0, TAmt = 0;
    var TotalMatQty = getNumeric(GetValueByID('txtTotalQty_' + TblTypeID + "_" + iRow));
    //
    if (CType > 0) {
        Rate = GetValueByID('txtRMatRate_' + TblString + "_" + Index);
        RMatCalType = getInteger(GetValueByID('cboQtyCal_' + TblString + "_" + Index, 'vcbo'));
        RMQtyPercentage = roundfloat(GetValueByID('txtRMatQtyConsumation_' + TblString + "_" + Index),4);
        if (RMatCalType > 0) {
            TotalQty = (RMQtyPercentage > 0 ? getNumeric(TotalMatQty) * getNumeric(RMQtyPercentage) / 100 : 0);
        }
        else {
            TotalQty =getNumeric(TotalMatQty) * getNumeric(RMQtyPercentage);
        }

        TotalQty = roundfloat(TotalQty, 4);

        SetValueByID('txtRMatQtyConsumation_' + TblString + "_" + Index, '', RMQtyPercentage);
        SetValueByID('txtRMatQty_' + TblString + "_" + Index, '', TotalQty);
        CalculateProcessAndRMQty(TblTypeID, iRow, Index,0);//Process Calculation
        TotalRM_AmountCalculate(TblTypeID, iRow, Index);//RM Total Amount Calculation
      
        
    }
    else {
        var TblObj = GetObjectByID('TBL_RMAT_' + TblString);
        if (TblObj == null) return;
        var RM_Tr_Index = TblObj.rows.length;

        for (var R = 1; R < RM_Tr_Index; R++) {
            Rate = GetValueByID('txtRMatRate_' + TblString + "_" + R);
            RMatCalType = getInteger(GetValueByID('cboQtyCal_' + TblString + "_" + R, 'vcbo'));
            RMQtyPercentage = GetValueByID('txtRMatQtyConsumation_' + TblString + "_" + R);
            if (RMatCalType > 0) {
                TotalQty = (RMQtyPercentage > 0 ? getNumeric(TotalMatQty) * getNumeric(RMQtyPercentage) / 100 : 0);
            }
            else {
                TotalQty = getNumeric(TotalMatQty) * getNumeric(RMQtyPercentage);
            }
            TotalQty = roundfloat(TotalQty, 4);
          
            SetValueByID('txtRMatQty_' + TblString + "_" + R, '', TotalQty);

            CalculateProcessAndRMQty(TblTypeID, iRow, R,0);//Process Calculation
            TotalRM_AmountCalculate(TblTypeID, iRow, R);//RM Total Amount Calculation
           
           
        }


    }

    TotalMaterialCostingCalculation(TblTypeID, iRow);
}

function CalculateProcessAndRMQty(TblTypeID, iRow, RMIndex,Type) {
    var TblString = TblTypeID + '_' + iRow;
    var Wastage = 0, Rate = 0, TotalValue = 0, TotalRMQty = 0, RM_ReqQty = 0, TotalWastageQty = 0;
    var tblMatProcess = GetObjectByID('TBLRMProcess_' + TblString + "_" + RMIndex);
    if (tblMatProcess == null) { return; }

    TotalRMQty = getNumeric(GetValueByID('txtRMatQty_' + TblString + '_' + RMIndex));
   
   
    var RM_Tr_PRIndex = tblMatProcess.rows.length;
    for (var PR = 0; PR < RM_Tr_PRIndex; PR++) {
        if (getInteger(GetValueByID('chkMaterialProcess_Include_' + TblString + '_' + RMIndex + '_' + PR, 'nchk')) == 1) {
            Rate = getNumeric(GetValueByID('txtMaterialProcess_Rate_' + TblString + '_' + RMIndex + '_' + PR));
            Wastage = getNumeric(GetValueByID('txtMaterialProcess_Wastage_' + TblString + '_' + RMIndex + '_' + PR));
            TotalValue = getNumeric(TotalRMQty) * getNumeric(Rate);
            TotalValue = roundfloat(TotalValue, 2);

            TotalWastageQty += getNumeric(TotalRMQty) * getNumeric(Wastage) / 100;

            SetValueByID('txtMaterialProcess_Rate_' + TblString + "_" + RMIndex + '_' + PR, '', roundfloat(Rate, 2));
            SetValueByID('txtMaterialProcess_Wastage_' + TblString + "_" + RMIndex + '_' + PR, '', roundfloat(Wastage, 4));
            SetValueByID('txtMaterialProcess_Value_' + TblString + "_" + RMIndex + '_' + PR, '', TotalValue);
        }

    }

    RM_ReqQty = TotalRMQty + TotalWastageQty;
    RM_ReqQty = roundfloat(RM_ReqQty, 4);
    SetValueByID('txtRMatReqQty_' + TblString + "_" + RMIndex, '', RM_ReqQty);
    if (Type > 0) {
        TotalRM_AmountCalculate(TblTypeID, iRow, RMIndex);
        TotalMaterialCostingCalculation(TblTypeID, iRow);
    }

}

function TotalRM_AmountCalculate(TblTypeID, iRow, RMIndex) {
    var TblString = TblTypeID + '_' + iRow;
    var TotalRMQty = getNumeric(GetValueByID('txtRMatReqQty_' + TblString + '_' + RMIndex));
    var RM_Rate = getNumeric(GetValueByID('txtRMatRate_' + TblString + '_' + RMIndex));
    var TAmt = getNumeric(TotalRMQty) * getNumeric(RM_Rate);
    TAmt = roundfloat(TAmt, 2);
    SetValueByID('txtRMatTAmt_' + TblString + "_" + RMIndex, '', TAmt);
}
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Common Calculation Working End(Deepak)::::::::::::::::::::::::::::::::::::::::::::::://

function ValidationCostSheetSave(TblTypeID) {
    return true;
    var Mat_Rate = 0, Mat_Qty = 0, Msg1 = "", Msg2 = "", Msg = "";
    var RMat_Rate = 0, RMat_QtyCal = 0, RMsg1 = "", RMsg2 = "";
    var RM_PR_Rate = 0, RM_PR_Msg="";
  
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;
    for (var Mat = 1; Mat < Tr_index; Mat++) {
        var hdBuy = getInteger(GetValueByID('hdBuy_' + TblTypeID + '_' + Mat));
        Mat_Rate = getNumeric(GetValueByID('txtRate_' + TblTypeID + '_' + Mat));
        Mat_Qty = getNumeric(GetValueByID('txtTotalQty_' + TblTypeID + '_' + Mat));
        if (hdBuy < 1) { //Buy Validation Start

            if (Mat_Rate == 0) {
                Msg1 = "Material Rate could not be blank!";
               // SetAttributeByID('txtRate_' + TblTypeID + '_' + Mat, '', 'color', 'Red');
            }
            if (Mat_Qty == 0) {
                Msg2 = "Material Qty could not be blank!";
                //SetAttributeByID('txtRate_' + TblTypeID + '_' + Mat, '', 'color', 'Red');
            }


        } //Buy Validation End
        else {

        //Make Validation Start
            var RM_TBL = GetObjectByID('TBL_RMAT_' + TblTypeID + '_' + Mat);
            if (RM_TBL == null) continue;
            var RM_Tr_index = RM_TBL.rows.length;
            for (var RMat =1; RMat < RM_Tr_index; RMat++) {
                RMat_Rate = getNumeric(GetValueByID('txtRMatRate_' + TblTypeID + '_' + Mat + '_' + RMat));
                RMat_QtyCal = getNumeric(GetValueByID('txtRMatQtyConsumation_' + TblTypeID + '_' + Mat + '_' + RMat));
                if (RMat_Rate == 0) {
                    RMsg1 = "Raw Material Rate could not be blank!";
                 }

                if (RMat_QtyCal == 0) {
                    RMsg2 = "Raw Material Qty could not be blank!";
                }

                //Process Rate
                var RM_PR_TBL = GetObjectByID('TBLRMProcess_' + TblTypeID + '_' + Mat + '_' + RMat);
                if (RM_PR_TBL == null) continue;
                var RM_PR_Tr_index = RM_PR_TBL.rows.length;
                for (var PR = 0; PR < RM_PR_Tr_index; PR++) {
                    RM_PR_Rate = getNumeric(GetValueByID('txtMaterialProcess_Rate_' + TblTypeID + '_' + Mat + '_' + RMat + '_' + PR));
                    if (RM_PR_Rate == 0) {
                        RM_PR_Msg = "Process Rate could not be blank!";
                    }
                }
                //Process Rate


             }
       //Make Validation End

        }

        
    }

    if (Msg1 != "" || Msg2 != "" || RMsg1 != "" || RMsg2 != "" || RM_PR_Msg != "") {
         Msg = (Msg1 != "" ? Msg1 : "");

        if (Msg2 != "") { Msg += (Msg != "" ? "\n" : "");Msg += Msg2; }

        if (RMsg1 != "") { Msg += (Msg != "" ? "\n" : ""); Msg += RMsg1; }

        if (RMsg2 != "") { Msg += (Msg != "" ? "\n" : ""); Msg += RMsg2; }

        if (RM_PR_Msg != "") { Msg += (Msg != "" ? "\n" : ""); Msg += RM_PR_Msg; }

        alert(Msg); 
        return false;
    }

    return true;
}

function OnUnitChange(Cbo, HdUnit) {
    var CUnitID = GetValueByID(Cbo, 'vcbo');
    SetValueByID(HdUnit, '', CUnitID);
}
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Old Method Start::::::::::::::::::::::::::::::::::::::::::::::://
function MRPCSMaterial_CalcMaterialComponentValue(TblTypeID, jIdx, jForce) {
    var jComponentValue = 0, dRate, dBaseConsumption, dWastePage, dConsumption;
    var sRate, sBaseConsumption, sWastePage, sConsumption, sOverage, sTotalQty, iTotalQty; ;

    sRate = 'txtRate_' + TblTypeID + '_' + jIdx;
    sBaseConsumption = 'txtBaseConsumption_' + TblTypeID + '_' + jIdx;
    sWastePage = 'txtWastePage_' + TblTypeID + '_' + jIdx;
    sConsumption = 'txtConsumption_' + TblTypeID + '_' + jIdx;

    sTotalQty = 'txtTotalQty_' + TblTypeID + '_' + jIdx;
    sOverage = getNumeric(GetValueByID('txtOverageValue'));
    if (TblTypeID == '71') {
        var BaseConsum = getNumeric(GetValueByID(sBaseConsumption));
        if (BaseConsum == 0) { SetValueByID(sBaseConsumption, '', 1); }
        sCboMatCalType = 'cboMaterialCalType_' + TblTypeID + '_' + jIdx;
        sCboMatCalValue = 'txtPackingMatCalValue_' + TblTypeID + '_' + jIdx;
        var CalValue = getNumeric(GetValueByID(sCboMatCalValue));
        var CatType = getInteger(GetValueByID(sCboMatCalType, 'vcbo'));
        if (CatType > 0) {
            if (getNumeric(CalValue) > 0) {
                sOverage = getNumeric(sOverage) / getNumeric(CalValue);
            }
            else {
                SetValueByID('txtPackingMatCalValue_' + TblTypeID + '_' + jIdx, '', 1);
            }

        }
        else {
            sOverage = getNumeric(sOverage) * getNumeric(CalValue);
        }
        sOverage = Math.ceil(sOverage);
    }
    dRate = getNumeric(GetValueByID(sRate));
    SetValueByID(sRate, '', dRate);

    dBaseConsumption = getNumeric(GetValueByID(sBaseConsumption));
    SetValueByID(sBaseConsumption, '', dBaseConsumption);

    dWastePage = getPercentage(GetValueByID(sWastePage))
    SetValueByID(sWastePage, '', dWastePage);

    // SetValueByID(sConsumption, '', getNumeric(GetValueByID(sConsumption)));
    dConsumption = roundfloat(dBaseConsumption * (100 + dWastePage) / 100, 4);
    SetValueByID(sConsumption, '', dConsumption);
    iTotalQty = dConsumption * sOverage;
    jComponentValue = roundfloat(dConsumption * dRate * sOverage, 2);

    if (jForce) {
        SetValueByID('txtComponentValue_' + TblTypeID + '_' + jIdx, '', jComponentValue);
        SetValueByID('hdComponentValueModified_' + TblTypeID + '_' + jIdx, '', 0);
    }
    else {
        SetValueByID('txtComponentValue_' + TblTypeID + '_' + jIdx, '', getNumeric(GetValueByID('txtComponentValue_' + TblTypeID + '_' + jIdx)));
        SetValueByID('hdComponentValueModified_' + TblTypeID + '_' + jIdx, '',
                    ((getNumeric(GetValueByID('txtComponentValue_' + TblTypeID + '_' + jIdx)) == jComponentValue) ? 0 : 1));
    }

    SetAttributeByID('txtComponentValue_' + TblTypeID + '_' + jIdx, '', 'fontWeight',
            (getNumeric(GetValueByID('hdComponentValueModified_' + TblTypeID + '_' + jIdx)) > 0 ? "Bold" : ""));
    SetValueByID('txtTotalQty_' + TblTypeID + '_' + jIdx, '', iTotalQty);

    // RM_QtyCalculation(0, TblTypeID, jIdx);

    MRPCSMaterial_CalcCSMaterialCost(TblTypeID);
}
function MRPCSMaterial_CalcCSMaterialCost(TblTypeID) {

    var iCS, jTotalCost = 0, ProcessCost = 0;
    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    for (i = 1; i < Tr_index; i++) {
        if (GetValueByID('chkInclude_' + TblTypeID + '_' + i, 'chk')) {
            jTotalCost += getNumeric(GetValueByID('txtComponentValue_' + TblTypeID + '_' + i));

            if (TblTypeID == '02') {
               // ProcessCost += getNumeric(CalculateProcessTotalValue(TblTypeID + '_' + i));

            }

        }

        SetValueByID('txtCSCost_' + TblTypeID, '', getNumeric(jTotalCost) + getNumeric(ProcessCost));
        SetAttributeByID('txtCSCost_' + TblTypeID, '', 'readOnly', getNumeric(jTotalCost) + getNumeric(ProcessCost) > 0);

    }
    CalcMRPCSCost(1);
}



function MRPCSMaterial_CalFormulaChange(TblTypeID, jIdx) {
    var iCalFormulaID, iTotal, iDivBy, iCalBase, iCalL, iCalW, iCalH, iCalNo,
            sBaseConsumption, sCalID, sCalL, sCalW, sCalH, sCalNo, sPackType, sOverage, sTotalQty, iTotalQty;

    sBaseConsumption = 'txtBaseConsumption_' + TblTypeID + '_' + jIdx;
    sCalID = 'hdCalFormulaID_' + TblTypeID + '_' + jIdx;
    sCalL = 'txtCalFormulaL_' + TblTypeID + '_' + jIdx;
    sCalW = 'txtCalFormulaW_' + TblTypeID + '_' + jIdx;
    sCalH = 'txtCalFormulaH_' + TblTypeID + '_' + jIdx;
    sCalNo = 'txtCalFormulaNo_' + TblTypeID + '_' + jIdx;
    sTotalQty = 'txtTotalQty_' + TblTypeID + '_' + jIdx;
    sOverage = getNumeric(GetValueByID('txtOverageValue'));
    iCalFormulaID = getInteger(GetValueByID(sCalID));
    if (iCalFormulaID < 1) return;

    iCalL = getNumeric(GetValueByID(sCalL));
    iCalW = getNumeric(GetValueByID(sCalW));
    iCalH = getNumeric(GetValueByID(sCalH));
    iCalNo = getNumeric(GetValueByID(sCalNo));
    if (iCalNo < 1) { iCalNo = 1; }

    SetValueByID(sCalL, '', iCalL);
    SetValueByID(sCalW, '', iCalW);
    SetValueByID(sCalH, '', iCalH);
    SetValueByID(sCalNo, '', iCalNo);

    iCalBase = ((iCalFormulaID % 2) > 0 ? 12 : 100);
    iDivBy = 1;
    if (iCalFormulaID > 40) {

        iCalBase = ((iCalFormulaID > 45) ? 2.54 : 1);
        iTotal = ((((iCalL / iCalBase) + (iCalW / iCalBase)) * 2) + 1.5) * ((iCalH / iCalBase) + (iCalW / iCalBase));
        iDivBy = 2400;

        iDivBy *= iCalNo;
    }
    else {
        if (iCalFormulaID > 30) {
            iTotal = 2 * ((iCalL * iCalW) + (iCalW * iCalH) + (iCalH * iCalL));
            iDivBy = iCalBase * iCalBase;
        }
        else {
            iTotal = iCalL; iDivBy = iCalBase;
            if (iCalFormulaID > 10) {
                iTotal *= iCalW;
                iDivBy *= iCalBase;

                if (iCalFormulaID > 20) {
                    iTotal *= iCalH;
                    iDivBy *= iCalBase;
                }
            }
        }

        iTotal *= iCalNo;
    }
    iTotal = roundfloat(iTotal / iDivBy, 4);
    iTotalQty = sOverage * iTotal;
    SetValueByID(sBaseConsumption, '', iTotal);
    SetValueByID(sTotalQty, '', iTotalQty);
    MRPCSMaterial_CalcMaterialComponentValue(TblTypeID, jIdx, true);
}


function jsChangePackType1(TblTypeID) {
    var i, sPackType, sItemTypeID;
    if (MRPCSMaterial_MRPPackCalculation < 1) return;
    MRPCSMaterial_InnerItemTypeID = ''; MRPCSMaterial_MaterItemTypeID = '';

    var TblObj = GetObjectByID('Tbl_Mat_' + TblTypeID);
    if (TblObj == null) return;
    var Tr_index = TblObj.rows.length;

    for (i = 1; i < Tr_index; i++) {
        if (!IsBlank(MRPCSMaterial_InnerItemTypeID) && !IsBlank(MRPCSMaterial_MaterItemTypeID)) continue;
        iPackType = getInteger(GetValueByID('cboPackType_' + TblTypeID + '_' + i, 'vcbo'));
        sItemTypeID = GetValueByID('hdItemTypeID_' + TblTypeID + '_' + i);
        if (sItemTypeID == '71' && iPackType > 0) {
            if (IsBlank(MRPCSMaterial_InnerItemTypeID) && iPackType == 1) MRPCSMaterial_InnerItemTypeID = TblTypeID + "_" + i;
            if (IsBlank(MRPCSMaterial_MaterItemTypeID) && iPackType == 2) MRPCSMaterial_MaterItemTypeID = TblTypeID + "_" + i;
        }
    }
    if (!IsBlank(MRPCSMaterial_InnerItemTypeID)) UpdateMaterialCBM(TblTypeID, 0);
    if (!IsBlank(MRPCSMaterial_MaterItemTypeID)) UpdateMaterialCBM(TblTypeID, 1);
}
function UpdateMaterialCBM(TblTypeID, iRecType)        //iRecType = 0~Inner|1~Master
{
    var iFormula = 0, dblUnit = 0.0, arrIndex, dblDimn0, dblDimn1, dbiDimn2, sKey, sField, sPackType, iQty;
    sKey = ((iRecType < 1) ? MRPCSMaterial_InnerItemTypeID : MRPCSMaterial_MaterItemTypeID);
    sField = ((iRecType < 1) ? 'txtIPDimn' : 'txtOPDimn');

    if (IsBlank(sKey)) return;

    arrIndex = sKey.split('_');
    iFormula = GetValueByID('hdCalFormulaID_' + sKey);
    if ((iFormula % 2) > 0) {
        if (getInteger(GetValueByID('hdOpDimnUnit')) == 0) dblUnit = 1;
        else dblUnit = 1 / 2.54;
    }
    else {
        if (getInteger(GetValueByID('hdOpDimnUnit')) == 1) dblUnit = 1;
        else dblUnit = 2.54;
    }

    dblDimn0 = getNumeric(GetValueByID(sField + '0')) * dblUnit;
    dblDimn1 = getNumeric(GetValueByID(sField + '1')) * dblUnit;
    dblDimn2 = getNumeric(GetValueByID(sField + '2')) * dblUnit;

    SetValueByID('txtCalFormulaL_' + sKey, '', roundfloat(dblDimn0, 4));
    SetValueByID('txtCalFormulaW_' + sKey, '', roundfloat(dblDimn1, 4));
    SetValueByID('txtCalFormulaH_' + sKey, '', roundfloat(dblDimn2, 4));

    sPackType = 'cboPackType_' + sKey;
    if (getInteger(GetValueByID(sPackType, 'vcbo')) == 2) {
        iQty = getInteger(GetValueByID('txtIPNo0')) * getInteger(GetValueByID('txtIPNo1')) * getInteger(GetValueByID('txtIPNo2'));
        SetValueByID('txtCalFormulaNo_' + sKey, '', iQty);
    }

    MRPCSMaterial_CalFormulaChange(TblTypeID, arrIndex[1]);
}

function MRPCSMaterial_StyleCostsheetColorFed1(TblTypeID, jIdx) {

    var objID = GetObjectByID('hdColorID_' + TblTypeID + '_' + jIdx);
    var objDs = GetObjectByID('txtColor_' + TblTypeID + '_' + jIdx);

    var jColorString = '';
    if (AjaxObj == null) return;

    jColorString = AjaxObj.GetColorID(objDs.value, "").value;
    arrColor = jColorString.split('|!|');
    if (arrColor.length > 1) {
        if (!IsBlank(arrColor[1])) objDs.value = arrColor[0];
        objID.value = arrColor[1];
        objDs.style.color = (IsBlank(arrColor[1]) ? 'red' : '');
    }
}
//:::::::::::::::::::::::::::::::::::::::::::::::::::::Old Method End::::::::::::::::::::::::::::::::::::::::::::::://







//----------------------------------Unit Conversion-------------------------------------------------------
//----------------------------------Unit Conversion-------------------------------------------------------
function UnitConversionChanged() {
    SetValueByID('hdItemUnit', '', GetValueByID('cboUnit', 'vcbo'));
    UnitConversion(GetValueByID('hdPOItemUnit'), GetValueByID('cboUnit', 'vcbo'), getNumeric(GetValueByID('txtPOItemQty')), 'txtQty');

}

function UnitConversion(Unit1, Unit2,Qty,DisplayControl) {
    var ReturnQty = 0, sConstr = "", numval = 0;
    
    var UnitArray = new Array();
    if (Unit1 == Unit2) {
        ReturnQty = Qty;
        document.getElementById("UCImg").style.visibility = "hidden";
        SetValueByID('hdUnitConversionExit', '', 0);
    }
    else {

        sConstr = MRPEDITranx.GetUnitConversion(Unit1, Unit2).value;
        if (sConstr != "") {
            UnitArray = sConstr.split("|");

            if (UnitArray.length > 1) {
                numval = getNumeric(UnitArray[1]);
                //Main Method
                //In This Part Find Consum Qty
                if (UnitArray[0] == "F") {
                    ReturnQty = Qty * numval;
                }
                else {
                    ReturnQty = Qty / numval;
                }
                //In This Part Find Consum Qty
                //Main Method
                document.getElementById("UCImg").style.visibility = "hidden";
                SetValueByID('hdUnitConversionExit', '', 0);
            }
            else {
                document.getElementById("UCImg").style.visibility = "visible";
                SetValueByID('hdUnitConversionExit', '', 1);
            }


        }
        else {
            document.getElementById("UCImg").style.visibility = "visible";
            SetValueByID('hdUnitConversionExit', '', 1);
        }



    }
    //alert(ReturnQty);
    SetValueByID(DisplayControl, '', roundfloat(ReturnQty, 4));
    CalculateOverage();
}

//----------------------------------Unit Conversion-------------------------------------------------------
//----------------------------------Unit Conversion-------------------------------------------------------

