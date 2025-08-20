// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntry_FabricInspection = null;
var InspectionReportEntry_FabricInspection_Cols = 0;
var InspectionReportEntry_FabricInspection_Heading_Rows = 0;
var InspectionReportEntry_FabricInspection_Records = 0;

var InspectionReportEntry_FabricInspection_ListIndex = -1;
var InspectionReportEntry_FabricInspection_Mode = 0;
var InspectionReportEntry_FabricInspection_FieldType = '';
var InspectionReportEntry_FabricInspection_ShowTotal = '';

function InspectionReportEntry_FabricInspection_setVars(iMode, iScreenType, sHeader, sFieldType, sShowTotal) {
    InspectionReportEntry_FabricInspection_Mode = iMode;
   InspectionReportEntry_FabricInspection_FieldType = sFieldType;
   InspectionReportEntry_FabricInspection_ShowTotal = sShowTotal;
   tblInspectionReportEntry_FabricInspection = GetObjectByID('InspectionReportEntry_FabricInspection_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;&nbsp;|<input type='checkbox' name='chkInspectionReportEntry_FabricInspection_IncludeAll' id='chkInspectionReportEntry_FabricInspection_IncludeAll' value='1' onclick=SetArrayValueByID('chkInspectionReportEntry_FabricInspection_Include','chk',this.checked,InspectionReportEntry_FabricInspection_Records,true) style='visibility:hidden' />";
    sVal += sHeader + "|&nbsp;" + sCap_51_804 + "&nbsp;|&nbsp;" + sCap_51_805 + "&nbsp;|&nbsp;" + sCap_51_806 + "&nbsp;|&nbsp;" + sCap_51_807 + "&nbsp;|&nbsp;" + sCap_51_808 + "&nbsp;|&nbsp;" + sCap_51_809 + "&nbsp;|&nbsp;" + sCap_51_810 + "&nbsp;"
    if (InspectionReportEntry_FabricInspection_Mode > 0) {
        sVal += "|&nbsp;<a class='AncHomePage' href=javascript:jsFabricInspectionAdd(0) >" + sCap_00_01 + "</a>&nbsp;"
             + "<img id='img_InspectionReportEntry_FabricInspection_AddHelpIcon' name='img_InspectionReportEntry_FabricInspection_AddHelpIcon'"
             + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible":"hidden") + ";' "
             + " src= '" + jRootPath + "/sysImages/add.gif' alt='" + sCap_51_274 + "' onclick=javascript:jsFabricInspectionAdd(0) />&nbsp;"; 
    }
    else {
        sVal += "|&nbsp;&nbsp;"
    }

    InspectionReportEntry_FabricInspection_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntry_FabricInspection_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntry_FabricInspection_ListIndex) return;
    InspectionReportEntry_FabricInspection_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntry_FabricInspection, iNewIndex, InspectionReportEntry_FabricInspection_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntry_FabricInspection_putHeading(sHeading) {
    if (tblInspectionReportEntry_FabricInspection == null) return;

    var i, iWidth, objRow, objCell, aCells;
    objRow = tblInspectionReportEntry_FabricInspection.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntry_FabricInspection.insertRow(InspectionReportEntry_FabricInspection_Records);
        InspectionReportEntry_FabricInspection_Records++;
    }
    InspectionReportEntry_FabricInspection_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    InspectionReportEntry_FabricInspection_Cols = aCells.length;
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == aCells.length - 1) objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "1%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1 || i == aCells.length - 2) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntry_FabricInspection_addItem(sRowID, iGSMRequired, iGSMActual, iGSMDiff, iOdrQty, iPceWt, iFabConsm, sRemark, iSelected, sLvl) {
    var i, iCol, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell, arrLvl, arrFT;
    
    iRow = InspectionReportEntry_FabricInspection_Records;
    objRow = tblInspectionReportEntry_FabricInspection.insertRow(iRow);
    InspectionReportEntry_FabricInspection_Records++;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New_' + iRow;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    arrLvl = sLvl.split("|");
    arrFT = InspectionReportEntry_FabricInspection_FieldType.split("|");

    for (i = 0, iCol = 0; i < 14; i++) {
        if (i > 1 && i < 7 && getInteger(arrFT[i - 2]) < 0) continue;
        objCell = objRow.insertCell(iCol++);

        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntry_FabricInspection_Heading_Rows + 1) + ".&nbsp;</span>"
                  + "<input type='hidden' id='hdInspectionReportEntry_FabricInspection_RowID_" + iRow + "' name='hdInspectionReportEntry_FabricInspection_RowID_" + iRow + "' value='" + sRowID + "' />";
                sAlign = "right";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkInspectionReportEntry_FabricInspection_Include_" + iRow + "' name='chkInspectionReportEntry_FabricInspection_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " disabled ") + " />";
                sAlign = "center";
                break;

            case 2:             // Dynamic Column
            case 3:
            case 4:
            case 5:
            case 6:
                iVal = getInteger(arrFT[i - 2]);
                sAlign = (iVal > 0 ? "right" : "left");
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_ColDescr_" + (i - 2) + "_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_ColDescr_" + (i - 2) + "_" + iRow + "' "
                    + " value='" + arrLvl[i - 2] + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? (iVal > 0 ? " onblur='jsCalcTotalCount(" + iRow + ", " + (i - 2) + ", 0)' " : "") : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:" + sAlign + ";background-Color: transparent;' />";
                break;

            case 7:             // GSM - Required
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_GSMRequired_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_GSMRequired_" + iRow + "' "
                    + " value='" + iGSMRequired + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' onblur='jsCalculateGSMAmt(" + iRow + ")' />";
                sAlign = "right";
                break;

            case 8:             // GSM - Actual
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_GSMActual_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_GSMActual_" + iRow + "' "
                    + " value='" + iGSMActual + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' onblur='jsCalculateGSMAmt(" + iRow + ")' />";
                sAlign = "right";
                break;

            case 9:             // GSM - Difference
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_GSMDiff_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_GSMDiff_" + iRow + "' "
                    + " value='" + iGSMDiff + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' />";
                sAlign = "right";
                break;

            case 10:             // Order Qty
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_OrderQty_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_OrderQty_" + iRow + "' "
                    + " value='" + iOdrQty + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' onblur='jsCalculateFabConsumption(" + iRow + ")' />";
                sAlign = "right";
                break;

            case 11:             // PCE. Wt.
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_PceWt_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_PceWt_" + iRow + "' "
                    + " value='" + iPceWt + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' onblur='jsCalculateFabConsumption(" + iRow + ")' />";
                sAlign = "right";
                break;

            case 12:             // Fab. Consump.
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_FabConsm_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_FabConsm_" + iRow + "' "
                    + " value='" + iFabConsm + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "right";
                break;

            case 13:             // Remark
                objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Remark_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Remark_" + iRow + "' "
                    + " value='" + ((sRemark == '') ? '' : sRemark) + "' " + (InspectionReportEntry_FabricInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i < 2) ? "1%" : "10%");
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
       // jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntry_FabricInspection_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    sVal = (InspectionReportEntry_FabricInspection_Records > InspectionReportEntry_FabricInspection_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkInspectionReportEntry_FabricInspection_IncludeAll', 'chk', 'visibility', sVal);
}

function InspectionReportEntry_FabricInspection_Footer() {
    if (tblInspectionReportEntry_FabricInspection == null) return;
    var i, iCol, iRow, sHTML, objRow, objCell, arrFT, sAlign;

    arrFT = InspectionReportEntry_FabricInspection_FieldType.split("|");
    iRow = getNumeric(InspectionReportEntry_FabricInspection_Records);
    objRow = tblInspectionReportEntry_FabricInspection.insertRow(iRow);
    
    objRow.style.backgroundColor = TABLE_FOOTER_COLOR;
    objRow.style.color = TABLE_FOOTER_FORECOLOR;
    
    for (i = 0, iCol = 0; i < 13; i++) {
        if (i > 0 && i < 11 && getInteger(arrFT[i - 1]) < 0) continue;
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 		 // Total
                objCell.colSpan = "2";
                sHTML = "<span name='divTotal' id='divTotal' class='questext2 bold'>&nbsp;Total&nbsp;</span>";
                break;

            case 1:           // Dynamic Column
            case 2:
            case 3:
            case 4:
            case 5:
            case 6:
            case 7:
            case 8:
            case 9:
            case 10:
                sHTML = "&nbsp;";
                if (getInteger(arrFT[i - 1]) > 0 && getInteger(InspectionReportEntry_FabricInspection_ShowTotal.substr(i - 1, 1)) > 0) {
                    sHTML += "<input type='text' name='txtTInspectionReportEntry_FabricInspection_ColDescr_" + (i - 1) + "' id='txtTInspectionReportEntry_FabricInspection_ColDescr_" + (i - 1) + "' readonly "
                        + " value='' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: right; width:98%;' />";
                }
                break;

            case 11:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

//            case 12:
//                objCell.colSpan = "2";
//                sHTML = "&nbsp;";
//                break;

            case 12:          // Remark
                objCell.colSpan = "2";
                sHTML = "&nbsp;<input type='text' name='txtTInspectionReportEntry_FabricInspection_Remark' id='txtTInspectionReportEntry_FabricInspection_Remark' readonly "
                    + " value='' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: right; width:98%;' />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", ((i < 1) ? "left" : "right"), "middle", ((i < 1) ? "1%" : "10%"));
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
    }   // for
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function jsCalcTotalCount(jIdx, jCol, iColType) {               //iColType=0~Dynamic Column|1~Point/ROLL
    var sFieldName, iVal = 0;
    sFieldName = "InspectionReportEntry_FabricInspection_" + ((iColType < 1) ? "ColDescr_" + jCol + "" : "PointPerRoll");

    // ---------- Check Numeric --------------------------------------------------
    iVal = getNumeric(GetValueByID('txt' + sFieldName + '_' + jIdx));
    SetValueByID('txt' + sFieldName + '_' + jIdx, '', iVal);
    // ---------------------------------------------------------------------------

    // ---------- Compute Total --------------------------------------------------
    if (iColType < 1 && getInteger(InspectionReportEntry_FabricInspection_ShowTotal.substr(jCol, 1)) < 1) return;
    iVal = CalcArrayTotalByID('txt' + sFieldName, InspectionReportEntry_FabricInspection_Records);
    SetValueByID('txtT' + sFieldName, '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------
}

function jsCalcTotalCountAll() {
    var jCol, iVal = 0;
    // ---------- Compute Total --------------------------------------------------
    for (jCol = 0; jCol <= 10; jCol++) {
        if (getInteger(InspectionReportEntry_FabricInspection_ShowTotal.substr(jCol, 1)) > 0) {
            iVal = CalcArrayTotalByID('txtInspectionReportEntry_FabricInspection_ColDescr_' + jCol, InspectionReportEntry_FabricInspection_Records);
            SetValueByID('txtTInspectionReportEntry_FabricInspection_ColDescr_' + jCol, '', ((iVal == 0) ? '' : iVal));
        }
    }

    iVal = CalcArrayTotalByID('txtInspectionReportEntry_FabricInspection_FabConsm', InspectionReportEntry_FabricInspection_Records);
    //SetValueByID('txtTInspectionReportEntry_FabricInspection_Remark', '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------
}
// ================================================================================================

// ============= Add ==============================================================================
function jsFabricInspectionAdd(iCallFrom) {
    var sVal;
    sVal = "|||||||||"
    // --- Insert Row ----------------------
    InspectionReportEntry_FabricInspection_addItem('', 0, 0, 0, 0, 0, 0, '', 1, sVal);
    // --- Focus on New Row ----------------
    if (iCallFrom < 2) {
        SetAttributeByID('txtInspectionReportEntry_FabricInspection_ColDescr_0_' + (getInteger(InspectionReportEntry_FabricInspection_Records) - 1), '','focus','');
    }
}
// ================================================================================================

// ============= Save =============================================================================
function InspectionReportEntry_FabricInspection_Save() {
    var i, k, sSaveStr = '', sSep = "!~|";

    for (i = InspectionReportEntry_FabricInspection_Heading_Rows; i < InspectionReportEntry_FabricInspection_Records; i++) {
        if (GetValueByID('chkInspectionReportEntry_FabricInspection_Include_' + i, 'chk') && IsBlank(GetValueByID('txtInspectionReportEntry_FabricInspection_ColDescr_0_' + i))) {
            InspectionReportEntry_FabricInspection_SetIndex(i);
            SetAttributeByID('txtInspectionReportEntry_FabricInspection_ColDescr_0_' + i, '', 'focus', '');
            alert(sCap_51_282);
            return false;
        }

        sSaveStr += ((sSaveStr != '') ? '|~!' : '') 
            + GetValueByID('hdInspectionReportEntry_FabricInspection_RowID_' + i)
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_GSMRequired_' + i))
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_GSMActual_' + i))
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_GSMDiff_' + i))
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_OrderQty_' + i))
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_PceWt_' + i))
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_FabConsm_' + i))
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Remark_' + i)
            + sSep + GetValueByID('chkInspectionReportEntry_FabricInspection_Include_' + i, 'nchk');
        for (k = 0; k < 10; k++) {
            sSaveStr += sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_ColDescr_' + k + '_' + i);
        }
    }

    SetValueByID('hdQRItemDetails_FabricInspection_Save', '', sSaveStr);
    return true;
}

// Calculate GSM Amount Diff
function jsCalculateGSMAmt(iRow) {
    var gSMRequired, gSMActual, gSMDiff, diffID;
    gSMRequired = GetValueByID('txtInspectionReportEntry_FabricInspection_GSMRequired_' + iRow);
    gSMActual = GetValueByID('txtInspectionReportEntry_FabricInspection_GSMActual_' + iRow);
    gSMDiff = gSMRequired - gSMActual;
    diffID = 'txtInspectionReportEntry_FabricInspection_GSMDiff_' + iRow
    SetValueByID(diffID, '', gSMDiff);
}


// Calculate Fabric Consumption
function jsCalculateFabConsumption(iRow) {
    var orderQty, pieceWt, fabConsumption, fabConsumptionID;
    orderQty = GetValueByID('txtInspectionReportEntry_FabricInspection_OrderQty_' + iRow);
    pieceWt = GetValueByID('txtInspectionReportEntry_FabricInspection_PceWt_' + iRow);
    fabConsumption = orderQty * pieceWt;
    fabConsumptionID = 'txtInspectionReportEntry_FabricInspection_FabConsm_' + iRow
    SetValueByID(fabConsumptionID, '', fabConsumption);
}

// ================================================================================================
