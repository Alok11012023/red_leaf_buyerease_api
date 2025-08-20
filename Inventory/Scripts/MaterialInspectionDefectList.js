// ============= Constants ========================================================================
//------ Constants ------//
var tblMaterialInspectionDefectList = null;
var MaterialInspectionDefectList_Cols = 0;
var MaterialInspectionDefectList_Heading_Rows = 0;
var MaterialInspectionDefectList_Records = 0;

var MaterialInspectionDefectList_ListIndex = -1;
var MaterialInspectionDefectList_Mode = 0;
var MaterialInspectionDefectList_FieldType = '';
var MaterialInspectionDefectList_ShowTotal = '';

function MaterialInspectionDefectList_setVars(iMode, iScreenType, sHeader, sFieldType, sShowTotal) {
    MaterialInspectionDefectList_Mode = iMode;
   MaterialInspectionDefectList_FieldType = sFieldType;
   MaterialInspectionDefectList_ShowTotal = sShowTotal;
   tblMaterialInspectionDefectList = GetObjectByID('MaterialInspectionDefectList_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;&nbsp;|<input type='checkbox' name='chkMaterialInspectionDefectList_IncludeAll' id='chkMaterialInspectionDefectList_IncludeAll' value='1' onclick=SetArrayValueByID('chkMaterialInspectionDefectList_Include','chk',this.checked,MaterialInspectionDefectList_Records,true) style='visibility:hidden' />";
    sVal += sHeader + "|&nbsp;" + sCap_51_811 + "&nbsp;|&nbsp;" + sCap_51_812 + "&nbsp;|&nbsp;" + sCap_51_813 + "&nbsp;|&nbsp;" + sCap_51_814 + "&nbsp;|&nbsp;" + sCap_51_815 + "&nbsp;|&nbsp;" + sCap_51_816 + "&nbsp;|&nbsp;" + sCap_51_817 + "&nbsp;|&nbsp;" + sCap_51_818 + "&nbsp;|&nbsp;" + sCap_51_819 + "&nbsp;|&nbsp;" + sCap_51_820 + "&nbsp;|&nbsp;" + sCap_51_821 + "&nbsp;|&nbsp;" + sCap_51_822 + "&nbsp;|&nbsp;" + sCap_51_823 + "&nbsp;"
    if (MaterialInspectionDefectList_Mode > 0) {
        sVal += "|&nbsp;<a class='AncHomePage' href=javascript:jsFabricInspectionDefectListAdd(0) >" + sCap_00_01 + "</a>&nbsp;"
             + "<img id='img_MaterialInspectionDefectList_AddHelpIcon' name='img_MaterialInspectionDefectList_AddHelpIcon'"
             + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible":"hidden") + ";' "
             + " src= '" + jRootPath + "/sysImages/add.gif' alt='" + sCap_51_274 + "' onclick=javascript:jsFabricInspectionDefectListAdd(0) />&nbsp;"; 
    }
    else {
        sVal += "|&nbsp;&nbsp;"
    }

    MaterialInspectionDefectList_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function MaterialInspectionDefectList_SetIndex(iNewIndex) {
    if (iNewIndex == MaterialInspectionDefectList_ListIndex) return;
    MaterialInspectionDefectList_ListIndex = iNewIndex;
    jsTableSelectRow(tblMaterialInspectionDefectList, iNewIndex, MaterialInspectionDefectList_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MaterialInspectionDefectList_putHeading(sHeading) {
    if (tblMaterialInspectionDefectList == null) return;

    var i, iWidth, objRow, objCell, aCells;
    objRow = tblMaterialInspectionDefectList.rows[0];
    if (objRow == undefined) {
        objRow = tblMaterialInspectionDefectList.insertRow(MaterialInspectionDefectList_Records);
        MaterialInspectionDefectList_Records++;
    }
    MaterialInspectionDefectList_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    MaterialInspectionDefectList_Cols = aCells.length;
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

function MaterialInspectionDefectList_addItem(sRowID, sColour, iWeight, iDyePatches, iStreaks, iNeedleHole, iKnittingHole, iShutOffTear, iSinkerLine, iDeadCotton, iFTMarks, iContamination, sOthers, sResult, iSelected, sLvl) {
    var i, iCol, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell, arrLvl, arrFT;

    iRow = MaterialInspectionDefectList_Records;
    objRow = tblMaterialInspectionDefectList.insertRow(iRow);
    MaterialInspectionDefectList_Records++;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New_' + iRow;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    arrLvl = sLvl.split("|");
    arrFT = MaterialInspectionDefectList_FieldType.split("|");

    for (i = 0, iCol = 0; i < 18; i++) {
        if (i > 1 && i < 6 && getInteger(arrFT[i - 2]) < 0) continue;
        objCell = objRow.insertCell(iCol++);

        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - MaterialInspectionDefectList_Heading_Rows + 1) + ".&nbsp;</span>"
                  + "<input type='hidden' id='hdMaterialInspectionDefectList_RowID_" + iRow + "' name='hdMaterialInspectionDefectList_RowID_" + iRow + "' value='" + sRowID + "' />";
                sAlign = "right";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkMaterialInspectionDefectList_Include_" + iRow + "' name='chkMaterialInspectionDefectList_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (MaterialInspectionDefectList_Mode > 0 ? "" : " disabled ") + " />";
                sAlign = "center";
                break;

            case 2:        // Dynamic Column       
            case 3:            
            case 4:
                iVal = getInteger(arrFT[i - 2]);
                sAlign = (iVal > 0 ? "right" : "left");
                sHTML = "<input type='text' name='txtMaterialInspectionDefectList_ColDescr_" + (i - 2) + "_" + iRow + "' id='txtMaterialInspectionDefectList_ColDescr_" + (i - 2) + "_" + iRow + "' "
                    + " value='" + arrLvl[i - 2] + "' " + (MaterialInspectionDefectList_Mode > 0 ? (iVal > 0 ? " onblur='jsCalcTotalCountForFabInspDefectList(" + iRow + ", " + (i - 2) + ", 0, this)' " : "") : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:" + sAlign + ";background-Color: transparent;' />";
                break;

            case 5:         // Colour
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Colour_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Colour_" + iRow + "' "
                    + " value='" + sColour + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' />";
                break;                

            case 6:             // Weight
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Weight_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Weight_" + iRow + "' "
                    + " value='" + iWeight + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 7:             // Defects Found - Dye Patches
                //objCell.colSpan = "1";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_DyePatches_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_DyePatches_" + iRow + "' "
                    + " value='" + iDyePatches + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 8:             // Defects Found - Streaks
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Streaks_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Streaks_" + iRow + "' "
                    + " value='" + iStreaks + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 9:             // Defects Found - Needle Holes
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_NeedleHoles_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_NeedleHoles_" + iRow + "' "
                    + " value='" + iNeedleHole + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 10:             // Defects Found - Knitting Holes
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_KnittingHoles_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_KnittingHoles_" + iRow + "' "
                    + " value='" + iKnittingHole + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 11:            // Defects Found - ShutOff Tear
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_ShutOffTear_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_ShutOffTear_" + iRow + "' "
                    + " value='" + iShutOffTear + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 12:             // Defects Found - Sinker Line
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_SinkerLine_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_SinkerLine_" + iRow + "' "
                    + " value='" + iSinkerLine + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 13:             // Defects Found - Dead Cotton
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_DeadCotton_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_DeadCotton_" + iRow + "' "
                    + " value='" + iDeadCotton + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 14:             // Defects Found - Fabric Twist Marks
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_FabricTwistMarks_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_FabricTwistMarks_" + iRow + "' "
                    + " value='" + iFTMarks + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 15:             // Defects Found - Contaminations
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Contaminations_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Contaminations_" + iRow + "' "
                    + " value='" + iContamination + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 16:             // Defects Found - Others
                //objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Others_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Others_" + iRow + "' "
                    + " value='" + sOthers + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:right;background-Color: transparent;' />";
                sAlign = "left";
                break;

            case 17:             // Result
                objCell.colSpan = "2";
                sHTML = "<input type='text' name='txtInspectionReportEntry_FabricInspection_Result_" + iRow + "' id='txtInspectionReportEntry_FabricInspection_Result_" + iRow + "' "
                    + " value='" + ((sResult == '') ? '' : sResult) + "' " + (MaterialInspectionDefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:centre;background-Color: transparent;' />";
                sAlign = "right";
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
    objRow.setAttribute("onclick", "MaterialInspectionDefectList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    sVal = (MaterialInspectionDefectList_Records > MaterialInspectionDefectList_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkMaterialInspectionDefectList_IncludeAll', 'chk', 'visibility', sVal);
}

function MaterialInspectionDefectList_Footer() {
    if (tblMaterialInspectionDefectList == null) return;
    var i, iCol, iRow, sHTML, objRow, objCell, arrFT, sAlign;

    arrFT = MaterialInspectionDefectList_FieldType.split("|");
    iRow = getNumeric(MaterialInspectionDefectList_Records);
    objRow = tblMaterialInspectionDefectList.insertRow(iRow);
    
    objRow.style.backgroundColor = TABLE_FOOTER_COLOR;
    objRow.style.color = TABLE_FOOTER_FORECOLOR;
    
    for (i = 0, iCol = 0; i < 17; i++) {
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
//            case 4:
//            case 5:
//            case 6:
//            case 7:
//            case 8:
//            case 9:
            case 4:
                sHTML = "&nbsp;";
                if (getInteger(arrFT[i - 1]) > 0 && getInteger(MaterialInspectionDefectList_ShowTotal.substr(i - 1, 1)) > 0) {
                    sHTML += "<input type='text' name='txtTMaterialInspectionDefectList_ColDescr_" + (i - 1) + "' id='txtTMaterialInspectionDefectList_ColDescr_" + (i - 1) + "' readonly "
                        + " value='' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: right; width:98%;' />";
                }
                break;

            case 5:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 6:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 7:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 8:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 9:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 10:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 11:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 12:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 13:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 14:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

            case 15:
                //objCell.colSpan = "2";
                sHTML = "&nbsp;";
                break;

//            case 16:
//                objCell.colSpan = "2";
//                sHTML = "&nbsp;";
//                break;

//            case 23:
//                objCell.colSpan = "2";
//                sHTML = "&nbsp;";
//                break;

            case 16:          // Result
                objCell.colSpan = "2";
                sHTML = "&nbsp;<input type='text' name='txtTInspectionReportEntry_FabricInspection_Result' id='txtTInspectionReportEntry_FabricInspection_Result' readonly "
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
function jsCalcTotalCountForFabInspDefectList(jIdx, jCol, iColType, txt) {               //iColType=0~Dynamic Column|1~Point/ROLL
    
    if (txt != undefined)
        if (checkNumeric(txt,0) == false)
            return;

    var sFieldName, iVal = 0;
    sFieldName = "InspectionReportEntry_FabricInspection_" + ((iColType < 1) ? "ColDescr_" + jCol + "" : "Result");

    // ---------- Check Numeric --------------------------------------------------
    iVal = getNumeric(GetValueByID('txt' + sFieldName + '_' + jIdx));
    SetValueByID('txt' + sFieldName + '_' + jIdx, '', iVal);
    // ---------------------------------------------------------------------------

    // ---------- Compute Total --------------------------------------------------
    if (iColType < 1 && getInteger(MaterialInspectionDefectList_ShowTotal.substr(jCol, 1)) < 1) return;
    iVal = CalcArrayTotalByID('txt' + sFieldName, MaterialInspectionDefectList_Records);
    SetValueByID('txtT' + sFieldName, '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------
}

function jsCalcTotalCountForFabInspDefectListAll() {
    var jCol, iVal = 0;
    // ---------- Compute Total --------------------------------------------------
    for (jCol = 0; jCol <= 10; jCol++) {
        if (getInteger(MaterialInspectionDefectList_ShowTotal.substr(jCol, 1)) > 0) {
            iVal = CalcArrayTotalByID('txtMaterialInspectionDefectList_ColDescr_' + jCol, MaterialInspectionDefectList_Records);
            SetValueByID('txtTMaterialInspectionDefectList_ColDescr_' + jCol, '', ((iVal == 0) ? '' : iVal));
        }
    }

    iVal = CalcArrayTotalByID('txtInspectionReportEntry_FabricInspection_Result', MaterialInspectionDefectList_Records);
    SetValueByID('txtTInspectionReportEntry_FabricInspection_Result', '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------
}
// ================================================================================================

// ============= Add ==============================================================================
function jsFabricInspectionDefectListAdd(iCallFrom) {
    var sVal;
    sVal = "|||||||||"
    // --- Insert Row ----------------------
    MaterialInspectionDefectList_addItem('', '', 0, '', '', '', '', '', '', '', '', '', '', '', 1, sVal);
    // --- Focus on New Row ----------------
    if (iCallFrom < 2) {
        SetAttributeByID('txtMaterialInspectionDefectList_ColDescr_0_' + (getInteger(MaterialInspectionDefectList_Records) - 1), '', 'focus', '');
    }
}
// ================================================================================================

// ============= Save =============================================================================
function MaterialInspectionDefectList_Save() {
    var i, k, sSaveStr = '', sSep = "!~|";

    for (i = MaterialInspectionDefectList_Heading_Rows; i < MaterialInspectionDefectList_Records; i++) {
//        if (GetValueByID('chkMaterialInspectionDefectList_Include_' + i, 'chk') && IsBlank(GetValueByID('txtMaterialInspectionDefectList_ColDescr_0_' + i))) {
//            MaterialInspectionDefectList_SetIndex(i);
//            SetAttributeByID('txtMaterialInspectionDefectList_ColDescr_0_' + i, '', 'focus', '');
//            alert(sCap_51_282);
//            return false;
//        }

        sSaveStr += ((sSaveStr != '') ? '|~!' : '')
            + GetValueByID('hdMaterialInspectionDefectList_RowID_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Colour_' + i)
            + sSep + getNumeric(GetValueByID('txtInspectionReportEntry_FabricInspection_Weight_' + i))
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_DyePatches_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Streaks_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_NeedleHoles_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_KnittingHoles_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_ShutOffTear_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_SinkerLine_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_DeadCotton_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_FabricTwistMarks_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Contaminations_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Others_' + i)
            + sSep + GetValueByID('txtInspectionReportEntry_FabricInspection_Result_' + i)
            + sSep + GetValueByID('chkMaterialInspectionDefectList_Include_' + i, 'nchk');
        for (k = 0; k < 10; k++) {
            sSaveStr += sSep + GetValueByID('txtMaterialInspectionDefectList_ColDescr_' + k + '_' + i);
        }
    }

    SetValueByID('hdMatInsp_FabricInspectionDefectList_Save', '', sSaveStr);
    return true;
}
// ================================================================================================
