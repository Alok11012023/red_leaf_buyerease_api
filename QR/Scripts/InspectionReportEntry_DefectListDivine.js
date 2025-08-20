// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntry_DefectList = null;
var InspectionReportEntry_DefectList_Cols = 0;
var InspectionReportEntry_DefectList_Heading_Rows = 0;
var InspectionReportEntry_DefectList_Records = 0;

var InspectionReportEntry_DefectList_ListIndex = -1;
var InspectionReportEntry_DefectList_Mode = 0;
//var InspectionReportEntry_DefectList_Status = 0;


function InspectionReportEntry_DefectList_setVars(iMode, iScreenType) {
    var sHelpAnchor;
   
    tblInspectionReportEntry_DefectList = GetObjectByID('InspectionReportEntry_DefectList_Table');
    InspectionReportEntry_DefectList_Mode = iMode;
    //InspectionReportEntry_DefectList_Status = iStatus;
    InspectionReportEntry_DefectList_Cols = 7;

    // ------- Put Heading ---------------------------------------------
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntry_DefectList_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntry_DefectList_ListIndex) return;
    InspectionReportEntry_DefectList_ListIndex = iNewIndex;
   // jsTableSelectRow(tblInspectionReportEntry_DefectList, iNewIndex, InspectionReportEntry_DefectList_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntry_DefectList_putHeading(sHeading) {
    if (tblInspectionReportEntry_DefectList == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblInspectionReportEntry_DefectList.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntry_DefectList.insertRow(InspectionReportEntry_DefectList_Records);
        InspectionReportEntry_DefectList_Records++;
    }
    InspectionReportEntry_DefectList_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 3) ? "30%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
//Add Row in the Defect List Table 
function InspectionReportEntry_DefectList_addItem(sRowID, sDefectListName, sShell, sLining, Other, sRemark, sSubQRDefectListHdrID, iSelected) {
    if (tblInspectionReportEntry_DefectList == null) return;
    
    var i, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = InspectionReportEntry_DefectList_Records;
    objRow = tblInspectionReportEntry_DefectList.insertRow(iRow);
    InspectionReportEntry_DefectList_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < InspectionReportEntry_DefectList_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2' backcolor='transparent'>" + (iRow - InspectionReportEntry_DefectList_Heading_Rows + 1) + ".&nbsp;</span>"
		            + "<input type='hidden' id='hdInspectionReportEntry_DefectList_Name_" + iRow + "' name='hdInspectionReportEntry_DefectList_Name_" + iRow + "' value='" + sDefectListName + "' />"
                    //+ "<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' name='hdInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' value='" + sRemark + "' />"
		            + "<input type='hidden' id='hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_" + iRow + "' name='hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_" + iRow + "' value='" + sSubQRDefectListHdrID + "' />"
//            		+ "<input type='hidden' id='hdInspectionReportEntry_DefectList_ID_" + iRow + "' name='hdInspectionReportEntry_DefectList_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkInspectionReportEntry_DefectList_Include_" + iRow + "' name='chkInspectionReportEntry_DefectList_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (InspectionReportEntry_DefectList_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Defects
                sHTML = "<a class='questions' href=javascript:jsCallMasterForm('SUBT','" + sSubQRDefectListHdrID + "','') >" + sDefectListName + "</a>";
                break;

            case 3:             // Shell                
                sHTML = jsBuildComboString("cboShell_" + iRow, "Not Applicable~0|Acceptable~1|Not Acceptable~2", sShell, 2, '60%', true, "onchange=SetComboBoxByID('cbo_" + iRow + ",true)");
                sAlign = "center";
                break;

            case 4:             // Lining
                sHTML = jsBuildComboString("cboLining_" + iRow, "Not Applicable~0|Acceptable~1|Not Acceptable~2", sLining, 2, '60%', true, "onchange=SetComboBoxByID('cbo_" + iRow + ",true)");
                sAlign = "center";
                break;

            case 5:             // Other
                sHTML = jsBuildComboString("cboOther_" + iRow, "Not Applicable~0|Acceptable~1|Not Acceptable~2", Other, 2, '60%', true, "onchange=SetComboBoxByID('cbo_" + iRow + ",true)");
                sAlign = "center";
                break;

            case 6:             // Remark
                sHTML = "<input type='text' name='txtInspectionReportEntry_DefectList_Remark_" + iRow + "' id='txtInspectionReportEntry_DefectList_Remark_" + iRow + "' "
                    + " value='" + sRemark + "' " + (InspectionReportEntry_DefectList_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:100%;text-align:left;background-Color: transparent;' />";
                sAlign = "left";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i >= 2) ? "20%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i <= 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
       // jsTableSetCellBorder(objCell, 1, 1, 1, 1);
        if (i <2) {
            jsTableSetCellBorder(objCell, 1, 0, 0,1);
        }
        else if (i == 2) {
            jsTableSetCellBorder(objCell, 0, 0, 0,1);
        }
        else {
            jsTableSetCellBorder(objCell, 1, 1, 0,1);
        }
        


    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntry_DefectList_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   
    InspectionReportEntry_DefectList_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function InspectionReportEntry_DefectList_OpenHelp() {
    var sSearchOn = 'recEnable = 1';
    jsOpenHelp("1030", "hdInspectionReportEntry_DefectList_AddRowDs", "hdInspectionReportEntry_DefectList_AddRowID", "btnInspectionReportEntry_DefectList_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function InspectionReportEntry_DefectList_HelpSelected() {
    var i, arr, sReturnIDs, sDefectListName;

    sDefectListName = GetValueByID('hdInspectionReportEntry_DefectList_AddRowDs');
    sReturnIDs = GetValueByID('hdInspectionReportEntry_DefectList_AddRowID');
    SetValueByID('hdInspectionReportEntry_DefectList_AddRowID', '', '');
     SetValueByID('hdInspectionReportEntry_DefectList_AddRowDs', '', '');

    if (IsBlank(sReturnIDs)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionReportEntry_DefectList_Heading_Rows; i < InspectionReportEntry_DefectList_Records; i++) {
        if (allTrim(GetValueByID('hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_' + i, "")) == allTrim(sReturnIDs)) {
            InspectionReportEntry_DefectList_SetIndex(i);
            SetValueByID('chkInspectionReportEntry_DefectList_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    InspectionReportEntry_DefectList_addItem('New' + InspectionReportEntry_DefectList_Records, sDefectListName,0,0,0, '', sReturnIDs, 1);
   // InspectionReportEntry_DefectList_addItem(sRowID, sDefectListName, sShell, sLining, Other, sRemark, sSubQRDefectListHdrID, iSelected)
    // -------------------------------------------------------------------
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
//Get the value from Defect List Table

function InspectionReportEntry_DefectList_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl', '', '');

    for (i = InspectionReportEntry_DefectList_Heading_Rows; i < InspectionReportEntry_DefectList_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdInspectionReportEntry_DefectList_ID_' + i)
            + '|' + GetValueByID('hdInspectionReportEntry_DefectList_Name_' + i)
            + '|' + GetValueByID('cboShell_' + i)
            + '|' + GetValueByID('cboLining_' + i)
            + '|' + GetValueByID('cboOther_' + i)            
            + '|' + GetValueByID('txtInspectionReportEntry_DefectList_Remark_' + i)
            + '|' + GetValueByID('hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_' + i)
            + '|' + (GetValueByID('chkInspectionReportEntry_DefectList_Include_' + i, 'nchk'));
    }
    SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl', '', sSaveStr);
   // alert(sSaveStr);
    SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl1', '', '');
    sSaveStr = GetValueByID('txtContent_Shell')
            + '|' + GetValueByID('txtContent_Lining')
            + '|' + GetValueByID('txtContent_Other')
            + '|' + GetValueByID('txtContent_Remarks')
            + '|' + GetValueByID('txtCountConstruction_Shell')
            + '|' + GetValueByID('txtCountConstruction_Lining')
            + '|' + GetValueByID('txtCountConstruction_Other')
            + '|' + GetValueByID('txtCountConstruction_Remarks')
            + '|' + GetValueByID('txtGSM_Shell')
            + '|' + GetValueByID('txtGSM_Lining')
            + '|' + GetValueByID('txtGSM_Other')
            + '|' + GetValueByID('txtCountGSM_Remarks')
            + '|' + GetValueByID('txtFabricWidth_Shell')
            + '|' + GetValueByID('txtFabricWidth_Lining')
            + '|' + GetValueByID('txtFabricWidth_Other')
            + '|' + GetValueByID('txtCountFabricWidth_Remarks')
            + '|' + GetValueByID('txtNoOfLots_Shell')
            + '|' + GetValueByID('txtNoOfLots_Lining')
            + '|' + GetValueByID('txtNoOfLots_Other')
            + '|' + GetValueByID('txtNoOfLots_Remarks')
            + '|' + GetValueByID('txtRequiredQuantity_Shell')
            + '|' + GetValueByID('txtRequiredQuantity_Lining')
            + '|' + GetValueByID('txtRequiredQuantity_Other')
            + '|' + GetValueByID('txtRequiredQuantity_Remarks')
            + '|' + GetValueByID('txtInHouseQuantity_Shell')
            + '|' + GetValueByID('txtInHouseQuantity_Lining')
            + '|' + GetValueByID('txtInHouseQuantity_Other')
            + '|' + GetValueByID('txtInHouseQuantity_Remarks')
            + '|' + GetValueByID('txtColor_Print_Shell')
            + '|' + GetValueByID('txtColor_Print_Lining')
            + '|' + GetValueByID('txtColor_Print_Other')
            + '|' + GetValueByID('txtColor_Print_Remarks')
            + '|' + GetValueByID('drpGptReport_Shell')
            + '|' + GetValueByID('drpGptReport_Lining')
            + '|' + GetValueByID('drpGptReport_Other')
            + '|' + GetValueByID('txtGptReport_Remarks')
            + '|' + GetValueByID('drpFptReport_Shell')
            + '|' + GetValueByID('drpFptReport_Lining')
            + '|' + GetValueByID('drpFptReport_Other')
            + '|' + GetValueByID('txtFptReport_Remarks');
    //alert(sSaveStr);
     SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl1', '', sSaveStr); 
    return true;
}

//Set the value into the Defect List Table

function InspectionReportEntry_SetDefectList(txtContent_Shell, txtContent_Lining,  txtContent_Other, txtContent_Remarks, txtCountConstruction_Shell, txtCountConstruction_Lining, txtCountConstruction_Other, txtCountConstruction_Remarks, txtGSM_Shell, txtGSM_Lining, txtGSM_Other, txtCountGSM_Remarks, txtFabricWidth_Shell, txtFabricWidth_Lining, txtFabricWidth_Other, txtCountFabricWidth_Remarks, txtNoOfLots_Shell, txtNoOfLots_Lining, txtNoOfLots_Other, txtNoOfLots_Remarks, txtRequiredQuantity_Shell, txtRequiredQuantity_Lining, txtRequiredQuantity_Other, txtRequiredQuantity_Remarks, txtInHouseQuantity_Shell, txtInHouseQuantity_Lining, txtInHouseQuantity_Other, txtInHouseQuantity_Remarks, txtColor_Print_Shell, txtColor_Print_Lining, txtColor_Print_Other, txtColor_Print_Remarks, drpGptReport_Shell, drpGptReport_Lining, drpGptReport_Other, txtGptReport_Remarks, drpFptReport_Shell, drpFptReport_Lining, drpFptReport_Other, txtFptReport_Remarks) {

    SetValueByID('txtContent_Shell', '', txtContent_Shell);
    SetValueByID('txtContent_Lining', '', txtContent_Lining);
    SetValueByID('txtContent_Other', '', txtContent_Other);
    SetValueByID('txtContent_Remarks', '', txtContent_Remarks);

    SetValueByID('txtCountConstruction_Shell', '', txtCountConstruction_Shell);
    SetValueByID('txtCountConstruction_Lining', '', txtCountConstruction_Lining);
    SetValueByID('txtCountConstruction_Other', '', txtCountConstruction_Other);
    SetValueByID('txtCountConstruction_Remarks', '', txtCountConstruction_Remarks);

    SetValueByID('txtGSM_Shell', '', txtGSM_Shell);
    SetValueByID('txtGSM_Lining', '', txtGSM_Lining);
    SetValueByID('txtGSM_Other', '', txtGSM_Other);
    SetValueByID('txtCountGSM_Remarks', '', txtCountGSM_Remarks);

    SetValueByID('txtFabricWidth_Shell', '', txtFabricWidth_Shell);
    SetValueByID('txtFabricWidth_Lining', '', txtFabricWidth_Lining);
    SetValueByID('txtFabricWidth_Other', '', txtFabricWidth_Other);
    SetValueByID('txtCountFabricWidth_Remarks', '', txtCountFabricWidth_Remarks);

    SetValueByID('txtNoOfLots_Shell', '', txtNoOfLots_Shell);
    SetValueByID('txtNoOfLots_Lining', '', txtNoOfLots_Lining);
    SetValueByID('txtNoOfLots_Other', '', txtNoOfLots_Other);
    SetValueByID('txtNoOfLots_Remarks', '', txtNoOfLots_Remarks);

    SetValueByID('txtRequiredQuantity_Shell', '', txtRequiredQuantity_Shell);
    SetValueByID('txtRequiredQuantity_Lining', '', txtRequiredQuantity_Lining);
    SetValueByID('txtRequiredQuantity_Other', '', txtRequiredQuantity_Other);
    SetValueByID('txtRequiredQuantity_Remarks', '', txtRequiredQuantity_Remarks);

    SetValueByID('txtInHouseQuantity_Shell', '', txtInHouseQuantity_Shell);
    SetValueByID('txtInHouseQuantity_Lining', '', txtInHouseQuantity_Lining);
    SetValueByID('txtInHouseQuantity_Other', '', txtInHouseQuantity_Other);
    SetValueByID('txtInHouseQuantity_Remarks', '', txtInHouseQuantity_Remarks);

    SetValueByID('txtColor_Print_Shell', '', txtColor_Print_Shell);
    SetValueByID('txtColor_Print_Lining', '', txtColor_Print_Lining);
    SetValueByID('txtColor_Print_Other', '', txtColor_Print_Other);
    SetValueByID('txtColor_Print_Remarks', '', txtColor_Print_Remarks);

    SetValueByID('drpGptReport_Shell', '', drpGptReport_Shell);
    SetValueByID('drpGptReport_Lining', '', drpGptReport_Lining);
    SetValueByID('drpGptReport_Other', '', drpGptReport_Other);
    SetValueByID('txtGptReport_Remarks', '', txtGptReport_Remarks);

    SetValueByID('drpFptReport_Shell', '', drpFptReport_Shell);
    SetValueByID('drpFptReport_Lining', '', drpFptReport_Lining);
    SetValueByID('drpFptReport_Other', '', drpFptReport_Other);
    SetValueByID('txtFptReport_Remarks', '', txtFptReport_Remarks);
    
    return true;
}

// --------------------------------------------------------------------------------------

// --- Build SubTeam String -------------------------------------------------------------
function InspectionReportEntry_DefectList_SelectedSubTeamString() {
    var i, sSubTeamString = '';

    for (i = InspectionReportEntry_DefectList_Heading_Rows; i < InspectionReportEntry_DefectList_Records; i++) {
        if (GetValueByID('chkInspectionReportEntry_DefectList_Include_' + i, 'chk')) {
            sSubTeamString += "|" + allTrim(GetValueByID('hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_' + i)) + "|";
            //            sSubTeamString += ((sSubTeamString == '') ? "" : ",")
            //                + "'" + allTrim(GetValueByID('hdInspectionReportEntry_DefectList_SubQRDefectListHdrID_' + i)) + "'";
        }
    }

    return sSubTeamString;
}

//Find the Value from Final Result DropDownlist
function getFinalResult() {
    var e = document.getElementById("cboFinalResult");
    
    SetValueByID('txtcboFinalResult', '', e.value);
    var x = GetValueByID('txtcboFinalResult', 'txt');
//    alert('run');
//    alert(x);
}

//Set the value into the Final Result Dropdownlist
function setFinalResult(FinalResult) {
    var e = document.getElementById("cboFinalResult");
   // alert(e.value);
    document.getElementById("cboFinalResult").selectedIndex = parseInt(FinalResult);
    var e1 = document.getElementById("txtcboFinalResult");
    e1.value = FinalResult;
    
}


//Validation Script for Audit Details and Defect Details 

function btnSubmit_onclick1() {
   // alert('call');
    var x1 = document.getElementById("InspectionReportEntry_DefectList_Table").rows.length; ;
    //alert(x1);
    if (x1 <= 0) {
        alert('Please Add Defects for Processing !!');
        return false;
    }

    var x3 = document.getElementById("cboFinalResult");
    var x4 = x3.value;
    if (x4 <= 0) {
        alert('Please Select Final Result for Processing !!');
        x3.focus();
        return false;
    }

    var i = 0;
    for (i = 0; i < x1; i++) {
        var c1 = document.getElementById("cboShell_" + i);
        var t1 = document.getElementById("txtInspectionReportEntry_DefectList_Remark_" + i);
        var c2 = c1.value;
        if (((c2 == 2)) && t1.value.length <= 0) {
            alert('Please Fill The Remarks !!');
            t1.focus();
            return false;
       }
    }

    var y1 = document.getElementById("txtContent_Shell");
    var y2 = y1.value.length;
    if (y2 <= 0) {
        alert('Please Fill Content !!');
        y1.focus();
        return false;
    }

    var y3 = document.getElementById("txtCountConstruction_Shell");
    var y4 = y3.value.length;
    if (y4 <= 0) {
        alert('Please Fill Count Construction !!');
        y3.focus();
        return false;
    }

    var y5 = document.getElementById("txtGSM_Shell");
    var y6 = y5.value.length;
    if (y6 <= 0) {
        alert('Please Fill GSM Shell !!');
        y5.focus();
        return false;
    }

    var y7 = document.getElementById("txtFabricWidth_Shell");
    var y8 = y7.value.length;
    if (y8 <= 0) {
        alert('Please Fill Fabric Width !!');
        y7.focus();
        return false;
    }

    var y9 = document.getElementById("txtNoOfLots_Shell");
    var y10 = y9.value.length;
    if (y10 <= 0) {
        alert('Please Fill No. Of Lots !!');
        y9.focus();
        return false;
    }

    var y11 = document.getElementById("txtRequiredQuantity_Shell");
    var y12 = y11.value.length;
    if (y12 <= 0) {
        alert('Please Fill Required Quantity !!');
        y11.focus();
        return false;
    }

    var y13 = document.getElementById("txtInHouseQuantity_Shell");
    var y14 = y13.value.length;
    if (y14 <= 0) {
        alert('Please Fill InHouse Quantity !!');
        y13.focus();
        return false;
    }

    var y15 = document.getElementById("txtColor_Print_Shell");
    var y16 = y15.value.length;
    if (y16 <= 0) {
        alert('Please Fill Colour Print Description !!');
        y15.focus();
        return false;
    }

    var y17 = document.getElementById("drpGptReport_Shell");
    var y30 = document.getElementById("txtGptReport_Remarks");
    var y18 = y17.value;
    var y31 = y30.value.length;
    if (y18 == 1 && y31<=0) {
        alert('Please Fill Remarks For GTP Report !!');
        y30.focus();
        return false;
    }

    var y19 = document.getElementById("drpFptReport_Shell");
    var y32 = document.getElementById("txtFptReport_Remarks");
    var y20 = y19.value;
    var y33 = y32.value.length;
    if (y20 == 1 && y33<=0) {
        alert('Please Fill Remarks For FTP Report !!');
        y32.focus();
        return false;
    }
    return true;
}
// --------------------------------------------------------------------------------------

// ================================================================================================