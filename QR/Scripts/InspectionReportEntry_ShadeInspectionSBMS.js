// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntry_ShadeInspection = null;
var InspectionReportEntry_ShadeInspection_Cols = 0;
var InspectionReportEntry_ShadeInspection_Heading_Rows = 0;
var InspectionReportEntry_ShadeInspection_Records = 0;

var InspectionReportEntry_ShadeInspection_ListIndex = -1;
var InspectionReportEntry_ShadeInspection_Mode = 0;
var InspectionReportEntry_ShadeInspection_Status = 0;


function InspectionReportEntry_ShadeInspection_setVars(iMode, iScreenType) {
    var sHelpAnchor;

    tblInspectionReportEntry_ShadeInspection = GetObjectByID('InspectionReportEntry_ShadeInspection_Table');
    InspectionReportEntry_ShadeInspection_Mode = iMode;
    //InspectionReportEntry_ShadeInspection_Status = iStatus;
    InspectionReportEntry_ShadeInspection_Cols = 4;

    // ------- Put Heading ---------------------------------------------
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntry_ShadeInspection_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntry_ShadeInspection_ListIndex) return;
    InspectionReportEntry_ShadeInspection_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntry_ShadeInspection, iNewIndex, InspectionReportEntry_ShadeInspection_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntry_ShadeInspection_putHeading(sHeading) {
    if (tblInspectionReportEntry_ShadeInspection == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblInspectionReportEntry_ShadeInspection.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntry_ShadeInspection.insertRow(InspectionReportEntry_ShadeInspection_Records);
        InspectionReportEntry_ShadeInspection_Records++;
    }
    InspectionReportEntry_ShadeInspection_Heading_Rows++;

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

function InspectionReportEntry_ShadeInspection_addItem(sRowID, sShadeInspectionName, sRemark, sSubQRShadeInspectionHdrID, iSelected) {
    if (tblInspectionReportEntry_ShadeInspection == null) return;

    var i, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = InspectionReportEntry_ShadeInspection_Records;
    objRow = tblInspectionReportEntry_ShadeInspection.insertRow(iRow);
    InspectionReportEntry_ShadeInspection_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < InspectionReportEntry_ShadeInspection_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntry_ShadeInspection_Heading_Rows + 1) + ".&nbsp;</span>"
		            + "<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_Name_" + iRow + "' name='hdInspectionReportEntry_ShadeInspection_Name_" + iRow + "' value='" + sShadeInspectionName + "' />"
                    //+ "<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' name='hdInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' value='" + sRemark + "' />"
		            + "<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_" + iRow + "' name='hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_" + iRow + "' value='" + sSubQRShadeInspectionHdrID + "' />"
            		+ "<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_ID_" + iRow + "' name='hdInspectionReportEntry_ShadeInspection_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkInspectionReportEntry_ShadeInspection_Include_" + iRow + "' name='chkInspectionReportEntry_ShadeInspection_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (InspectionReportEntry_ShadeInspection_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Shade Inspection
                sHTML = "<a class='questions' href=javascript:jsCallMasterForm('SUBT','" + sSubQRShadeInspectionHdrID + "','') >" + sShadeInspectionName + "</a>";
                break;

            case 3:             // Remark
                sHTML = "<input type='text' name='txtInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' id='txtInspectionReportEntry_ShadeInspection_Remark_" + iRow + "' "
                    + " value='" + sRemark + "' " + (InspectionReportEntry_ShadeInspection_Mode > 0 ? "" : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:98%;text-align:left;background-Color: transparent;' />";
                sAlign = "left";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i >= 2) ? "49%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i > 1) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        if (i == 3) {
            jsTableSetCellBorder(objCell, 1, 0, 1, 0);
        }
        else {
            jsTableSetCellBorder(objCell, 0, 0, 1, 0);
        }
        


    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntry_ShadeInspection_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   
    InspectionReportEntry_ShadeInspection_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function InspectionReportEntry_ShadeInspection_OpenHelp() {
    var sSearchOn = 'recEnable = 1';
    jsOpenHelp("1019", "hdInspectionReportEntry_ShadeInspection_AddRowDs", "hdInspectionReportEntry_ShadeInspection_AddRowID", "btnInspectionReportEntry_ShadeInspection_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function InspectionReportEntry_ShadeInspection_HelpSelected() {
    var i, arr, sReturnIDs, sShadeInspectionName;

    sShadeInspectionName = GetValueByID('hdInspectionReportEntry_ShadeInspection_AddRowDs');
    sReturnIDs = GetValueByID('hdInspectionReportEntry_ShadeInspection_AddRowID');
    SetValueByID('hdInspectionReportEntry_ShadeInspection_AddRowID', '', ''); SetValueByID('hdInspectionReportEntry_ShadeInspection_AddRowDs', '', '');

    if (IsBlank(sReturnIDs)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionReportEntry_ShadeInspection_Heading_Rows; i < InspectionReportEntry_ShadeInspection_Records; i++) {
        if (allTrim(GetValueByID('hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_' + i, "")) == allTrim(sReturnIDs)) {
            InspectionReportEntry_ShadeInspection_SetIndex(i);
            SetValueByID('chkInspectionReportEntry_ShadeInspection_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    InspectionReportEntry_ShadeInspection_addItem('New' + InspectionReportEntry_ShadeInspection_Records, sShadeInspectionName, '', sReturnIDs, 1);
    // -------------------------------------------------------------------
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function InspectionReportEntry_ShadeInspection_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl', '', '');

    for (i = InspectionReportEntry_ShadeInspection_Heading_Rows; i < InspectionReportEntry_ShadeInspection_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdInspectionReportEntry_ShadeInspection_ID_' + i)
            + '|' + GetValueByID('hdInspectionReportEntry_ShadeInspection_Name_' + i)
            + '|' + GetValueByID('txtInspectionReportEntry_ShadeInspection_Remark_' + i)
            + '|' + GetValueByID('hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_' + i)
            + '|' + (GetValueByID('chkInspectionReportEntry_ShadeInspection_Include_' + i, 'nchk'));
    }
    SetValueByID('hdInspectionReportEntry_ShadeInspection_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Build SubTeam String -------------------------------------------------------------
function InspectionReportEntry_ShadeInspection_SelectedSubTeamString() {
    var i, sSubTeamString = '';

    for (i = InspectionReportEntry_ShadeInspection_Heading_Rows; i < InspectionReportEntry_ShadeInspection_Records; i++) {
        if (GetValueByID('chkInspectionReportEntry_ShadeInspection_Include_' + i, 'chk')) {
            sSubTeamString += "|" + allTrim(GetValueByID('hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_' + i)) + "|";
            //            sSubTeamString += ((sSubTeamString == '') ? "" : ",")
            //                + "'" + allTrim(GetValueByID('hdInspectionReportEntry_ShadeInspection_SubQRShadeInspectionHdrID_' + i)) + "'";
        }
    }

    return sSubTeamString;
}
// --------------------------------------------------------------------------------------

// ================================================================================================