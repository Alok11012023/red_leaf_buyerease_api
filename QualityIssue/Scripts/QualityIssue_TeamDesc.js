// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityIssue_TeamDesc = null;
var QualityIssue_TeamDesc_Cols = 0;
var QualityIssue_TeamDesc_Heading_Rows = 0;
var QualityIssue_TeamDesc_Records = 0;

var QualityIssue_TeamDesc_ListIndex = -1;
var QualityIssue_TeamDesc_Mode = 0;
var QualityIssue_TeamDesc_Status = 0;


function QualityIssue_TeamDesc_setVars(iMode, iScreenType, iStatus) {
    var sHelpAnchor;

    tblQualityIssue_TeamDesc = GetObjectByID('QualityIssue_TeamDesc_Table');
    QualityIssue_TeamDesc_Mode = iMode;
    QualityIssue_TeamDesc_Status = iStatus;
    QualityIssue_TeamDesc_Cols = 3;

    // ------- Put Heading ---------------------------------------------
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityIssue_TeamDesc_SetIndex(iNewIndex) {
    if (iNewIndex == QualityIssue_TeamDesc_ListIndex) return;
    QualityIssue_TeamDesc_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityIssue_TeamDesc, iNewIndex, QualityIssue_TeamDesc_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityIssue_TeamDesc_putHeading(sHeading) {
    if (tblQualityIssue_TeamDesc == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblQualityIssue_TeamDesc.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityIssue_TeamDesc.insertRow(QualityIssue_TeamDesc_Records);
        QualityIssue_TeamDesc_Records++;
    }
    QualityIssue_TeamDesc_Heading_Rows++;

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

function QualityIssue_TeamDesc_addItem(sRowID, sTeamName, sSubTeamHdrID, iSelected) {
    if (tblQualityIssue_TeamDesc == null) return;

    var i, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = QualityIssue_TeamDesc_Records;
    objRow = tblQualityIssue_TeamDesc.insertRow(iRow);
    QualityIssue_TeamDesc_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < QualityIssue_TeamDesc_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - QualityIssue_TeamDesc_Heading_Rows + 1) + ".&nbsp;</span>"
		            + "<input type='hidden' id='hdQualityIssue_TeamDesc_TeamName_" + iRow + "' name='hdQualityIssue_TeamDesc_TeamName_" + iRow + "' value='" + sTeamName + "' />"
		            + "<input type='hidden' id='hdQualityIssue_TeamDesc_SubTeamHdrID_" + iRow + "' name='hdQualityIssue_TeamDesc_SubTeamHdrID_" + iRow + "' value='" + sSubTeamHdrID + "' />"
            		+ "<input type='hidden' id='hdQualityIssue_TeamDesc_ID_" + iRow + "' name='hdQualityIssue_TeamDesc_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkQualityIssue_TeamDesc_Include_" + iRow + "' name='chkQualityIssue_TeamDesc_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (QualityIssue_TeamDesc_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Team 
                sHTML = "<a class='questions' href=javascript:jsCallMasterForm('SUBT','" + sSubTeamHdrID + "','') >" + sTeamName + "</a>";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "98%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i > 1) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "QualityIssue_TeamDesc_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   
    QualityIssue_TeamDesc_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function QualityIssue_TeamDesc_OpenHelp() {
    var sSearchOn = 'recEnable = 1';
    jsOpenHelp("245", "hdQualityIssue_TeamDesc_AddRowDs", "hdQualityIssue_TeamDesc_AddRowID", "btnQualityIssue_TeamDesc_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function QualityIssue_TeamDesc_HelpSelected() {
    var i, arr, sReturnIDs, sTeamName, sTeamType;

    sTeamName = GetValueByID('hdQualityIssue_TeamDesc_AddRowDs');
    sReturnIDs = GetValueByID('hdQualityIssue_TeamDesc_AddRowID');
    SetValueByID('hdQualityIssue_TeamDesc_AddRowID', '', ''); SetValueByID('hdQualityIssue_TeamDesc_AddRowDs', '', '');
    
    if (IsBlank(sReturnIDs)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = QualityIssue_TeamDesc_Heading_Rows; i < QualityIssue_TeamDesc_Records; i++) {
        if (allTrim(GetValueByID('hdQualityIssue_TeamDesc_SubTeamHdrID_' + i, "")) == allTrim(sReturnIDs)) {
            QualityIssue_TeamDesc_SetIndex(i);
            SetValueByID('chkQualityIssue_TeamDesc_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    QualityIssue_TeamDesc_addItem('New' + QualityIssue_TeamDesc_Records, sTeamName, sReturnIDs, 1);
    // -------------------------------------------------------------------
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function QualityIssue_TeamDesc_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdQualityIssue_TeamDesc_SaveDtl', '', '');

    for (i = QualityIssue_TeamDesc_Heading_Rows; i < QualityIssue_TeamDesc_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdQualityIssue_TeamDesc_ID_' + i)
            + '|' + GetValueByID('hdQualityIssue_TeamDesc_TeamName_' + i)
            + '|' + GetValueByID('hdQualityIssue_TeamDesc_SubTeamHdrID_' + i)
            + '|' + (GetValueByID('chkQualityIssue_TeamDesc_Include_' + i, 'nchk'));
    }
    SetValueByID('hdQualityIssue_TeamDesc_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Build SubTeam String -------------------------------------------------------------
function QualityIssue_TeamDesc_SelectedSubTeamString() {
    var i, sSubTeamString = '';

    for (i = QualityIssue_TeamDesc_Heading_Rows; i < QualityIssue_TeamDesc_Records; i++) {
        if (GetValueByID('chkQualityIssue_TeamDesc_Include_' + i, 'chk')) {
            sSubTeamString += "|" + allTrim(GetValueByID('hdQualityIssue_TeamDesc_SubTeamHdrID_' + i)) + "|";
            //            sSubTeamString += ((sSubTeamString == '') ? "" : ",")
            //                + "'" + allTrim(GetValueByID('hdQualityIssue_TeamDesc_SubTeamHdrID_' + i)) + "'";
        }
    }

    return sSubTeamString;
}
// --------------------------------------------------------------------------------------

// ================================================================================================