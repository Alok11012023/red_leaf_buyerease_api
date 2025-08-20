// ============= Constants ========================================================================
//------ Constants ------//
var tblSubTeam = null;
var SubTeam_Cols = 4;
var SubTeam_Mode = 0;
var SubTeam_Records = 0;
var SubTeam_Heading_Rows = 0;
var SubTeam_ListIndex = -1;

function SubTeam_setVars(iMode, iScreenType) {
    SubTeam_Mode = iMode;
}

function SubTeam_InitVars(sTeamType) {
    tblSubTeam = GetObjectByID('SubTeam_Table_' + sTeamType);
    SubTeam_Records = getNumeric(GetValueByID('hdSubTeam_Records' + sTeamType));
    SubTeam_ListIndex = getNumeric(GetValueByID('hdSubTeam_ListIndex' + sTeamType));
    SubTeam_Heading_Rows = 0;
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function SubTeam_SetIndex(sTeamType, iNewIndex) {
    SubTeam_InitVars(sTeamType);
    if (iNewIndex >= SubTeam_Records) return;
    if (iNewIndex == SubTeam_ListIndex) return;
    SubTeam_ListIndex = iNewIndex;  SetValueByID('hdSubTeam_ListIndex' + sTeamType, '', SubTeam_ListIndex);
    jsTableSelectRow(tblSubTeam, iNewIndex, SubTeam_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SubTeam_addItem(sTeamType, sSubTeamName, sSubTeamID, sUserID, sRowID, iSelected) {
    SubTeam_InitVars(sTeamType);
    if (tblSubTeam == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, IsHead;

    iRow = SubTeam_Records;
    objRow = tblSubTeam.insertRow(iRow);
    SubTeam_Records++; SetValueByID('hdSubTeam_Records' + sTeamType, '', SubTeam_Records);

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    sRowID = SetDefault(sRowID, '');
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < SubTeam_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SubTeam_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdSubTeam_SubTeamName" + sTeamType + "_" + iRow + "' name='hdSubTeam_SubTeamName" + sTeamType + "_" + iRow + "' value='" + sSubTeamName + "' />"
                    + "<input type='hidden' id='hdSubTeam_SubTeamID" + sTeamType + "_" + iRow + "' name='hdSubTeam_SubTeamID" + sTeamType + "_" + iRow + "' value='" + sSubTeamID + "' />"
                    + "<input type='hidden' id='hdSubTeam_UserID" + sTeamType + "_" + iRow + "' name='hdSubTeam_UserID" + sTeamType + "_" + iRow + "' value='" + sUserID + "' />"
                    + "<input type='hidden' id='hdSubTeam_RowID" + sTeamType + "_" + iRow + "' name='hdSubTeam_RowID" + sTeamType + "_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:     // Include
                sHTML = "<input type='checkbox' id='chkSubTeam_Include" + sTeamType + "_" + iRow + "' name='chkSubTeam_Include" + sTeamType + "_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (SubTeam_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:     // Sub Team Name
                sHTML = "<a class='questext' " + (SubTeam_Mode > 0 ? " href=javascript:SetCheckBoxByID('chkSubTeam_Include" + sTeamType + "_" + iRow + "','','') " : " disabled ") + "  >" 
                        + sSubTeamName + "</a>&nbsp;";
                break;

            case 3:     // Open Sub Team Entry
                sHTML = "<img style='cursor: pointer' src='../../sysImages/edit.gif' onclick=javascript:jsCallMasterForm('SUBT','" + sSubTeamID + "','" + sTeamType + "') />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2) ? "97%" : "1%");
        sAlign = ((i == 2) ? "left" : "right");

        jsTableSetCellFormat(objCell, (IsHead ? "bold" : "lighter"), "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1 || i == 2) ? 0 : 1), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "SubTeam_SetIndex('" + sTeamType + "'," + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function SubTeam_Save(sTeamType) {
    SubTeam_InitVars(sTeamType);
    var i, str = '', strFldSep = "!~|";

    str = GetValueByID('hdSaveDtl');

    for (i = SubTeam_Heading_Rows; i < SubTeam_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + sTeamType
		    + strFldSep + GetValueByID("hdSubTeam_SubTeamID" + sTeamType + "_" + i)
		    + strFldSep + GetValueByID("hdSubTeam_SubTeamName" + sTeamType + "_" + i)
		    + strFldSep + GetValueByID("hdSubTeam_UserID" + sTeamType + "_" + i)
		    + strFldSep + GetValueByID("hdSubTeam_RowID" + sTeamType + "_" + i)
		    + strFldSep + GetValueByID("chkSubTeam_Include" + sTeamType + "_" + i, 'nchk');

    }
    SetValueByID('hdSaveDtl', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SubTeam_SelectTeam(sTeamType) {
    jsOpenHelp('28', 'hdSubTeam_AddRowDs' + sTeamType, 'hdSubTeam_AddRowID' + sTeamType, 'btnSubTeam_AddRow' + sTeamType, "Hdr.UserType='" + sTeamType + "'", -1, 6);
}
function SubTeam_TeamSelected(sTeamType) {
    var i, oTxt, sSubTeamID, sSubTeamName, sArr;
    SubTeam_InitVars(sTeamType);

    sSubTeamName = GetValueByID('hdSubTeam_AddRowDs' + sTeamType);
    sSubTeamID = GetValueByID('hdSubTeam_AddRowID' + sTeamType);
    if (IsBlank(sSubTeamID)) return;

    SetValueByID('hdSubTeam_AddRowID' + sTeamType, '', ''); SetValueByID('hdSubTeam_AddRowDs' + sTeamType, '', '');

    sArr = sSubTeamID.split('|');
    if(sArr.length < 3 || IsBlank(sArr[2])) return;

    // --- Check If Duplicate --------------
    for (i = SubTeam_Heading_Rows; i < SubTeam_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdSubTeam_SubTeamID' + sTeamType + '_' + i) == sArr[2]) {
            SubTeam_SetIndex(sTeamType, i);
            SetValueByID('chkSubTeam_Include' + sTeamType + '_' + i, 'chk', true);
            return;
        }        
    }

    // --- Insert Row ----------------------
    SubTeam_addItem(sTeamType, sSubTeamName, sArr[2], sArr[1], '', 1);

    // --- Focus on New Row ----------------
    SubTeam_SetIndex(sTeamType, SubTeam_Records - 1);
//    oTxt = GetObjectByID('txtSubTeam_UserName_' + (getInteger(SubTeam_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================
