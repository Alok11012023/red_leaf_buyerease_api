// ============= Constants ========================================================================
//------ Constants ------//
var tblSubTeamMember = null;
var SubTeamMember_Cols = 0;
var SubTeamMember_Heading_Rows = 0;
var SubTeamMember_Records = 0;
var SubTeamDivision_Records = 0;
var SubTeamCompany_Records = 0;
var SubTeamCompany_ShowTnAAlertRightChk = 0;

var SubTeamMember_ListIndex = -1;
var SubTeamMember_Mode = 0;

function SubTeamMember_setVars(iMode, iScreenType, iDivisionCount, iCompanyCount, iShowChk) {
    var sVal, sHelpAnchor = '';

    SubTeamMember_Mode = iMode;
    SubTeamDivision_Records = iDivisionCount;
    SubTeamCompany_Records = iCompanyCount;
    SubTeamCompany_ShowTnAAlertRightChk = iShowChk;

    tblSubTeamMember = GetObjectByID('SubTeamMember_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|&nbsp;|&nbsp;Member&nbsp;";
    // SubTeamMember_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function SubTeamMember_SetIndex(iNewIndex) {
    if (iNewIndex >= SubTeamMember_Records) return;
    if (iNewIndex == SubTeamMember_ListIndex) return;
    SubTeamMember_ListIndex = iNewIndex;
    jsTableSelectRow(tblSubTeamMember, iNewIndex, SubTeamMember_Heading_Rows);
    SubTeamMember_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function SubTeamMember_putHeading(sHeading) {
if (tblSubTeamMember == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblSubTeamMember.rows[0];
    if (objRow == undefined) {
        objRow = tblSubTeamMember.insertRow(SubTeamMember_Records);
        SubTeamMember_Records++;
    }
    SubTeamMember_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    SubTeamMember_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "90%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", ((i == 1) ? "left" : "right"), "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function SubTeamMember_addItem(sUserName, sLoginName, sUserID, sRowID, IsUserEnable, iSelected, iHasTnAAlertTempRight) {
    if (tblSubTeamMember == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, IsHead;

    SubTeamMember_Cols = 5;
    iRow = SubTeamMember_Records;
    objRow = tblSubTeamMember.insertRow(iRow);
    SubTeamMember_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    sRowID = SetDefault(sRowID, '');

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    IsHead = (iRow == SubTeamMember_Heading_Rows);

    for (i = 0; i < SubTeamMember_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - SubTeamMember_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdSubTeamMember_UserName_" + iRow + "' name='hdSubTeamMember_UserName_" + iRow + "' value='" + sUserName + "' />"
                    + "<input type='hidden' id='hdSubTeamMember_LoginName_" + iRow + "' name='hdSubTeamMember_LoginName_" + iRow + "' value='" + sLoginName + "' />"
                    + "<input type='hidden' id='hdSubTeamMember_UserID_" + iRow + "' name='hdSubTeamMember_UserID_" + iRow + "' value='" + sUserID + "' />"
                    + "<input type='hidden' id='hdSubTeamMember_RowID_" + iRow + "' name='hdSubTeamMember_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:     // Include
                sHTML = "<input type='checkbox' id='chkSubTeamMember_Include_" + iRow + "' name='chkSubTeamMember_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (SubTeamMember_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:     // User Name
                sHTML = "<a name='ancSubTeamMember_UserName_" + iRow + "' id='ancSubTeamMember_UserName_" + iRow + "' "
                    + " class='questext" + (IsHead ? " Bold" : "") + "' " + (IsUserEnable < 1 ? " style='TEXT-DECORATION: line-through'" : "") + " " + (SubTeamMember_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkSubTeamMember_Include_" + iRow + "') >" + sUserName + "</a>&nbsp;";
                break;

            case 3:     // Login Name
                sHTML = "<a name='ancSubTeamMember_LoginName_" + iRow + "' id='ancSubTeamMember_LoginName_" + iRow + "' "
                    + " class='questions" + (IsHead ? " Bold" : "") + "' " + (SubTeamMember_Mode > 0 ? "" : " disabled ") + " "
                    + " href='javascript:SubTeamMember_OpenUserEntry(" + iRow + ")' >" + sLoginName + "</a>&nbsp;";
                break;

            case 4:     // TnA Alert Temp List Access Rights
                sHTML = "<input type='checkbox' id='chkSubTeamMember_TnAAlertRight_" + iRow + "' title='Select to give access right to view Team&apos;s Activities in TnA Alert List' style='display:" + (SubTeamCompany_ShowTnAAlertRightChk == 0 ? "none" : "")
                    + "' name='chkSubTeamMember_TnAAlertRight_" + iRow + "' "
                    + " value='1' " + ((iHasTnAAlertTempRight > 0 || IsHead) ? " checked " : "") + " " + (SubTeamMember_Mode > 0 ? (IsHead?" disabled ":"") : " disabled ") + " />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 4) ? "49%" : "1%");
        sAlign = ((i < 1) ? "right" : "left");

        jsTableSetCellFormat(objCell, (IsHead ? "bold" : "lighter"), "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1 || i == 3 || i == 4) ? 0 : 1), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "SubTeamMember_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function SubTeamMember_Save() {
    var i, iTotal = 0, str = '', strFldSep = "!~|";

    for (i = SubTeamMember_Heading_Rows; i < SubTeamMember_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdSubTeamMember_RowID_' + i)
		    + strFldSep + GetValueByID('hdSubTeamMember_UserID_' + i)
		    + strFldSep + GetValueByID('hdSubTeamMember_UserName_' + i)
		    + strFldSep + GetValueByID('hdSubTeamMember_LoginName_' + i)
		    + strFldSep + GetValueByID('chkSubTeamMember_Include_' + i, 'nchk')
            + strFldSep + GetValueByID('chkSubTeamMember_TnAAlertRight_' + i, 'nchk');

        if (GetValueByID('chkSubTeamMember_Include_' + i, 'nchk') > 0) iTotal += 1;
    }
    SetValueByID('hdSubTeamMember_Save', '', str);

    if (iTotal < 1) {
        alert("Please specify User/members of the team!");
        return false;
    }
    return true;
}
function SubTeamDivision_Save() {
    var i, iTotal = 0, str = '', strFldSep = "!~|";

    for (i = 0; i < SubTeamDivision_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('chkDivisionInclude_' + i)
		    + strFldSep + GetValueByID('chkDivisionInclude_' + i, 'nchk');

        if (GetValueByID('chkDivisionInclude_' + i, 'nchk') > 0) iTotal += 1;
    }
    SetValueByID('hdSubTeamDivision_Save', '', str);
    return true;
}
function SubTeamCompany_Save() {
    var i, iTotal = 0, str = '', strFldSep = "!~|";

    for (i = 0; i < SubTeamCompany_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('chkCompanyInclude_' + i)
		    + strFldSep + GetValueByID('chkCompanyInclude_' + i, 'nchk');

        if (GetValueByID('chkCompanyInclude_' + i, 'nchk') > 0) iTotal += 1;
    }
    SetValueByID('hdSubTeamCompany_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SubTeamMember_SelectMember() {
    jsOpenHelp('36', 'hdSubTeamMember_AddRowDs', 'hdSubTeamMember_AddRowID', 'btnSubTeamMember_AddRow', 'fContactID is null',-1,6);
}
function SubTeamMember_MemberSelected() {
    var i, oTxt, jUserID, jUserDescr;

    jUserDescr = GetValueByID('hdSubTeamMember_AddRowDs');
    jUserID = GetValueByID('hdSubTeamMember_AddRowID');
    if (IsBlank(jUserID)) return;

    SetValueByID('hdSubTeamMember_AddRowID', '', ''); SetValueByID('hdSubTeamMember_AddRowDs', '', '');

    // --- Check If Duplicate --------------
    for (i = SubTeamMember_Heading_Rows; i < SubTeamMember_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdSubTeamMember_UserID_' + i) == jUserID) {
            SubTeamMember_SetIndex(i);
            SetValueByID('chkSubTeamMember_Include_' + i, 'chk', true);
            return;
        }        
    }

    // --- Insert Row ----------------------
    SubTeamMember_addItem(jUserDescr, '', jUserID, '', 1, 1,0);

    // --- Focus on New Row ----------------
    SubTeamMember_SetIndex(SubTeamMember_Records - 1);
//    oTxt = GetObjectByID('txtSubTeamMember_UserName_' + (getInteger(SubTeamMember_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
function SubTeamMember_OpenUserEntry(i) {
    var jUserID = GetValueByID('hdSubTeamMember_UserID_' + i);
    if (!IsBlank(jUserID)) 
        jsCallMasterForm('USER', jUserID);
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function SubTeamMember_SetShuffleButtons() {
    SetAttributeByID('btnSubTeamMember_MakeHead', 'btn', 'visibility', (SubTeamMember_ListIndex > SubTeamMember_Heading_Rows && SubTeamMember_ListIndex < SubTeamMember_Records) ? 'visible' : 'hidden');
//    var oObj = GetObjectByID('btnSubTeamMember_MakeHead');
//    if (oObj != null) {
//        oObj.disabled = SubTeamMember_ListIndex <= SubTeamMember_Heading_Rows || SubTeamMember_ListIndex >= SubTeamMember_Records;
//    }
}
function SubTeamMember_MakeHead() {
    // ------- Validate ListIndex --------------------------------------
    if (SubTeamMember_ListIndex < SubTeamMember_Heading_Rows) SubTeamMember_ListIndex = SubTeamMember_Heading_Rows;
    if (SubTeamMember_ListIndex >= SubTeamMember_Records) SubTeamMember_ListIndex = SubTeamMember_Records - 1;
    if (SubTeamMember_ListIndex < SubTeamMember_Heading_Rows || SubTeamMember_ListIndex >= SubTeamMember_Records) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    SubTeamMember_SwapRow(SubTeamMember_ListIndex, SubTeamMember_Heading_Rows);
    // -----------------------------------------------------------------

    // ------- Show A/c Head Name --------------------------------------
    var sVal;
    sVal = GetValueByID('hdSubTeamMember_UserName_0'); SetValueByID('txtHeadUserName', '', sVal);
    sVal = GetValueByID('hdSubTeamMember_UserID_0'); SetValueByID('hdHeadUserID', '', sVal);
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    SubTeamMember_SetIndex(SubTeamMember_Heading_Rows);
    var oTxt = GetObjectByID('chkSubTeamMember_Include_' + SubTeamMember_Heading_Rows);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------
function SubTeamMember_SwapRow(i, j) {
    SwapValueByID('hdSubTeamMember_UserName', '', i, j);
    SwapValueByID('hdSubTeamMember_LoginName', '', i, j);
    SwapValueByID('hdSubTeamMember_UserID', '', i, j);
    SwapValueByID('hdSubTeamMember_RowID', '', i, j);

    SwapValueByID('chkSubTeamMember_Include', 'chk', i, j);
    SwapValueByID('ancSubTeamMember_UserName', 'html', i, j);
    SwapValueByID('ancSubTeamMember_LoginName', 'html', i, j);
}
// ================================================================================================
	