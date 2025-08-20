// ============= Constants ========================================================================
//------ Constants ------//
var tblUsersSelection = null;
var UsersSelection_Cols = 0;
var UsersSelection_Heading_Rows = 0;
var UsersSelection_Records = 0;

var UsersSelection_ListIndex = -1;
var UsersSelection_Mode = 0;

function UsersSelection_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor = '';

    UsersSelection_Mode = iMode;

    tblUsersSelection = GetObjectByID('UsersSelection_Table');

    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function UsersSelection_SetIndex(iNewIndex) {
    if (iNewIndex >= UsersSelection_Records) return;
    if (iNewIndex == UsersSelection_ListIndex) return;
    UsersSelection_ListIndex = iNewIndex;
    jsTableSelectRow(tblUsersSelection, iNewIndex, UsersSelection_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function UsersSelection_putHeading(sHeading) {
if (tblUsersSelection == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblUsersSelection.rows[0];
    if (objRow == undefined) {
        objRow = tblUsersSelection.insertRow(UsersSelection_Records);
        UsersSelection_Records++;
    }
    UsersSelection_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    UsersSelection_Cols = aCells.length;
    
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

function UsersSelection_addItem(sUserName, sUserID) {
if (tblUsersSelection == null) return;

var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor;

    iRow = UsersSelection_Records;
    objRow = tblUsersSelection.insertRow(iRow);
    UsersSelection_Records++;
    UsersSelection_Cols = 3;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < UsersSelection_Cols - 1; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - UsersSelection_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdUsersSelection_UserName_" + iRow + "' name='hdUsersSelection_UserName_" + iRow + "' value='" + strTrans(sUserName, "'", "&#39;") + "' />"
                    + "<input type='hidden' id='hdUsersSelection_UserID_" + iRow + "' name='hdUsersSelection_UserID_" + iRow + "' value='" + sUserID + "' />";
                break;
            case 1:  // User
                sHelpAnchor = "javascript:jsCallMasterForm('USER','" + sUserID + "')"
                sHTML = "<a href=" + sHelpAnchor + " class='questext'>" + strTrans(sUserName, "'", "&#39;") + "</a>";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "90%" : "1%");
        sAlign = ((i == 1) ? "left" : ((i == 2) ? "center" : "right"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "UsersSelection_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function UsersSelection_Save() {
    var i, iTotal = 0, str = '';
    for (i = UsersSelection_Heading_Rows; i < UsersSelection_Records; i++) {
        if (GetObjectByID('hdUsersSelection_UserID_'+(i)) == null) {
            alert("Please specify User/members of the team!");
            return false;
        }
        str += ((str == '') ? "" : "|")
		    + GetValueByID('hdUsersSelection_UserID_' + i)
    }
    SetValueByID('hdUsersSelection_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function UsersSelection_HelpSelected() {
    var i, oTxt, jUserID, jUserDescr;

    jUserDescr = GetValueByID('hdUsersSelection_AddRowDs');
    jUserID = GetValueByID('hdUsersSelection_AddRowID');
    if (IsBlank(jUserID)) return;

    SetValueByID('hdUsersSelection_AddRowID', '', ''); SetValueByID('hdUsersSelection_AddRowDs', '', '');

    // --- Check If Duplicate --------------
    for (i = UsersSelection_Heading_Rows; i < UsersSelection_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdUsersSelection_UserID_' + i) == jUserID) {
            UsersSelection_SetIndex(i);
            SetValueByID('chkUsersSelection_Remove_' + i, 'chk', false);
            return;
        }        
    }

    // --- Insert Row ----------------------
    UsersSelection_addItem(jUserDescr, jUserID);

    // --- Focus on New Row ----------------
    UsersSelection_SetIndex(UsersSelection_Records - 1);
//    oTxt = GetObjectByID('hdUsersSelection_UserName_' + (getInteger(UsersSelection_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================
