// ============= Constants ========================================================================
//------ Constants ------//
var tblConfigureReport_OnDemand = null;
var ConfigureReport_OnDemand_Cols = 0;
var ConfigureReport_OnDemand_Heading_Rows = 0;
var ConfigureReport_OnDemand_Records = 0;

var ConfigureReport_OnDemand_ListIndex = -1;
var ConfigureReport_OnDemand_Mode = 0;

function ConfigureReport_OnDemand_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor = '';

    ConfigureReport_OnDemand_Mode = iMode;

    tblConfigureReport_OnDemand = GetObjectByID('ConfigureReport_OnDemand_Table');

    // ------- Put Heading ---------------------------------------------
    sHelpAnchor = "javascript:jsOpenHelp('36','hdConfigureReport_OnDemand_AddRowDs','hdConfigureReport_OnDemand_AddRowID','btnConfigureReport_OnDemand_AddRow','',-1,6)"

    sVal = "&nbsp;|&nbsp;<a class='questext2' " + (ConfigureReport_OnDemand_Mode > 0 ? " href=" + sHelpAnchor + " " : " disabled ") + ">Member</a>&nbsp;";

    if (ConfigureReport_OnDemand_Mode < 1) {
        sVal += "|&nbsp;"; }
    else {
        // Users
        sVal += "|<a class='AncHomePage' href=" + sHelpAnchor + ">Add</a>&nbsp;"
            + "<img id='img_ConfigureReport_OnDemand_AddMemberHelpIcon' name='img_ConfigureReport_OnDemand_AddMemberHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/help.gif' alt='Select Members' onclick=" + sHelpAnchor + " />"
            + "&nbsp;";

        // Remove
        sVal += "|&nbsp;Remove&nbsp;";
    }
    ConfigureReport_OnDemand_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function ConfigureReport_OnDemand_SetIndex(iNewIndex) {
    if (iNewIndex >= ConfigureReport_OnDemand_Records) return;
    if (iNewIndex == ConfigureReport_OnDemand_ListIndex) return;
    ConfigureReport_OnDemand_ListIndex = iNewIndex;
    jsTableSelectRow(tblConfigureReport_OnDemand, iNewIndex, ConfigureReport_OnDemand_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ConfigureReport_OnDemand_putHeading(sHeading) {
if (tblConfigureReport_OnDemand == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblConfigureReport_OnDemand.rows[0];
    if (objRow == undefined) {
        objRow = tblConfigureReport_OnDemand.insertRow(ConfigureReport_OnDemand_Records);
        ConfigureReport_OnDemand_Records++;
    }
    ConfigureReport_OnDemand_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    ConfigureReport_OnDemand_Cols = aCells.length;
    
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

function ConfigureReport_OnDemand_addItem(sUserName, sUserID, sRowID, iShownType, IsRemove) {
if (tblConfigureReport_OnDemand == null) return;

var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = ConfigureReport_OnDemand_Records;
    objRow = tblConfigureReport_OnDemand.insertRow(iRow);
    ConfigureReport_OnDemand_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < ConfigureReport_OnDemand_Cols - 1; i++) {
        // if ((i == 2) || (i > 2 && ConfigureReport_OnDemand_Mode < 1)) continue;
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ConfigureReport_OnDemand_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdConfigureReport_OnDemand_ShownType_" + iRow + "' name='hdConfigureReport_OnDemand_ShownType_" + iRow + "' value='" + iShownType + "' />"
                    + "<input type='hidden' id='hdConfigureReport_OnDemand_UserID_" + iRow + "' name='hdConfigureReport_OnDemand_UserID_" + iRow + "' value='" + sUserID + "' />"
                    + "<input type='hidden' id='hdConfigureReport_OnDemand_RowID_" + iRow + "' name='hdConfigureReport_OnDemand_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:  // User
                objCell.colSpan = "2";
                sHTML = "<input type=text name='txtConfigureReport_OnDemand_UserName_" + iRow + "' id='txtConfigureReport_OnDemand_UserName_" + iRow + "' "
                    + " readonly value='" + strTrans(sUserName, "'", "&#39;") + "' class='InputNoBorder questext2' style='background-color: transparent; Width:100%;' />";
                break;

            case 2: // Remove
                sHTML = "<input type='checkbox' id='chkConfigureReport_OnDemand_Remove_" + iRow + "' name='chkConfigureReport_OnDemand_Remove_" + iRow + "' "
                    + " value='1' " + ((IsRemove > 0) ? " checked " : "") + " " + (ConfigureReport_OnDemand_Mode > 0 ? "" : " disabled ") + " />";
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
    objRow.setAttribute("onclick", "ConfigureReport_OnDemand_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function ConfigureReport_OnDemand_Save() {
var i, iTotal = 0, str = '', strFldSep = "!~|";

for (i = ConfigureReport_OnDemand_Heading_Rows; i < ConfigureReport_OnDemand_Records; i++) {
        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdConfigureReport_OnDemand_RowID_' + i)
		    + strFldSep + GetValueByID('hdConfigureReport_OnDemand_UserID_' + i)
		    + strFldSep + GetValueByID('txtConfigureReport_OnDemand_UserName_' + i)
		    + strFldSep + GetValueByID('hdConfigureReport_OnDemand_ShownType_' + i)
		    + strFldSep + GetValueByID('chkConfigureReport_OnDemand_Remove_' + i, 'nchk');

        if(GetValueByID('chkConfigureReport_OnDemand_Remove_' + i, 'nchk') < 1) iTotal+= 1;
    }
    SetValueByID('hdConfigureReport_OnDemand_Save', '', str);
    return iTotal;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function ConfigureReport_OnDemand_OnAllUsersSelected(sSelectedValue) {
    SetRadioLabelByID('rdConfigureReport_OnDemand_AllUsers', 'hdConfigureReport_OnDemand_AllUsers', sSelectedValue);

    var IsAllUser = getInteger(GetValueByID('hdConfigureReport_OnDemand_AllUsers')) > 0;

    SetAttributeByID('ConfigureReport_OnDemand_Table', 'html', 'display', (!IsAllUser ? '' : 'none'));
    SetAttributeByID('spnConfigureReport_OnDemand_AssoType', 'html', 'display', (IsAllUser ? '' : 'none'));
}

function ConfigureReport_OnDemand_HelpSelected() {
    var i, oTxt, jUserID, jUserDescr;

    jUserDescr = GetValueByID('hdConfigureReport_OnDemand_AddRowDs');
    jUserID = GetValueByID('hdConfigureReport_OnDemand_AddRowID');
    if (IsBlank(jUserID)) return;

    SetValueByID('hdConfigureReport_OnDemand_AddRowID', '', ''); SetValueByID('hdConfigureReport_OnDemand_AddRowDs', '', '');

    // --- Check If Duplicate --------------
    for (i = ConfigureReport_OnDemand_Heading_Rows; i < ConfigureReport_OnDemand_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdConfigureReport_OnDemand_UserID_' + i) == jUserID) {
            ConfigureReport_OnDemand_SetIndex(i);
            SetValueByID('chkConfigureReport_OnDemand_Remove_' + i, 'chk', false);
            return;
        }        
    }

    // --- Insert Row ----------------------
    ConfigureReport_OnDemand_addItem(jUserDescr, jUserID, '', 0, 0);

    // --- Focus on New Row ----------------
    ConfigureReport_OnDemand_SetIndex(ConfigureReport_OnDemand_Records - 1);
//    oTxt = GetObjectByID('txtConfigureReport_OnDemand_UserName_' + (getInteger(ConfigureReport_OnDemand_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================
