// ============= Constants ========================================================================
//------ Constants ------//
var tblNominatedAlliances = null;
var NominatedAlliances_Cols = 0;
var NominatedAlliances_Heading_Rows = 0;
var NominatedAlliances_Records = 0;
var NominatedAlliances_AllianceRole = 0;

var NominatedAlliances_ListIndex = -1;
var NominatedAlliances_Mode = 0;

function NominatedAlliances_setVars(iMode, iScreenType, sRole) {

    var sVal, sHelpAnchor;

    NominatedAlliances_Mode = iMode;
    NominatedAlliances_AllianceRole = sRole;

    tblNominatedAlliances = GetObjectByID('NominatedAlliances_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:jsCallMasterForm('ASS','21')";
    sVal = "S. No."
	    + "|<input type='checkBox' name='chkNominatedAlliances_SelectAll' id='chkNominatedAlliances_SelectAll' onclick='NominatedAlliances_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|<a class='AncHomePage XXSmall' href=" + sAnchor + ">Liasion Agency</a>|Role";

    NominatedAlliances_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function NominatedAlliances_SetIndex(iNewIndex) {
    if (iNewIndex >= NominatedAlliances_Records) return;
    if (iNewIndex == NominatedAlliances_ListIndex) return;
    NominatedAlliances_ListIndex = iNewIndex;
    jsTableSelectRow(tblNominatedAlliances, iNewIndex, NominatedAlliances_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function NominatedAlliances_putHeading(sHeading) {
    if (tblNominatedAlliances == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblNominatedAlliances.rows[0];
    if (objRow == undefined) {
        objRow = tblNominatedAlliances.insertRow(NominatedAlliances_Records);
        NominatedAlliances_Records++;
    }
    NominatedAlliances_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    NominatedAlliances_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i==1) ? "1%" : "49%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 3) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function NominatedAlliances_addItem(sAllianceID, sAllianceName, sRoles, iSelected) {
    if (tblNominatedAlliances == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = NominatedAlliances_Records;
    objRow = tblNominatedAlliances.insertRow(iRow);
    NominatedAlliances_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < NominatedAlliances_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - NominatedAlliances_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdNominatedAlliance_Name_" + iRow + "' name='hdNominatedAlliance_Name_" + iRow + "' value='" + sAllianceName + "' />"
                        + "<input type='hidden' id='hdNominatedAlliance_Roles_" + iRow + "' name='hdNominatedAlliance_Roles_" + iRow + "' value='" + sRoles + "' />"
                        + "<input type='hidden' id='hdNominatedAlliance_ID_" + iRow + "' name='hdNominatedAlliance_ID_" + iRow + "' value='" + sAllianceID + "' />";
               break;
           case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkNominatedAlliances_Include_" + iRow + "' name='chkNominatedAlliances_Include_" + iRow + "' style=width: 10px " + ((NominatedAlliances_Mode < 1) ? " disabled " : "")
                        + " " + ((iSelected == 1) ? " checked " : "") + " value='" + sAllianceID + "') />";
                break;
            case 2:         // Name
                sHTML = "<a id='ancNominatedAlliance_Name_" + iRow + "' name='ancNominatedAlliance_Name_" + iRow + "' "
                    + " class='questext2' " + (NominatedAlliances_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkNominatedAlliances_Include_" + iRow + "') >" + sAllianceName + "</a>&nbsp;";
                break;
            case 3: 			// Roles
                sVal = NominatedAlliances_GetAllianceRole(sRoles);
                if (IsBlank(sVal)) sVal = "<i>Not Defined</i>";
                sHTML = "<a id='ancNominatedAlliance_Role_" + iRow + "' name='ancNominatedAlliance_Role_" + iRow + "' "
                    + " class='questions' href=javascript:CallForm('ASSOENT','" + sAllianceID + "','21')>" + sVal + "</a>&nbsp;";
                break; 
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : "49%");
        sAlign = ((i == 2) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 3) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "NominatedAlliances_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkNominatedAlliances_SelectAll', 'chk', 'visibility', (NominatedAlliances_Mode > 0 && NominatedAlliances_Records > NominatedAlliances_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function NominatedAlliances_GetAllianceRole(sRole) {
    var ij, jk, strRole = '';
    var arrAllianceRole = NominatedAlliances_AllianceRole.split("|");
    for (ij = 0; ij < arrAllianceRole.length; ij++) {
        if (parseInt(sRole.substr(ij, 1)) == 1)
            strRole += ((strRole == '') ? '' : ', ') + arrAllianceRole[ij];
    }
    strRole += '&nbsp;';
    return strRole;
}

function NominatedAlliances_AddNominatedAlliances(jAllianceType) {
    var strSearch = "Substring(Roles," + jAllianceType + ",1)='1'";
    jsOpenHelp('795', 'hdNominatedAlliances_AddRowDs', 'hdNominatedAlliances_AddRowID', 'btnNominatedAlliances_AddRow', strSearch, -1, 6);
}

function NominatedAlliances_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkNominatedAlliances_Include', 'chk', IsChecked, NominatedAlliances_Records, false);
}

function NominatedAlliances_HelpSelected() {
    var i, oTxt, aVal, sRtnVal, sDisplayName;

    sDisplayName = GetValueByID('hdNominatedAlliances_AddRowDs');
    sRtnVal = GetValueByID('hdNominatedAlliances_AddRowID');
    SetValueByID('hdNominatedAlliances_AddRowID', '', ''); SetValueByID('hdNominatedAlliances_AddRowDs', '', '');
    if (IsBlank(sRtnVal)) return;

    aVal = sRtnVal.split('|');
    if (aVal.length < 2) return;

    // --- Check If Duplicate --------------
    for (i = NominatedAlliances_Heading_Rows; i < NominatedAlliances_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdNominatedAlliance_ID_' + i)) == allTrim(aVal[0])){
            NominatedAlliances_SetIndex(i);
            SetValueByID('chkNominatedAlliances_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    NominatedAlliances_addItem(allTrim(aVal[0]), sDisplayName, allTrim(aVal[1]), 1);

    // --- Focus on New Row ----------------
    NominatedAlliances_SetIndex(NominatedAlliances_Records - 1);
}

function NominatedAlliances_Save() {
    var i, strNominatedAllianceDetail = '';
    for (i = NominatedAlliances_Heading_Rows; i < NominatedAlliances_Records; i++) {
        strNominatedAllianceDetail += ((strNominatedAllianceDetail == '') ? "" : "~")
			        + GetValueByID('hdNominatedAlliance_ID_' + i)
			        + '|' + GetValueByID('hdNominatedAlliance_Name_' + i) 
			        + '|' + GetValueByID('hdNominatedAlliance_Roles_' + i)  
			        + '|' + GetValueByID('chkNominatedAlliances_Include_' + i, 'nchk');
    }
    SetValueByID('hdNominatedAlliances_Save', '', strNominatedAllianceDetail);
    return true;
}
// ================================================================================================
