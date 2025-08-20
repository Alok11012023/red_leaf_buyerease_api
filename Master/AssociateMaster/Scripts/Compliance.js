// ============= Constants ========================================================================
//------ Constants ------//
var tblCompliance = null;
var Compliance_Cols = 0;
var Compliance_Heading_Rows = 0;
var Compliance_Records = 0;
var Compliance_ScreenType = 0;

var Compliance_ListIndex = -1;
var Compliance_Mode = 0;

function Compliance_setVars(iMode, iScreenType) {

    var sVal, sHelpAnchor;

    Compliance_Mode = iMode;
    Compliance_ScreenType = iScreenType;

    tblCompliance = GetObjectByID('Compliance_Table');

    // ------- Put Heading ---------------------------------------------
    sAnchor = "javascript:CallComplianceMaster()";
    sVal = "S. No."
	    + "|<input type='checkBox' name='chkCompliance_SelectAll' id='chkCompliance_SelectAll' onclick='Compliance_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
        + "|<a class='AncHomePage' href=" + sAnchor + ">Compliance</a>"
        + "|Criteria";

    Compliance_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Compliance_SetIndex(iNewIndex) {
    if (iNewIndex >= Compliance_Records) return;
    if (iNewIndex == Compliance_ListIndex) return;
    Compliance_ListIndex = iNewIndex;
    jsTableSelectRow(tblCompliance, iNewIndex, Compliance_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Compliance_putHeading(sHeading) {
    if (tblCompliance == null) return;

    var i, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblCompliance.rows[0];
    if (objRow == undefined) {
        objRow = tblCompliance.insertRow(Compliance_Records);
        Compliance_Records++;
    }
    Compliance_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Compliance_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
    
        objCell = objRow.insertCell(i); 
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0 || i==1) ? "1%" : "49%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Compliance_addItem(sRowID, sCompDescr, sComplianceRowID, sSignDescr, sComplianceRateID, iSelected) {
    if (tblCompliance == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sSearchOn, sHelpAnchor;

    Compliance_Cols = 4;
    iRow = Compliance_Records;
    objRow = tblCompliance.insertRow(iRow);
    Compliance_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) 
    { sRowID = 'New ' + (iRow - Compliance_Heading_Rows); }

    for (i = 0; i < Compliance_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Compliance_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdCompliance_CompDescr_" + iRow + "' id='hdCompliance_CompDescr_" + iRow + "' value='" + sCompDescr + "' />"
                        + "<input type='hidden' name='hdCompliance_CompID_" + iRow + "' id='hdCompliance_CompID_" + iRow + "' value='" + sComplianceRowID + "' />"
                        + "<input type='hidden' name='hdCompliance_RateID_" + iRow + "' id='hdCompliance_RateID_" + iRow + "' value='" + sComplianceRateID + "'>"
                        + "<input type='hidden' name='hdCompliance_CompRowID_" + iRow + "' id='hdCompliance_CompRowID_" + iRow + "' value='" + sRowID + "'>"; 
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkCompliance_Include_" + iRow + "' name='chkCompliance_Include_" + iRow + "' " + ((Compliance_Mode < 1) ? " disabled " : "")
                    + " " + ((iSelected == 1) ? " checked " : "") + " value='1' />";
                break;
            case 2:         // Description
                sHTML = "<a id='ancCompliance_CompDescr_" + iRow + "' name='ancCompliance_CompDescr_" + iRow + "' "
                    + " class='questext2' " + (Compliance_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkCompliance_Include_" + iRow + "') >" + sCompDescr + "</a>&nbsp;";
                break;
            case 3: 			// Criteria 
                sHTML = "<input type='text' name='txtCompliance_RateDescr_" + iRow + "' id='txtCompliance_RateDescr_" + iRow + "' readonly value='" + sSignDescr + "' "
                    + " class='InputNoBorder questext2' style='Width:90%;background-color:transparent' />";

                if (Compliance_Mode > 0) sHTML += "<img name='imgCompliance_Help_" + iRow + "' id='imgCompliance_Help_" + iRow + "' "
                    + "style='cursor:pointer;  visibility:" + (Compliance_ScreenType > 0 ? "visible" : "hidden") + "' "
                    + " onclick='javascript:Compliance_SelectComplianceGrade(" + iRow + ")' src='" + jRootPath + "/sysImages/help.gif' />";

                sVal = "ShowHelpObject(this, 'Always', 'OnMouseOver', "
                + " " + ((Compliance_Mode > 0) ? true : false) + ", 'imgCompliance_Help_" + iRow + "', 'imgCompliance_Help_" + iRow + "', ##SHOW##)";

                objCell.setAttribute("onmouseover", strTrans(sVal, "##SHOW##", true)); 	//-- Mouse Over --// 
                objCell.setAttribute("onmouseout", strTrans(sVal, "##SHOW##", false)); 	//-- Mouse Out --//

                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : "49%");
        sAlign = ((i == 2) ? "left" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i < 1) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Compliance_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkCompliance_SelectAll', 'chk', 'visibility', (Compliance_Mode > 0 && Compliance_Records > Compliance_Heading_Rows + 1 ? "visible" : "hidden"));
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Compliance_AddCompliance() {
    jsOpenHelp('239', 'hdCompliance_AddRowDs', 'hdCompliance_AddRowID', 'btnCompliance_AddRow', '', -1, 6);
}


function Compliance_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('hdCompliance_AddRowDs');
    sID = GetValueByID('hdCompliance_AddRowID');
    SetValueByID('hdCompliance_AddRowID', '', ''); SetValueByID('hdCompliance_AddRowDs', '', '');
    if (IsBlank(sID)) return;

    aVal = sID.split('|');
    if (aVal.length < 2) return;

    // --- Check If Duplicate --------------
    for (i = Compliance_Heading_Rows; i < Compliance_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdCompliance_CompID_' + i)) == allTrim(aVal[1])){
            Compliance_SetIndex(i);
            SetValueByID('chkCompliance_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    Compliance_addItem('', sDs, allTrim(aVal[1]), '', '', 1);

    // --- Focus on New Row ----------------
    Compliance_SetIndex(Compliance_Records - 1);
}

function Compliance_Save() {
    var i, strComposDetail = '';
    for (i = Compliance_Heading_Rows; i < Compliance_Records; i++) {
        strComposDetail = strComposDetail + ((strComposDetail == '') ? "" : "~") +
				        GetValueByID('hdCompliance_CompRowID_' + i) +
                        '|' + GetValueByID('hdCompliance_CompID_' + i) +
                        '|' + GetValueByID('ancCompliance_CompDescr_' + i, 'html') +
                        '|' + GetValueByID('hdCompliance_RateID_' + i) +
                        '|' + GetValueByID('txtCompliance_RateDescr_' + i) +
                        '|' + GetValueByID('chkCompliance_Include_' + i, 'nchk');
    }
    SetValueByID('hdCompliance_Save', '', strComposDetail);
    return true;
}

function Compliance_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkCompliance_Include', 'chk', IsChecked, Compliance_Records, false);
}

function Compliance_SelectComplianceGrade(iRow) {
    var sVal = GetValueByID('hdCompliance_CompID_' + iRow);
    if (IsBlank(sVal)) return;
    sVal = "HdrID = '" + sVal + "'";
    sHelpAnchor = jsOpenHelp('241', 'txtCompliance_RateDescr_' + iRow, 'hdCompliance_RateID_' + iRow, '', sVal, -1, 1);
}
// ================================================================================================
