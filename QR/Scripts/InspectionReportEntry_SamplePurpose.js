// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntrySamplePurpose = null;
var InspectionReportEntrySamplePurpose_Cols = 0;
var InspectionReportEntrySamplePurpose_Heading_Rows = 0;
var InspectionReportEntrySamplePurpose_Records = 0;

var InspectionReportEntrySamplePurpose_ListIndex = -1;
var InspectionReportEntrySamplePurpose_Mode = 0;

function InspectionReportEntrySamplePurpose_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor;

    InspectionReportEntrySamplePurpose_Mode = iMode;

    tblInspectionReportEntrySamplePurpose = GetObjectByID('InspectionReportEntrySamplePurpose_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;&nbsp;&nbsp;";
    if (InspectionReportEntrySamplePurpose_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>" + sCap_51_267 + "</span>&nbsp;|&nbsp;|" + sCap_51_268 + "|&nbsp;"; }
    else {
        // Sample Purpose
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('GEN025','540') >" + sCap_51_267 + "</a>&nbsp;";
        sHelpAnchor = "javascript:jsOpenHelp('275','hdInspectionReportEntrySamplePurpose_AddRowDs','hdInspectionReportEntrySamplePurpose_AddRowID','btnInspectionReportEntrySamplePurpose_AddRow','',-1,1)"
        sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_33 + "</a>&nbsp;"
                + "<img id='img_InspectionReportEntrySamplePurpose_AddHelpIcon' name='img_InspectionReportEntrySamplePurpose_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/help.gif' alt='" + sCap_51_269 + "' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;";

        // Number, Remove
        sVal += "|" + sCap_51_268 + "|&nbsp;" + sCap_00_19 + "&nbsp;";
    }
    InspectionReportEntrySamplePurpose_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntrySamplePurpose_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntrySamplePurpose_ListIndex) return;
    InspectionReportEntrySamplePurpose_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntrySamplePurpose, iNewIndex, InspectionReportEntrySamplePurpose_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntrySamplePurpose_putHeading(sHeading) {
    if (tblInspectionReportEntrySamplePurpose == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblInspectionReportEntrySamplePurpose.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntrySamplePurpose.insertRow(InspectionReportEntrySamplePurpose_Records);
        InspectionReportEntrySamplePurpose_Records++;
    }
    InspectionReportEntrySamplePurpose_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    InspectionReportEntrySamplePurpose_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2) objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "80%" : ((i == 2) ? "10%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntrySamplePurpose_addItem(sText, sItemData) {
    if (tblInspectionReportEntrySamplePurpose == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    InspectionReportEntrySamplePurpose_Cols = 4;

    iRow = InspectionReportEntrySamplePurpose_Records;
    objRow = tblInspectionReportEntrySamplePurpose.insertRow(iRow);
    InspectionReportEntrySamplePurpose_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < InspectionReportEntrySamplePurpose_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntrySamplePurpose_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdInspectionReportEntrySamplePurpose_ID_" + iRow + "' name='hdInspectionReportEntrySamplePurpose_ID_" + iRow + "' value='" + sItemData + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntrySamplePurpose_SamplePurposeID_" + iRow + "' name='hdInspectionReportEntrySamplePurpose_SamplePurposeID_" + iRow + "' value='" + aCells[0] + "' />";
                break;

            case 1:  // Sample Purpose
                objCell.colSpan = "2";
                sHTML = "<input type=text name='txtInspectionReportEntrySamplePurpose_SamplePurposeDs_" + iRow + "' id='txtInspectionReportEntrySamplePurpose_SamplePurposeDs_" + iRow + "' "
                    + " readonly value='" + aCells[1] + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:100%;' />";
                break;

            case 2:  // Number Of Sample
                sHTML = "<input type='text' id='txtInspectionReportEntrySamplePurpose__SampleNumber_" + iRow + "' name='txtInspectionReportEntrySamplePurpose__SampleNumber_" + iRow + "' "
                    + " value='" + aCells[2] + "' class='InputNoBorder questext2' onblur='checkInteger(this,0)' maxlength='14' "
                    + " " + ((InspectionReportEntrySamplePurpose_Mode > 0) ? "" : " readonly ") + " style = 'BACKGROUND-COLOR: transparent; TEXT-ALIGN: right; Width:100%;' />";
                break;

            case 3: // Remove
                sHTML = "<input type='checkbox' id='chkInspectionReportEntrySamplePurpose_Remove_" + iRow + "' name='chkInspectionReportEntrySamplePurpose_Remove_" + iRow + "' value='1' "
			               + " " + ((InspectionReportEntrySamplePurpose_Mode > 0) ? "" : " disabled ") + " " + ((getInteger(aCells[3]) > 0) ? "checked" : "") + " />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "80%" : "1%");
        sAlign = ((i == 0) ? "right" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntrySamplePurpose_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    InspectionReportEntrySamplePurpose_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionReportEntrySamplePurpose_HelpSelected() {
    var i, strIDs, jSamplePurposeID, jSamplePurposeDs;

    jSamplePurposeDs = GetValueByID('hdInspectionReportEntrySamplePurpose_AddRowDs');
    jSamplePurposeID = GetValueByID('hdInspectionReportEntrySamplePurpose_AddRowID');
    if (IsBlank(jSamplePurposeID)) return;
    
    SetValueByID('hdInspectionReportEntrySamplePurpose_AddRowID', '', ''); SetValueByID('hdInspectionReportEntrySamplePurpose_AddRowDs', '', '');

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionReportEntrySamplePurpose_Heading_Rows; i < InspectionReportEntrySamplePurpose_Records; i++) {
        // Validate Duplicacy
        if (GetValueByID('hdInspectionReportEntrySamplePurpose_SamplePurposeID_' + i) == allTrim(jSamplePurposeID)) {
            InspectionReportEntrySamplePurpose_SetIndex(i);
            SetValueByID('chkInspectionReportEntrySamplePurpose_Remove_' + i, 'chk', false);
            return;
        }
    }


    // --- Get Values ----------------------
    strIDs = jSamplePurposeID + '|' + strTrans(jSamplePurposeDs, "'", "&#39;") + '|0|0';
    // --- Insert Row ----------------------
    InspectionReportEntrySamplePurpose_addItem(strIDs, 'New' + InspectionReportEntrySamplePurpose_Records);

    // --- Focus on New Row ----------------
    var oTxt = GetObjectByID('txtInspectionReportEntrySamplePurpose__SampleNumber_' + (getInteger(InspectionReportEntrySamplePurpose_Records) - 1));
    if (oTxt != null) oTxt.focus();
}


function InspectionReportEntrySamplePurpose_Save() {
    var i, sSaveStr = '';

    for (i = InspectionReportEntrySamplePurpose_Heading_Rows; i < InspectionReportEntrySamplePurpose_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdInspectionReportEntrySamplePurpose_ID_' + i)
            + '|' + GetValueByID('hdInspectionReportEntrySamplePurpose_SamplePurposeID_' + i)
            + '|' + GetValueByID('txtInspectionReportEntrySamplePurpose_SamplePurposeDs_' + i)
            + '|' + getNumeric(GetValueByID('txtInspectionReportEntrySamplePurpose__SampleNumber_' + i))
            + '|' + (GetValueByID('chkInspectionReportEntrySamplePurpose_Remove_' + i, 'chk') ? 0 : 1);
    }

    SetValueByID('hdInspectionReportEntrySamplePurpose_Save', '', sSaveStr);
    return true;
}
// ================================================================================================
