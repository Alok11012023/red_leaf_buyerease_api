// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntryOnSite = null;
var InspectionReportEntryOnSite_Cols = 0;
var InspectionReportEntryOnSite_Heading_Rows = 0;
var InspectionReportEntryOnSite_Records = 0;

var InspectionReportEntryOnSite_ListIndex = -1;
var InspectionReportEntryOnSite_Mode = 0;
var InspectionReportEntryOnSite_DefaultSampleSizeID = '';
var InspectionReportEntryOnSite_FeedSize = 0;
var InspectionReportEntryOnSite_hdrInspectionLevelID = '';
var InspectionReportEntryOnSite_ArrInspLevel = '';
var InspectionReportEntryOnSite_ArrSmplSize = '';
var InspectionReportEntryOnSite_ArrInspResult = '';

function InspectionReportEntryOnSite_setVars(iMode, iScreenType, sDefaultSampleSizeID, iFeedSize, hdrInspectionLevelID, ArrInspLevel, ArrSmplSize, ArrInspResult) {
    var sVal, sHelpAnchor;

    InspectionReportEntryOnSite_Mode = iMode;
    InspectionReportEntryOnSite_DefaultSampleSizeID = sDefaultSampleSizeID;
    InspectionReportEntryOnSite_FeedSize = iFeedSize;
    InspectionReportEntryOnSite_hdrInspectionLevelID = hdrInspectionLevelID;
    InspectionReportEntryOnSite_ArrInspLevel = ArrInspLevel;
    InspectionReportEntryOnSite_ArrSmplSize = ArrSmplSize;
    InspectionReportEntryOnSite_ArrInspResult = ArrInspResult;

    tblInspectionReportEntryOnSite = GetObjectByID('InspectionReportEntryOnSite_Table');

    // ------- Put Heading ---------------------------------------------
   
    
    sVal = "&nbsp;&nbsp;&nbsp;";
    if (InspectionReportEntryOnSite_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>" + sCap_00_53 + "</span>&nbsp;|&nbsp;|" + sCap_51_33 + "|" + sCap_51_231 + "|" + sCap_51_136 + "|&nbsp;"; }
    else {

        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('GEN025','545') >" + sCap_00_53 + "</a>&nbsp;";
        sHelpAnchor = "javascript:jsOpenHelp('277','hdInspectionReportEntryOnSite_AddRowDs','hdInspectionReportEntryOnSite_AddRowID','btnInspectionReportEntryOnSite_AddRow','',-1,6)"
        sVal += "|&nbsp;<span id='spn_InspectionReportEntryOnSiteAdd' name='spn_InspectionReportEntryOnSiteAdd'>"
                    + "<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_33 + "</a>&nbsp;"
                    + "<img id='img_InspectionReportEntryOnSite_AddHelpIcon' name='img_InspectionReportEntryOnSite_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/help.gif' alt='" + sCap_51_270 + "' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;</span>";

        // Inspection Level
        sVal += "|<a id='ancQRItemDetails_On_Site_InspectionLevel' name='ancQRItemDetails_On_Site_InspectionLevel' class=AncHomePage href=javascript:jsCallMasterForm('ILN','301066000') >" + sCap_00_53 + "</a>";

        // Sample Size
        sVal += "|<a id='ancQRItemDetails_On_Site_SampleSize' name='ancQRItemDetails_On_Site_SampleSize' class=AncHomePage href=javascript:jsCallMasterForm('320','') >" + sCap_51_231 + "</a>";

        // Result
        sVal += "|<a id='ancQRItemDetails_On_Site_Result' name='ancQRItemDetails_On_Site_Result' class=AncHomePage href=javascript:jsCallMasterForm('GEN025','530') >" + sCap_51_136 + "</a>";

        // Remove
        sVal += "|&nbsp;" + sCap_00_19 + "&nbsp;";
    }
    InspectionReportEntryOnSite_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntryOnSite_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntryOnSite_ListIndex) return;
    InspectionReportEntryOnSite_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntryOnSite, iNewIndex, InspectionReportEntryOnSite_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntryOnSite_putHeading(sHeading) {
    if (tblInspectionReportEntryOnSite == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblInspectionReportEntryOnSite.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntryOnSite.insertRow(InspectionReportEntryOnSite_Records);
        InspectionReportEntryOnSite_Records++;
    }
    InspectionReportEntryOnSite_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    InspectionReportEntryOnSite_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2 || i == 3 || i == 4) objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "60%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntryOnSite_addItem(sText, sItemData) {
    if (tblInspectionReportEntryOnSite == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    InspectionReportEntryOnSite_Cols = 6;
    iRow = InspectionReportEntryOnSite_Records;
    objRow = tblInspectionReportEntryOnSite.insertRow(iRow);
    InspectionReportEntryOnSite_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < InspectionReportEntryOnSite_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntryOnSite_Heading_Rows + 1) + ".&nbsp;</span>"
                        + "<input type='hidden' id='hdInspectionReportEntryOnSite_ID_" + iRow + "' name='hdInspectionReportEntryOnSite_ID_" + iRow + "' value='" + sItemData + "' />"
                        + "<input type='hidden' id='hdInspectionReportEntryOnSite_DescrID_" + iRow + "' name='hdInspectionReportEntryOnSite_DescrID_" + iRow + "' value='" + aCells[0] + "' />";
                break;

            case 1:  // Description
                objCell.colSpan = "2";
                sHTML = "<input type=text name='txtInspectionReportEntryOnSite_Descr_" + iRow + "' id='txtInspectionReportEntryOnSite_Descr_" + iRow + "' "
                        + " readonly value='" + aCells[1] + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:100%;' />";
                break;

            case 2:  // Inspection Level
                sHTML = BuildComboString("cboInspectionReportEntryOnSite_InspectionLevel_" + iRow + "", InspectionReportEntryOnSite_ArrInspLevel, aCells[2], InspectionReportEntryOnSite_Mode, '120px', true);
                break;

            case 3:  // Sample Size
                sVal = ((InspectionReportEntryOnSite_FeedSize > 0) ? "onchange=jInspectionReportEntryOnSite_ChangeSampleSize(" + iRow + ");" : "");
                sHTML = BuildComboString("cboInspectionReportEntryOnSite_SampleSize_" + iRow + "", InspectionReportEntryOnSite_ArrSmplSize, aCells[3], InspectionReportEntryOnSite_Mode, '120px', true, sVal, "txtInspectionReportEntryOnSite_SampleSize_" + iRow + "", aCells[4], (InspectionReportEntryOnSite_FeedSize > 0));
                break;

            case 4:  // Result
                sHTML = BuildComboString("cboInspectionReportEntryOnSite_Result_" + iRow + "", InspectionReportEntryOnSite_ArrInspResult, aCells[5], InspectionReportEntryOnSite_Mode, '120px', true);
                break;
                
            case 5: // Remove
                sHTML = "<input type='checkbox' id='chkInspectionReportEntryOnSite_Remove_" + iRow + "' name='chkInspectionReportEntryOnSite_Remove_" + iRow + "' value='1' "
			            + " " + ((InspectionReportEntryOnSite_Mode > 0) ? "" : " disabled ") + " " + ((getInteger(aCells[6]) > 0) ? "checked" : "") + " />";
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
    objRow.setAttribute("onclick", "InspectionReportEntryOnSite_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    InspectionReportEntryOnSite_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionReportEntryOnSite_HelpSelected() {
    var i, strIDs, jOnSiteMe_TestID, jOnSiteMe_TestDs, sDefaultInspResultID;
    if (!GetValueByID('chkOnSiteTest_IsApplicable', 'chk')) return;
    jOnSiteMe_TestDs = GetValueByID('hdInspectionReportEntryOnSite_AddRowDs');
    jOnSiteMe_TestID = GetValueByID('hdInspectionReportEntryOnSite_AddRowID');
    if (IsBlank(jOnSiteMe_TestID)) return;
    
    SetValueByID('hdInspectionReportEntryOnSite_AddRowID', '', ''); SetValueByID('hdInspectionReportEntryOnSite_AddRowDs', '', '');

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionReportEntryOnSite_Heading_Rows; i < InspectionReportEntryOnSite_Records; i++) {
        // Validate Duplicacy
        if (GetValueByID('hdInspectionReportEntryOnSite_DescrID_' + i) == allTrim(jOnSiteMe_TestID)) {
            InspectionReportEntryOnSite_SetIndex(i);
            SetValueByID('chkInspectionReportEntryOnSite_Remove_' + i, 'chk', false);
            return;
        }
    }
    sDefaultInspResultID = "";
    if (sInspectionReportEntry_DefaultInspResultID != null && sInspectionReportEntry_DefaultInspResultID != undefined) sDefaultInspResultID = sInspectionReportEntry_DefaultInspResultID;
    // --- Get Values ----------------------
    strIDs = jOnSiteMe_TestID + '|' + strTrans(jOnSiteMe_TestDs, "'", "&#39;") + '|' + InspectionReportEntryOnSite_hdrInspectionLevelID + '|' + InspectionReportEntryOnSite_DefaultSampleSizeID + '|0|' + sDefaultInspResultID + '|0';
    // --- Insert Row ----------------------
    InspectionReportEntryOnSite_addItem(strIDs, 'New' + InspectionReportEntryOnSite_Records);

    // --- Focus on New Row ----------------
    var oTxt = GetObjectByID('cboInspectionReportEntryOnSite_InspectionLevel_' + (getInteger(InspectionReportEntryOnSite_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

 function jInspectionReportEntryOnSite_ChangeSampleSize(jIdx) { 
        var objCboSampleSize, objTextSampleSize;
        objCboSampleSize = GetObjectByID('cboInspectionReportEntryOnSite_SampleSize_' + jIdx);
        objTextSampleSize = GetObjectByID('txtInspectionReportEntryOnSite_SampleSize_' + jIdx); 
        if(objCboSampleSize == null) return; 
      
        if(objTextSampleSize != null) { 
            if (objCboSampleSize.options[objCboSampleSize.selectedIndex].text == 'Other') { 
                objTextSampleSize.style.display = ''; 
            } 
            else { objTextSampleSize.style.display = 'none'; }
        }
   // SetComboBoxByID('cboInspectionReportEntryOnSite_SampleSize_' + jIdx, 'hdInspectionReportEntryOnSite_SampleSize_' + jIdx, '');
}

function InspectionReportEntryOnSite_Save() {
    var i, sSaveStr = '';

    for (i = InspectionReportEntryOnSite_Heading_Rows; i < InspectionReportEntryOnSite_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdInspectionReportEntryOnSite_ID_' + i)
            + '|' + GetValueByID('hdInspectionReportEntryOnSite_DescrID_' + i)
            + '|' + GetValueByID('txtInspectionReportEntryOnSite_Descr_' + i)
            + '|' + GetValueByID('cboInspectionReportEntryOnSite_InspectionLevel_' + i)
            + '|' + GetValueByID('cboInspectionReportEntryOnSite_SampleSize_' + i)
            + '|' + GetValueByID('txtInspectionReportEntryOnSite_SampleSize_' + i)
            + '|' + GetValueByID('cboInspectionReportEntryOnSite_Result_' + i)
            + '|' + (GetValueByID('chkInspectionReportEntryOnSite_Remove_' + i, 'chk') ? 0 : 1);
    }

    SetValueByID('hdInspectionReportEntryOnSite_Save', '', sSaveStr);
    return true;
}
// ================================================================================================
