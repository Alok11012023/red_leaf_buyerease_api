// ============= Constants ========================================================================
//------ Constants ------//
    var tblWorkManShipDigitalHelp = null;
    var WorkManShipDigitalHelp_Cols = 0;
    var WorkManShipDigitalHelp_Heading_Rows = 0;
    var WorkManShipDigitalHelp_Records = 0;

    var WorkManShipDigitalHelp_ListIndex = -1;
    var WorkManShipDigitalHelp_Mode = 0;
    var WorkManShipDigitalHelp_C1Win = '';
    
    function WorkManShipDigitalHelp_setVars(iMode, iParentIdx, sC1Win) {
        var sVal;
        WorkManShipDigitalHelp_Mode = iMode;
        WorkManShipDigitalHelp_ParentIdx = iParentIdx;
        WorkManShipDigitalHelp_C1Win = sC1Win;
        tblWorkManShipDigitalHelp = GetObjectByID('WorkManShipDigitalHelp_Table');
        // ------- Put Heading ---------------------------------------------
        sVal = "&nbsp;|" + (WorkManShipDigitalHelp_Mode > 0 ? "<input type='checkBox' name='chkWorkManShipDigitalHelp_All' id='chkWorkManShipDigitalHelp_All' onclick='WorkManShipDigitalHelp_SetArrayValueByID(this.checked)' />" : "&nbsp;")
           + "|" + sCap_51_304 + "|" + sCap_51_249 + "|" + sCap_51_305;
            //+"|Symbol|Title|Image";
       WorkManShipDigitalHelp_putHeading(sVal);
       // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= INTERNAL =========================================================================
function WorkManShipDigitalHelp_SetIndex(iNewIndex) {
    if (iNewIndex == WorkManShipDigitalHelp_ListIndex) return;
    WorkManShipDigitalHelp_ListIndex = iNewIndex;
    jsTableSelectRow(tblWorkManShipDigitalHelp, iNewIndex, WorkManShipDigitalHelp_Heading_Rows);
    WorkManShipDigitalHelp_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function WorkManShipDigitalHelp_putHeading(sHeading) {
    if (tblWorkManShipDigitalHelp == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblWorkManShipDigitalHelp.rows[0];
	if (objRow == undefined) {
	    objRow = tblWorkManShipDigitalHelp.insertRow(WorkManShipDigitalHelp_Records);
	    WorkManShipDigitalHelp_Records++;
	}
	WorkManShipDigitalHelp_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	WorkManShipDigitalHelp_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 3) ? "95%" : "1%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function WorkManShipDigitalHelp_addItem(sImageID, sImageSymbol, sImageTitle, sImageName, iIsInclude, sImagePathID) {
    if (tblWorkManShipDigitalHelp == null) return;
    if (WorkManShipDigitalHelp_Mode < 1 && !iIsInclude < 1) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    iRow = WorkManShipDigitalHelp_Records;
    objRow = tblWorkManShipDigitalHelp.insertRow(iRow);
    WorkManShipDigitalHelp_Records++;
    
    objRow.setAttribute("id", "trWorkManShipDigitalHelp_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < WorkManShipDigitalHelp_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - WorkManShipDigitalHelp_Heading_Rows + 1) + ".</span>&nbsp;"
                    + "<input type='hidden' id='hdWorkManShipDigitalHelp_ImageID_" + iRow + "' name='hdWorkManShipDigitalHelp_ImageID_" + iRow + "' value='" + sImageID + "'/>"
                    + "<input type='hidden' id='hdWorkManShipDigitalHelp_ImageName_" + iRow + "' name='hdWorkManShipDigitalHelp_ImageName_" + iRow + "' value='" + sImageName + "'/>"
                    + "<input type='hidden' id='hdWorkManShipDigitalHelp_ImagePath_" + iRow + "' name='hdWorkManShipDigitalHelp_ImagePath_" + iRow + "' value='" + sImagePathID + "'/>";
                break;

            case 1:             // Include
                sHTML = "&nbsp;<input type='checkbox' id='chkWorkManShipDigitalHelp_Include_" + iRow + "' name='chkWorkManShipDigitalHelp_Include_" + iRow + "' "
                    + " value='1' " + (iIsInclude > 0 ? " checked " : " ") + " " + ((WorkManShipDigitalHelp_Mode > 0) ? "" : " disabled ") + " />&nbsp;";
                break;

            case 2:             // Image Symbol
                sHTML = "<a id='ancWorkManShipDigitalHelp_ImageSymbol_" + iRow + "' name='ancWorkManShipDigitalHelp_ImageSymbol_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkWorkManShipDigitalHelp_Include_" + iRow + "') >" + sImageSymbol + "</a>&nbsp;";
                break;

            case 3:             // Image Descr
                sHTML = "<input type='text' id='txtWorkManShipDigitalHelp_ImageTitle_" + iRow + "' name='txtWorkManShipDigitalHelp_ImageTitle_" + iRow + "' "
                    + " readonly value='" + sImageTitle + "' "
                    + " class='InputNoBorder questext2'  style='text-align: left; background-color: transparent' />";
                break;

            case 4:            // Image
                //sHTML = "&nbsp;<img id='imgWorkManShipDigitalHelp_" + iRow + "' name='imgWorkManShipDigitalHelp_" + iRow + "' src='" + jRootPath + "/Community/QRImages/" + sImageName + "' style='width:120px; height:120px; cursor: pointer;' />";
                sHTML = "&nbsp;<img id='imgWorkManShipDigitalHelp_" + iRow + "' name='imgWorkManShipDigitalHelp_" + iRow + "' src='" + jRootPath + "/Helps/DownloadFile.aspx?FileName=Community/QRImages/" + sImageName + "&PathToken=" + sImagePathID + "' style='width:120px; height:120px; cursor: pointer;' />";
                break;

            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 3) ? "95%" : "1%");
        sAlign = ((i == 0) ? "right" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for
    objRow.setAttribute("onclick", "WorkManShipDigitalHelp_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}

function WorkManShipDigitalHelp_SwapRow(i, j) {
    SwapValueByID('hdWorkManShipDigitalHelp_ImageID', '', i, j);
    SwapValueByID('hdWorkManShipDigitalHelp_ImageName', '', i, j);
    SwapValueByID('chkWorkManShipDigitalHelp_Include', 'chk', i, j);
    SwapValueByID('ancWorkManShipDigitalHelp_ImageSymbol', 'html', i, j);
    SwapValueByID('txtWorkManShipDigitalHelp_ImageTitle', '', i, j);
    SwapAttributeByID('imgWorkManShipDigitalHelp', '', 'src', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function WorkManShipDigitalHelp_Save(jCalledFrom) {
    if (WorkManShipDigitalHelp_Records < 1) return true;
    var i, sIds = '', sDs = '';

    for (i = WorkManShipDigitalHelp_Heading_Rows; i < WorkManShipDigitalHelp_Records; i++) {
        if (!GetValueByID('chkWorkManShipDigitalHelp_Include_' + i, 'chk') || IsBlank(GetValueByID('hdWorkManShipDigitalHelp_ImageID_' + i))) continue;
        sIds += ((sIds == '') ? "" : ",") + GetValueByID('hdWorkManShipDigitalHelp_ImageID_' + i);
        sDs += ((sDs == '') ? "" : ",") + "<abbr onclick=javascript:jsOpenImage('" + GetValueByID('hdWorkManShipDigitalHelp_ImageName_' + i) + "','','" + GetValueByID('hdWorkManShipDigitalHelp_ImagePath_' + i) + "') title='" + GetValueByID('txtWorkManShipDigitalHelp_ImageTitle_' + i) + "' style='cursor: pointer;'>" + GetValueByID('ancWorkManShipDigitalHelp_ImageSymbol_' + i, 'html') + "</abbr>";
    }
    if (!IsBlank(WorkManShipDigitalHelp_C1Win)){
        SetParentWindowValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_' + WorkManShipDigitalHelp_ParentIdx, '', sIds);
        SetParentWindowValueByID('spnInspectionReportEntryWorkManShipDefectPoints_DigitalDs_' + WorkManShipDigitalHelp_ParentIdx, 'html', sDs);
    }
    else{
        SetParentValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_' + WorkManShipDigitalHelp_ParentIdx, '', sIds);
        SetParentValueByID('spnInspectionReportEntryWorkManShipDefectPoints_DigitalDs_' + WorkManShipDigitalHelp_ParentIdx, 'html', sDs);
    }
    jsC1Window_Hide(WorkManShipDigitalHelp_C1Win);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function WorkManShipDigitalHelp_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnWorkManShipDigitalHelp_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = WorkManShipDigitalHelp_ListIndex <= WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records;
    }

    oObj = GetObjectByID('btnWorkManShipDigitalHelp_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = WorkManShipDigitalHelp_ListIndex <= WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records;
    }

    oObj = GetObjectByID('btnWorkManShipDigitalHelp_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = WorkManShipDigitalHelp_ListIndex < WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records - 1;
    }

    oObj = GetObjectByID('btnWorkManShipDigitalHelp_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = WorkManShipDigitalHelp_ListIndex < WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records - 1;
    }

    oObj = GetObjectByID('btnWorkManShipDigitalHelp_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = WorkManShipDigitalHelp_ListIndex < WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records;
    }
}

function WorkManShipDigitalHelp_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt;
    // ------- Validate ListIndex --------------------------------------
    if (WorkManShipDigitalHelp_ListIndex < WorkManShipDigitalHelp_Heading_Rows) WorkManShipDigitalHelp_ListIndex = WorkManShipDigitalHelp_Heading_Rows;
    if (WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records) WorkManShipDigitalHelp_ListIndex = WorkManShipDigitalHelp_Records - 1;
    if (WorkManShipDigitalHelp_ListIndex < WorkManShipDigitalHelp_Heading_Rows || WorkManShipDigitalHelp_ListIndex >= WorkManShipDigitalHelp_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(WorkManShipDigitalHelp_ListIndex - WorkManShipDigitalHelp_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + WorkManShipDigitalHelp_Heading_Rows - 1;
        if (sNewIndex < WorkManShipDigitalHelp_Heading_Rows) return;
    } 
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(WorkManShipDigitalHelp_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(WorkManShipDigitalHelp_Records - 1); }
    else // Up or Down
    { sNewIndex = WorkManShipDigitalHelp_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < WorkManShipDigitalHelp_Heading_Rows) sNewIndex = WorkManShipDigitalHelp_Heading_Rows;
    if (sNewIndex >= WorkManShipDigitalHelp_Records) sNewIndex = WorkManShipDigitalHelp_Records - 1;
    if (sNewIndex < WorkManShipDigitalHelp_Heading_Rows || sNewIndex >= WorkManShipDigitalHelp_Records || sNewIndex == WorkManShipDigitalHelp_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < WorkManShipDigitalHelp_ListIndex) {            // Moving Up
        for (i = WorkManShipDigitalHelp_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            WorkManShipDigitalHelp_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = WorkManShipDigitalHelp_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            WorkManShipDigitalHelp_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    WorkManShipDigitalHelp_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkWorkManShipDigitalHelp_Include_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------
}
//-----------------------------------------------------------------------	
// ================================================================================================
	