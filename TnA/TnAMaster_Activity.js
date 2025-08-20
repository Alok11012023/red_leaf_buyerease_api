// ============= Constants ========================================================================
//------ Constants ------//
var tblTnAMaster_Activity = null;
var TnAMaster_Activity_Cols = 0;
var TnAMaster_Activity_Heading_Rows = 0;
var TnAMaster_Activity_Records = 0;

var TnAMaster_Activity_ListIndex = -1;
var TnAMaster_Activity_Mode = 0;
var TnAMaster_Activity_ActivityCalendarType = 0;
var TnAMaster_Activity_ShowCoordination = 0;
var TnAMaster_Activity_ShowSales = 0;
var TnAMaster_Activity_ShowPurchase = 0;
var TnAMaster_Activity_POModeApplicability = '';
var TnAMaster_Activity_TeamCombo = '';
var TnAMaster_Activity_AssoCombo = '';

function TnAMaster_Activity_setVars(iMode, iScreenType, iActivityCalendarType, iShowCoordination, iShowSales, iShowPurchase, sPOModeApplicability, sTeamCombo, sAssoCombo) {
    var sVal, sVal2, sHelpAnchor = '';

    TnAMaster_Activity_Mode = iMode;
    TnAMaster_Activity_ActivityCalendarType = iActivityCalendarType;
    if (TnAMaster_Activity_ActivityCalendarType != 10) {
        TnAMaster_Activity_ShowCoordination = iShowCoordination;
        TnAMaster_Activity_ShowSales = iShowSales;
        TnAMaster_Activity_ShowPurchase = iShowPurchase;
    }
    TnAMaster_Activity_POModeApplicability = sPOModeApplicability;
    TnAMaster_Activity_TeamCombo = sTeamCombo;
    TnAMaster_Activity_AssoCombo = sAssoCombo;

    tblTnAMaster_Activity = GetObjectByID('TnAMaster_Activity_Table');

    TnAMaster_Activity_Cols = 13;

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('" + ((TnAMaster_Activity_ActivityCalendarType == 10) ? "047" : "045") + "') >Activity</a>"
        + "|Not<br />Required<br />for<br />Repeat<br />Orders"
        + "|Days|&nbsp;Responsibility&nbsp;";
    if (TnAMaster_Activity_ShowCoordination + TnAMaster_Activity_ShowSales + TnAMaster_Activity_ShowPurchase > 0) sVal += "|&nbsp;Applicability&nbsp;";

    sVal2 = "&nbsp;Minimum&nbsp;|&nbsp;Maximum&nbsp;|&nbsp;Internal&nbsp;|&nbsp;&nbsp;&nbsp;Associate&nbsp;&nbsp;&nbsp;";
    if (TnAMaster_Activity_ShowCoordination > 0) sVal2 += "|&nbsp;Coordination&nbsp;<br />&nbsp;Orders&nbsp;";
    if (TnAMaster_Activity_ShowSales > 0) sVal2 += "|&nbsp;Sales&nbsp;<br />&nbsp;Orders&nbsp;";
    if (TnAMaster_Activity_ShowPurchase > 0) sVal2 += "|&nbsp;Purchase&nbsp;<br />&nbsp;Orders&nbsp;";

    TnAMaster_Activity_putHeading(sVal, sVal2);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function TnAMaster_Activity_SetIndex(iNewIndex) {
    if (iNewIndex >= TnAMaster_Activity_Records) return;
    if (iNewIndex == TnAMaster_Activity_ListIndex) return;
    TnAMaster_Activity_ListIndex = iNewIndex;
    jsTableSelectRow(tblTnAMaster_Activity, iNewIndex, TnAMaster_Activity_Heading_Rows);
    TnAMaster_Activity_SetShuffleButtons();
    TnAMaster_Activity_ShowSubTnA(iNewIndex);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function TnAMaster_Activity_putHeading(sHeading, sHeading2) {
if (tblTnAMaster_Activity == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    // ------- Put Row 1 -----------------------------------------------
    objRow = tblTnAMaster_Activity.rows[TnAMaster_Activity_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblTnAMaster_Activity.insertRow(TnAMaster_Activity_Records);
        TnAMaster_Activity_Records++;
    }
    TnAMaster_Activity_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0, iCol = 0; i < aCells.length; i++) {
        if (TnAMaster_Activity_ActivityCalendarType == 10 && (i == 2 || i >= 5)) continue;

        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = "<span class='questext2 Bold SmallCaps'>" + aCells[i] + "</span>";
        if (i == 1) objCell.colSpan = ((TnAMaster_Activity_ActivityCalendarType == 10) ? "3" : "4");
        if (i <= 2) objCell.rowSpan = "2";
        else if (i <= 4) objCell.colSpan = "2";
        else { objCell.colSpan = TnAMaster_Activity_ShowCoordination + TnAMaster_Activity_ShowSales + TnAMaster_Activity_ShowPurchase; }

        objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "90%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

    // ------- Put Row 2 -----------------------------------------------
    objRow = tblTnAMaster_Activity.rows[TnAMaster_Activity_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblTnAMaster_Activity.insertRow(TnAMaster_Activity_Records);
        TnAMaster_Activity_Records++;
    }
    TnAMaster_Activity_Heading_Rows++;

    aCells = sHeading2.split("|");

    for (i = 0, iCol = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = "<span class='questext2 Bold'>" + aCells[i] + "</span>";

        objCell.noWrap = "nowrap";
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", "1%");
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

}

function TnAMaster_Activity_addItem(sRowID, sActivityID, sActivityID1, sActivityDescr, iActivityTypeID, sActivityTypeDescr, iActivityStage, sActivityStageDescr, sSubActString,
    iNotRequiredForRepeatOrders, iDaysMin, iDaysMax, sResponsibilityID, iJointResponsibilityID, iRqdForCoordinationOrder, iRqdForSalesOrder, iRqdForPurchaseOrder, iSelected) {
if (tblTnAMaster_Activity == null) return;

    var i, iCol, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    
    iRow = TnAMaster_Activity_Records;
    objRow = tblTnAMaster_Activity.insertRow(iRow);
    TnAMaster_Activity_Records++;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID))
        sRowID = 'New_' + iRow;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0, iCol = 0; i < TnAMaster_Activity_Cols; i++) {
        if ((i == 3 && TnAMaster_Activity_ActivityCalendarType == 10)
                || (i == 5 && TnAMaster_Activity_ActivityCalendarType == 10)
                || (i == 10 && TnAMaster_Activity_ShowCoordination < 1)
                || (i == 11 && TnAMaster_Activity_ShowSales < 1)
                || (i == 12 && TnAMaster_Activity_ShowPurchase < 1)
            ) continue;

        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - TnAMaster_Activity_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityID_" + iRow + "' name='hdTnAMaster_Activity_ActivityID_" + iRow + "' value='" + sActivityID + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityID1_" + iRow + "' name='hdTnAMaster_Activity_ActivityID1_" + iRow + "' value='" + sActivityID1 + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityDescr_" + iRow + "' name='hdTnAMaster_Activity_ActivityTypeDescr_" + iRow + "' value='" + sActivityDescr + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityTypeID_" + iRow + "' name='hdTnAMaster_Activity_ActivityTypeID_" + iRow + "' value='" + iActivityTypeID + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityTypeDescr_" + iRow + "' name='hdTnAMaster_Activity_ActivityTypeDescr_" + iRow + "' value='" + sActivityTypeDescr + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityStage_" + iRow + "' name='hdTnAMaster_Activity_ActivityStage_" + iRow + "' value='" + iActivityStage + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_ActivityStageDescr_" + iRow + "' name='hdTnAMaster_Activity_ActivityStageDescr_" + iRow + "' value='" + sActivityStageDescr + "' />"
                    + "<input type='hidden' id='hdTnAMaster_Activity_RowID_" + iRow + "' name='hdTnAMaster_Activity_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkTnAMaster_Activity_Include_" + iRow + "' name='chkTnAMaster_Activity_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (TnAMaster_Activity_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Activity Descr
                sHTML = "<a id='ancTnAMaster_Activity_ActivityDescr_" + iRow + "' name='ancTnAMaster_Activity_ActivityDescr_" + iRow + "' "
                    + " class='questext2' " + (TnAMaster_Activity_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkTnAMaster_Activity_Include_" + iRow + "') >" + sActivityDescr + "</a>&nbsp;";
                sHTML += "<span id='spnTnAMaster_Activity_SubActivity_" + iRow + "' name='spnTnAMaster_Activity_SubActivity_" + iRow + "' >"
                    + TnAMaster_SubActivity_GetHTML(sActivityID, iRow, sSubActString, iRqdForCoordinationOrder, iRqdForSalesOrder, iRqdForPurchaseOrder)
                    + "</span>";
                break;
            case 3:             // Activity Stage Descr
                sHTML = "<span id='spnTnAMaster_Activity_ActivityStageDescr_" + iRow + "' name='spnTnAMaster_Activity_ActivityStageDescr_" + iRow + "' "
                    + " class='questext2'>" + sActivityStageDescr + "</span>&nbsp;";
                break;
            case 4:             // Activity Type Descr
                sHTML = "<span id='spnTnAMaster_Activity_ActivityTypeDescr_" + iRow + "' name='spnTnAMaster_Activity_ActivityTypeDescr_" + iRow + "' "
                    + " class='questext2'>" + sActivityTypeDescr + "</span>&nbsp;";
                break;

            case 5:             // Not Required For Repeat Orders
                sHTML = "<input type='checkbox' id='chkTnAMaster_Activity_NotRequiredForRepeatOrders_" + iRow + "' name='chkTnAMaster_Activity_NotRequiredForRepeatOrders_" + iRow + "' "
                    + " value='1' " + ((iNotRequiredForRepeatOrders > 0) ? " checked " : "") + " " + (TnAMaster_Activity_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 6:             // Days (Minimum]
                sHTML = "<input type='text' name='txtTnAMaster_Activity_DaysMin_" + iRow + "' id='txtTnAMaster_Activity_DaysMin_" + iRow + "' "
                    + " value='" + iDaysMin + "'  maxlength='6' " + (TnAMaster_Activity_Mode > 0 ? " checkInteger(this,0) " : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:100%;text-align:center;background-Color: transparent;' />";
                break;

            case 7:             // Days (Maximum]
                sHTML = "<input type='text' name='txtTnAMaster_Activity_DaysMax_" + iRow + "' id='txtTnAMaster_Activity_DaysMax_" + iRow + "' "
                    + " value='" + iDaysMax + "'  maxlength='6' " + (TnAMaster_Activity_Mode > 0 ? " checkInteger(this,0) " : " readonly ") + " "
                    + " class='InputNoBorder questext2' style='width:100%;text-align:center;background-Color: transparent;' />";
                break;

            case 8:             // Responsibility
                sHTML = jsBuildComboString("cboTnAMaster_Activity_Responsibility_" + iRow + "", TnAMaster_Activity_TeamCombo, sResponsibilityID, TnAMaster_Activity_Mode, "120px", true, "");
                break;

            case 9:             // Joint Responsibility
                sHTML = jsBuildComboString("cboTnAMaster_Activity_JointResponsibility_" + iRow + "", TnAMaster_Activity_AssoCombo, iJointResponsibilityID, TnAMaster_Activity_Mode, "100%", true, "");
                break;

            case 10:             // Required For Coordination Orders
                sHTML = "<input type='checkbox' id='chkTnAMaster_Activity_RqdForCoordinationOrder_" + iRow + "' name='chkTnAMaster_Activity_RqdForCoordinationOrder_" + iRow + "' "
                    + " value='1' " + ((iRqdForCoordinationOrder > 0) ? " checked " : "") + " "
                    + " " + (TnAMaster_Activity_Mode > 0 ? " onclick=TnAMaster_Activity_HideSubTnA(" + iRow + ") " : " disabled ") + " />";
                break;

            case 11:             // Required For Sales Orders
                sHTML = "<input type='checkbox' id='chkTnAMaster_Activity_RqdForSalesOrder_" + iRow + "' name='chkTnAMaster_Activity_RqdForSalesOrder_" + iRow + "' "
                    + " value='1' " + ((iRqdForSalesOrder > 0) ? " checked " : "") + "  "
                    + " " + (TnAMaster_Activity_Mode > 0 ? " onclick=TnAMaster_Activity_HideSubTnA(" + iRow + ") " : " disabled ") + " />";
                break;

            case 12:             // Required For Purchase Orders
                sHTML = "<input type='checkbox' id='chkTnAMaster_Activity_RqdForPurchaseOrder_" + iRow + "' name='chkTnAMaster_Activity_RqdForPurchaseOrder_" + iRow + "' "
                    + " value='1' " + ((iRqdForPurchaseOrder > 0) ? " checked " : "") + "  "
                    + " " + (TnAMaster_Activity_Mode > 0 ? " onclick=TnAMaster_Activity_HideSubTnA(" + iRow + ") " : " disabled ") + " />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        if (i != 2 && i != 4) objCell.noWrap = "nowrap";
        iWidth = ((i == 2) ? "90%" : "1%");
        sAlign = ((i <= 1) ? "right" : ((i <= 4) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "TnAMaster_Activity_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function TnAMaster_Activity_SwapRow(i, j) {
    SwapValueByID('hdTnAMaster_Activity_RowID', '', i, j);
    SwapValueByID('ancTnAMaster_Activity_ActivityDescr', 'html', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityDescr', '', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityID', '', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityID1', '', i, j);
    SwapValueByID('chkTnAMaster_Activity_Include', 'chk', i, j);

    SwapValueByID('spnTnAMaster_Activity_SubActivity', 'html', i, j);

    SwapValueByID('spnTnAMaster_Activity_ActivityTypeDescr', 'html', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityTypeDescr', '', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityTypeID', '', i, j);

    SwapValueByID('spnTnAMaster_Activity_ActivityStageDescr_', 'html', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityStageDescr', '', i, j);
    SwapValueByID('hdTnAMaster_Activity_ActivityStage', '', i, j);

    SwapValueByID('chkTnAMaster_Activity_NotRequiredForRepeatOrders', 'chk', i, j);

    SwapValueByID('txtTnAMaster_Activity_DaysMin', '', i, j);
    SwapValueByID('txtTnAMaster_Activity_DaysMax', '', i, j);

    SwapValueByID('cboTnAMaster_Activity_Responsibility', '', i, j);
    SwapValueByID('cboTnAMaster_Activity_JointResponsibility', '', i, j);

    SwapValueByID('chkTnAMaster_Activity_RqdForCoordinationOrder', 'chk', i, j);
    SwapValueByID('chkTnAMaster_Activity_RqdForSalesOrder', 'chk', i, j);
    SwapValueByID('chkTnAMaster_Activity_RqdForPurchaseOrder', 'chk', i, j);

}
function TnAMaster_Activity_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnTnAMaster_Activity_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = TnAMaster_Activity_ListIndex <= TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records;
    }

    oObj = GetObjectByID('btnTnAMaster_Activity_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = TnAMaster_Activity_ListIndex <= TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records;
    }

    oObj = GetObjectByID('btnTnAMaster_Activity_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = TnAMaster_Activity_ListIndex < TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records - 1;
    }

    oObj = GetObjectByID('btnTnAMaster_Activity_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = TnAMaster_Activity_ListIndex < TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records - 1;
    }

    oObj = GetObjectByID('btnTnAMaster_Activity_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = TnAMaster_Activity_ListIndex < TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records;
    }
}
function TnAMaster_Activity_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt, sVal;
    // ------- Validate ListIndex --------------------------------------
    if (TnAMaster_Activity_ListIndex < TnAMaster_Activity_Heading_Rows) TnAMaster_Activity_ListIndex = TnAMaster_Activity_Heading_Rows;
    if (TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records) TnAMaster_Activity_ListIndex = TnAMaster_Activity_Records - 1;
    if (TnAMaster_Activity_ListIndex < TnAMaster_Activity_Heading_Rows || TnAMaster_Activity_ListIndex >= TnAMaster_Activity_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(TnAMaster_Activity_ListIndex - TnAMaster_Activity_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + TnAMaster_Activity_Heading_Rows - 1;
        if (sNewIndex < TnAMaster_Activity_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(TnAMaster_Activity_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(TnAMaster_Activity_Records - 1); }
    else // Up or Down
    { sNewIndex = TnAMaster_Activity_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < TnAMaster_Activity_Heading_Rows) sNewIndex = TnAMaster_Activity_Heading_Rows;
    if (sNewIndex >= TnAMaster_Activity_Records) sNewIndex = TnAMaster_Activity_Records - 1;
    if (sNewIndex < TnAMaster_Activity_Heading_Rows || sNewIndex >= TnAMaster_Activity_Records || sNewIndex == TnAMaster_Activity_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < TnAMaster_Activity_ListIndex) {            // Moving Up
        for (i = TnAMaster_Activity_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            TnAMaster_Activity_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = TnAMaster_Activity_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            TnAMaster_Activity_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    TnAMaster_Activity_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkTnAMaster_Activity_Day_0_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================

// ============= Add An Activity Row ==============================================================
function TnAMaster_Activity_OpenActivityHelp() {
    if (TnAMaster_Activity_Mode < 1) return;

    jsOpenHelp((TnAMaster_Activity_ActivityCalendarType == 10 ? "435" : "228"), 
        'hdTnAMaster_Activity_AddRowDs', 'hdTnAMaster_Activity_AddRowID', 'btnTnAMaster_Activity_AddRow', '', -1, 6);
}

function TnAMaster_Activity_HelpSelected() {
    var i, oTxt, sActID, sActDescr, strIDs, arrIDs;

    sActDescr = GetValueByID('hdTnAMaster_Activity_AddRowDs');
    strIDs = GetValueByID('hdTnAMaster_Activity_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdTnAMaster_Activity_AddRowID', '', ''); SetValueByID('hdTnAMaster_Activity_AddRowDs', '', '');

    arrIDs = strIDs.split("|");
    sActID = arrIDs[0]; 

    // --- Check If Duplicate --------------
    for (i = TnAMaster_Activity_Heading_Rows; i < TnAMaster_Activity_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdTnAMaster_Activity_ActivityID_' + i) == sActID) {
            TnAMaster_Activity_SetIndex(i);
            SetValueByID('chkTnAMaster_Activity_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Fetch Values --------------------
    var sActID1 = '', iActTypeID = 0, sActTypeDescr = '', iActStage = 0, sActStageDescr = '', sSubActString = '',
        iNotRequiredForRepeatOrders = 0, iDays = 0, sResponsibilityID = '', iJointResponsibilityID = 0, 
        iRqdForCoordinationOrder = 0, iRqdForSalesOrder = 0, iRqdForPurchaseOrder = 0;

    if (arrIDs.length > 1) iDays = getInteger(arrIDs[1]);
    if (arrIDs.length > 2) iActTypeID = getInteger(arrIDs[2]);
    if (arrIDs.length > 3) sResponsibilityID = allTrim(arrIDs[3]);
    if (arrIDs.length > 4) iNotRequiredForRepeatOrders = getInteger(arrIDs[4]);
    // if (arrIDs.length > 5) iRetentionMonth = getInteger(arrIDs[5]);
    if (arrIDs.length > 6) iJointResponsibilityID = getInteger(arrIDs[6]);
    if (arrIDs.length > 7) iActStage = getInteger(arrIDs[7]);
    if (arrIDs.length > 8) sActStageDescr = allTrim(arrIDs[8]);

    sActTypeDescr = '';sSubActString = '';
    if (TnAMaster_Activity_ActivityCalendarType != 10) {
        iRqdForCoordinationOrder = getInteger(TnAMaster_Activity_POModeApplicability.substring(0, 1));
        if(iActTypeID != 4 && iActTypeID != 8) iRqdForSalesOrder = getInteger(TnAMaster_Activity_POModeApplicability.substring(1, 2));
        iRqdForPurchaseOrder = getInteger(TnAMaster_Activity_POModeApplicability.substring(2, 3));
    }
    if (AjaxObj != null) sSubActString = AjaxObj.GetSubActivity(iActTypeID, TnAMaster_Activity_POModeApplicability).value;
    sSubActString = SetDefault(sSubActString, '');

    // --- Insert Row ----------------------
    TnAMaster_Activity_addItem('', sActID, sActID1, sActDescr, iActTypeID, sActTypeDescr, iActStage, sActStageDescr, sSubActString,
        iNotRequiredForRepeatOrders, iDays, iDays, sResponsibilityID, iJointResponsibilityID, 
        iRqdForCoordinationOrder, iRqdForSalesOrder, iRqdForPurchaseOrder, 1);

     // --- Focus on New Row ----------------
    TnAMaster_Activity_SetIndex(TnAMaster_Activity_Records - 1);
    //    oTxt = GetObjectByID('txtTnAMaster_Activity_UserName_' + (getInteger(TnAMaster_Activity_Records) - 1));
    //    if (oTxt != null) oTxt.focus();
}
// ================================================================================================


// ============= Work on Sub TnA ==================================================================
// ------- Show Sub TnA On List Index ------------------------------
function TnAMaster_Activity_ShowSubTnA(jIndex) {
    var i;
    for (i = TnAMaster_Activity_Heading_Rows; i < TnAMaster_Activity_Records; i++) {
        SetAttributeByID('spnTnAMaster_Activity_SubActivity_' + i, 'html', 'display', ((i == getInteger(jIndex)) ? '' : 'none'));
    }
}
// -----------------------------------------------------------------

// ------- Hide Part of Sub TnA ------------------------------------
function TnAMaster_Activity_HideSubTnA(iRow) {
    var sActID = GetValueByID('hdTnAMaster_Activity_ActivityID_' + iRow);
    if (IsBlank(sActID)) return;
    
    var bCoordinationChecked = GetValueByID('chkTnAMaster_Activity_RqdForCoordinationOrder_' + iRow, 'chk');
    var bSaleChecked = GetValueByID('chkTnAMaster_Activity_RqdForSalesOrder_' + iRow, 'chk');
    var bPurchaseChecked = GetValueByID('chkTnAMaster_Activity_RqdForPurchaseOrder_' + iRow, 'chk');

    var iCoordinationShow = bCoordinationChecked || (!bSaleChecked && !bPurchaseChecked);
    var iSaleShow = bSaleChecked || (!bCoordinationChecked && !bPurchaseChecked);
    var iPurchaseShow = bPurchaseChecked || (!bCoordinationChecked && !bSaleChecked);

    TnAMaster_Activity_HideSubActivitySet(sActID, 'C', iCoordinationShow);
    TnAMaster_Activity_HideSubActivitySet(sActID, 'S', iSaleShow);
    TnAMaster_Activity_HideSubActivitySet(sActID, 'P', iPurchaseShow);
}
// -----------------------------------------------------------------

// ------- Hide One Set --------------------------------------------
function TnAMaster_Activity_HideSubActivitySet(sActID, jSaSetID, jSaShow) {
    var sTreeID, iLength;

    sTreeID = "RowSubAct_" + sActID + "_" + jSaSetID;
    iLength = getInteger(GetValueByID('hd' + sTreeID + '_Length'));
    SetDisplayStyleByID('ex' + sTreeID + '', iLength, jSaShow);

    SetDisplayStyleByID("exHdrSubAct_" + sActID + "_" + jSaSetID, 0, jSaShow);
}
// -----------------------------------------------------------------

// ------- Display Sub TnA -----------------------------------------
function TnAMaster_SubActivity_GetHTML(sActID, jRow, sSubActString, iCoordination, iSales, iPurchase) {
    if (sSubActString == '') return '';
    var ss, sr, ssBM = 'A', ssBMChar = 'A', SSAStr = '', sSubHTML = '', ssRow, ssRowVal, jSSaShow, jMode;

    jMode = 0; // jMode = TnAMaster_Activity_Mode;

    ssRow = sSubActString.split("|");

    sSubHTML += "<table id='TnAMaster_SubActivity_Table_" + sActID + "' name='TnAMaster_SubActivity_Table_" + sActID + "' "
        + "cellspacing='0' cellpadding='1' width='95%' border='0'>";

    ss = 0;
    while (ss < ssRow.length) {
        ssRowVal = ssRow[ss].split("~");
        if (ssRowVal.length < 5) { ss++; continue; }
        ssBM = ssRowVal[2]; ssBMChar = ((ssBM.charCodeAt(0) - ssBMChar.charCodeAt(0) > 1) ? ssBM : ssBMChar);

        // ------- Display Heading ----------
        switch (ssBM) {
            case 'P': SSAStr = "Purchase";
                jSSaShow = iPurchase > 0 || (iCoordination + iSales) < 1;
                break;
            case 'S': SSAStr = "Sales";
                jSSaShow = iSales > 0 || (iCoordination + iPurchase) < 1;
                break;
            default: SSAStr = "Coordination";
                jSSaShow = iCoordination > 0 || (iSales + iPurchase) < 1;
        }

        sSubHTML += "<tr id='exHdrSubAct_" + sActID + "_" + ssBMChar + "' name='exHdrSubAct_" + sActID + "_" + ssBMChar + "' style='display: " + (jSSaShow ? "" : "none") + "' >";
        sSubHTML += "<td nowrap width='1%' align='left' valign='middle' class='silver BorderLeft BorderTop'>";
        sSubHTML += "<img style='cursor: pointer' onclick=ShowTreeByID('RowSubAct_" + sActID + "_" + ssBMChar + "') "
                    + " alt='' src='../sysImages/minus.gif' name='exImgRowSubAct_" + sActID + "_" + ssBMChar + "' id='exImgRowSubAct_" + sActID + "_" + ssBMChar + "' />";
        sSubHTML += "</td>";
        sSubHTML += "<td nowrap colspan='3' align='left' valign='middle' class='silver BorderRight BorderTop'>";
        sSubHTML += "&nbsp;<a class='questions Bold' href=javascript:ShowTreeByID('RowSubAct_" + sActID + "_" + ssBMChar + "')>";
        sSubHTML += SSAStr + "</a></td>";
        sSubHTML += "</tr>";
        // ----------------------------------

        sr = 0;
        while (ss < ssRow.length) {
            ssRowVal = ssRow[ss].split("~");
            if (ssRowVal.length < 5) { ss++; continue; }
            if (Math.abs(ssRowVal[2].charCodeAt(0) - ssBM.charCodeAt(0)) > 1) break;
            ssBM = ssRowVal[2]; ssBMChar = ((ssBM.charCodeAt(0) - ssBMChar.charCodeAt(0) > 1) ? ssBM : ssBMChar);

            sSubHTML += "<tr id='exRowSubAct_" + sActID + "_" + ssBMChar + "_" + sr + "' name='exRowSubAct_" + sActID + "_" + ssBMChar + "_" + sr + "' style='display: " + (jSSaShow ? "" : "none") + "' >";
            sSubHTML += "<td nowrap width='1%' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>";
            sSubHTML += "<input type=hidden name='hdSubActRowID_" + sActID + "_" + ss + "' id='hdSubActRowID_" + sActID + "_" + ss + "' value='" + ssRowVal[0] + "' />"
	        + "<input type=hidden name='hdSubActID_" + sActID + "_" + ss + "' id='hdSubActID_" + sActID + "_" + ss + "' value='" + ssRowVal[3] + "' />";
            sSubHTML += '' + (sr + 1) + "</td>";

            sSubHTML += "<td nowrap width='97%' align='left' valign='middle' class='BorderRight BorderTop questext2'>";
            sSubHTML += "<input type='text' name='txtSubActDs_" + sActID + "_" + ss + "' id='txtSubActDs_" + sActID + "_" + ss + "' "
	                    + " " + ((jMode > 0) ? "" : " readonly ") + " "
	                    + " value='" + ssRowVal[1] + "' maxlength=50 class='InputNoBorder questext2' style='width:100%; background-Color: transparent' />";
            sSubHTML += "</td>";

            sSubHTML += "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>";
            sSubHTML += "<input type='text' name='txtSubActDays_" + sActID + "_" + ss + "' id='txtSubActDays_" + sActID + "_" + ss + "' "
                        + " " + ((jMode > 0) ? " onblur='checkInteger(this,0)' " : " readonly ") + " "
                        + " value='" + ssRowVal[4] + "' maxlength='4' class='InputNoBorder questext2' "
			            + " style='width:20px; background-Color: transparent; text-align: center' />";
            sSubHTML += "</td>";

            sSubHTML += "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>";
            sSubHTML += jsBuildComboString("cboSubActAssoType_" + sActID + "_" + ss + "", TnAMaster_Activity_AssoCombo, getInteger(ssRowVal[5]), jMode, "80px", true, "");
            sSubHTML += "</td>";
            sSubHTML += "</tr>";

            ss++; sr++;
        }
        sSubHTML += "<input type=hidden name='hdRowSubAct_" + sActID + "_" + ssBMChar + "_Length' id='hdRowSubAct_" + sActID + "_" + ssBMChar + "_Length' value='" + sr + "' />";
    }
    sSubHTML += "<tr>";
    sSubHTML += "<td colspan='4' class='BorderTopSilver FourPx'>";
    sSubHTML += "<input type=hidden name='hdSubAct_" + sActID + "_Length' id='hdSubAct_" + sActID + "_Length' value='" + ssRow.length + "' />";
    sSubHTML += "&nbsp;</td>";
    sSubHTML += "</tr>";
    sSubHTML += "</table>";

    return sSubHTML;
}
// -----------------------------------------------------------------

// ------- Save Sub TnA --------------------------------------------
function TnAMaster_Activity_SaveSubTnA(sActID) {
    var j, jLength, sSub = '', strFldSep = "~";

    jLength = getInteger(GetValueByID("hdSubAct_" + sActID + "_Length"));

    for (j = 0; j < jLength; j++) {
        sSub += (IsBlank(sSub) ? "" : "#")
		    + j + strFldSep + GetValueByID('hdSubActRowID_' + sActID + '_' + j + '')
		    + strFldSep + GetValueByID('hdSubActID_' + sActID + '_' + j + '')
		    + strFldSep + GetValueByID('txtSubActDs_' + sActID + '_' + j + '')
		    + strFldSep + GetValueByID('txtSubActDays_' + sActID + '_' + j + '')
		    + strFldSep + GetValueByID('cboSubActAssoType_' + sActID + '_' + j + '');
    }
    return sSub;
}
// -----------------------------------------------------------------
// ================================================================================================

// ============= Save =============================================================================
function TnAMaster_Activity_Save() {
    var i, iTotal = 0, iCalendarDays = 0, str = '', sMsg = '', strFldSep = "!~|", sActKey = '', sActKeys = 'blank', sActID, sActID1, sActDs;

    iCalendarDays = getInteger(GetValueByID('txtCDays'));

    for (i = TnAMaster_Activity_Heading_Rows; i < TnAMaster_Activity_Records; i++) {
        sActID = GetValueByID('hdTnAMaster_Activity_ActivityID_' + i);
        sActID1 = GetValueByID('hdTnAMaster_Activity_ActivityID1_' + i);
        sActDs = GetValueByID('hdTnAMaster_Activity_ActivityDescr_' + i);

        if (GetValueByID('chkTnAMaster_Activity_Include_' + i, 'chk')) {
            if (!IsBlank(sActID) || !IsBlank(sActID1)) iTotal += 1;

            sMsg = '';

            // Validate Days
            if (IsBlank(sMsg) && getInteger(GetValueByID('txtTnAMaster_Activity_DaysMin_' + i)) > getInteger(GetValueByID('txtTnAMaster_Activity_DaysMax_' + i))) 
            { sMsg = "Maxmimum Day(s) should be greater then Minimum Day(s).";}

            // Validate Days with Calendar Days
            if (IsBlank(sMsg) && getInteger(GetValueByID('hdTnAMaster_Activity_ActivityStage_' + i)) < 1 
                && getInteger(GetValueByID('txtTnAMaster_Activity_DaysMax_' + i)) > iCalendarDays) 
            { sMsg = "Calender Days Should not be less then the Activities' Maxmimum Required Days!!"; }

            // Validate Duplicacy
            sActKey = '|' + sActID + '~' + sActID1 + '|';
            if (IsBlank(sMsg) && sActKeys.indexOf(sActKey) > 0)
            { sMsg = sActDs + " is duplicate"; }
            sActKeys += sActKey;

            if (!IsBlank(sMsg)) {
                TnAMaster_Activity_SetIndex(i);
                alert(sMsg + "\n\nCannot Save Activity Template.");
                SetAttributeByID('txtTnAMaster_Activity_DaysMin_' + i, '', 'focus', '');
                return false;
            }

        }

        str += (IsBlank(str) ? "" : "|~!")
		    + i + strFldSep + GetValueByID('hdTnAMaster_Activity_RowID_' + i)
		    + strFldSep + sActID + strFldSep + sActID1 + strFldSep + sActDs
		    + strFldSep + GetValueByID('chkTnAMaster_Activity_Include_' + i, 'nchk')
		    + strFldSep + GetValueByID('hdTnAMaster_Activity_ActivityTypeID_' + i)
		    + strFldSep + GetValueByID('hdTnAMaster_Activity_ActivityDescr_' + i)
		    + strFldSep + GetValueByID('hdTnAMaster_Activity_ActivityStage_' + i)
		    + strFldSep + GetValueByID('hdTnAMaster_Activity_ActivityStageDescr_' + i)
		    + strFldSep + GetValueByID('chkTnAMaster_Activity_NotRequiredForRepeatOrders_' + i, 'nchk')
		    + strFldSep + GetValueByID('txtTnAMaster_Activity_DaysMin_' + i)
		    + strFldSep + GetValueByID('txtTnAMaster_Activity_DaysMax_' + i)
		    + strFldSep + GetValueByID('cboTnAMaster_Activity_Responsibility_' + i)
		    + strFldSep + GetValueByID('cboTnAMaster_Activity_JointResponsibility_' + i)
		    + strFldSep + GetValueByID('chkTnAMaster_Activity_RqdForCoordinationOrder_' + i, 'nchk')
		    + strFldSep + GetValueByID('chkTnAMaster_Activity_RqdForSalesOrder_' + i, 'nchk')
		    + strFldSep + GetValueByID('chkTnAMaster_Activity_RqdForPurchaseOrder_' + i, 'nchk');

        str += strFldSep + TnAMaster_Activity_SaveSubTnA(sActID);
    }

    if (iTotal < 1) {
        alert("Please select at least an Activity.");
        return false;
    }

    SetValueByID('hdTnAMaster_Activity_Save', '', str);
    return true;
}
// ================================================================================================
