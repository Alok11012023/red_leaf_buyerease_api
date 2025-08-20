// ============= Constants ========================================================================
//------ Constants ------//
var tblTnACalendar = null;
var TnACalendar_Cols = 0;
var TnACalendar_Heading_Rows = 0;
var TnACalendar_Records = 0;

var TnACalendar_ListIndex = -1;
var TnACalendar_POItemDtlRowID = '';
var TnACalendar_POTypeID = '';
var TnACalendar_TnATypeID = 0;

var TnACalendar_DeliveryTargetCaption = '';
var TnACalendar_DeliveryTargetLimit = '';
var TnACalendar_TnAEndDt = '';

var TnACalendar_TnAOwner = 0;
var TnACalendar_CanTarget = 0;
var TnACalendar_CanActual = 0;
var TnACalendar_CanActualSys = 0;
var TnACalendar_UserType = 0;
var TnACalendar_CanViewLog = 0;
var TnACalendar_TnAMinDays = -1;
var TnACalendar_TnAMaxDays = -1;
var TnACalendar_TeamCombo = '';
var TnACalendar_TeamMemberCombo = '';
var TnACalendar_AssoCombo = '';
var TnACalendar_MaintainTargetRevisionLog = 0;
var TnACalendar_OptionID = '';

function TnACalendar_setVars(sOptionID, iScreenType, iUserType, iMaintainTargetRevisionLog, iCanViewLog, iTnAOwner, 
        iCanTarget, iCanActual, iCanActualSys, iTnAMinDays, iTnAMaxDays, sTeamCombo, sTeamMemberCombo, sAssoCombo,
        sDeliveryTargetCaption, dtDeliveryTargetLimit, dtTnAEndDt, iTnATypeID, sPOItemDtlRowID, sPOTypeID) 
 {
    var sVal;
    TnACalendar_OptionID = sOptionID;
    TnACalendar_UserType = iUserType;

    TnACalendar_MaintainTargetRevisionLog = iMaintainTargetRevisionLog;
    TnACalendar_CanViewLog = iCanViewLog;
    TnACalendar_TnAOwner = iTnAOwner;
    TnACalendar_CanTarget = iCanTarget;
    TnACalendar_CanActual = iCanActual;
    TnACalendar_CanActualSys = iCanActualSys;
    TnACalendar_TnAMinDays = iTnAMinDays;
    TnACalendar_TnAMaxDays = iTnAMaxDays;

    TnACalendar_TeamCombo = sTeamCombo;
    TnACalendar_TeamMemberCombo = sTeamMemberCombo;
    TnACalendar_AssoCombo = sAssoCombo;

    TnACalendar_TnATypeID = iTnATypeID;
    
    TnACalendar_DeliveryTargetCaption = sDeliveryTargetCaption;
    TnACalendar_DeliveryTargetLimit = dtDeliveryTargetLimit;
    TnACalendar_TnAEndDt = dtTnAEndDt;
    TnACalendar_POItemDtlRowID = sPOItemDtlRowID;
    TnACalendar_POTypeID = sPOTypeID;

    tblTnACalendar = GetObjectByID('TnACalendar_Table');
    
    // ------- Put Heading ---------------------------------------------
    TnACalendar_Cols = 12;

    sVal = "&nbsp;"
        + "|<input type='checkbox' name='chkTnACalendar_IncludeAll' id='chkTnACalendar_IncludeAll' value='1' onclick=SetArrayValueByID('chkTnACalendar_Include','chk',this.checked,TnACalendar_Records,true) style='visibility:hidden' />"
        + "|&nbsp;<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('045') >Activity</a>&nbsp;"
        + "|&nbsp;Initial&nbsp;<br />&nbsp;Target&nbsp;|&nbsp;Target&nbsp;<br />Date|&nbsp;Actual&nbsp;<br />Date"
        + "|&nbsp;Responsibility&nbsp;|Joint|&nbsp;&nbsp;Remarks&nbsp;&nbsp;";
    TnACalendar_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function TnACalendar_SetIndex(iNewIndex) {
    if (iNewIndex == TnACalendar_ListIndex) return;
    TnACalendar_ListIndex = iNewIndex;
    jsTableSelectRow(tblTnACalendar, iNewIndex, TnACalendar_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
// --- Column Headings ------------------------------------------------------------------
function TnACalendar_putHeading(sHeading) {
    if (tblTnACalendar == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

	jsTableClearRows(objRow);

	objRow = tblTnACalendar.rows[0];
	if (objRow == undefined) {
	    objRow = tblTnACalendar.insertRow(TnACalendar_Records);
	    TnACalendar_Records++;
	}
	TnACalendar_Heading_Rows++;

	aCells = sHeading.split("|");

	for (i = 0, iCol = 0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = "<span class='NinePX Bold'>" + aCells[i] + "</span>";
        if (i == 2) objCell.colSpan = "2";
        else if (i == 8) objCell.colSpan = "3";

		iWidth = ((i == 2 || i == 8) ? "30%" : "1%");

		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
// --------------------------------------------------------------------------------------

// --- Add Item Row ---------------------------------------------------------------------
function TnACalendar_addItem(iRowType, sTnAID, sActivityDescr, sActivityID, iActivityType, iCommonActivity, iActivityStage, sActivityStageDescr, iSelected, iResubmit, 
        dSysEstimatedDt, dEstimatedDt, dPlanDt, dActualDt, dStartSysEstimated, dStartEstimatedDt, dStartActualDt, iActivityDays, 
        dOriginalEstimatedDt, dOriginalStartEstimatedDt, sIsHoliday, sStartIsHoliday, sPlanIsHoliday, sSubTeamID, sSubTeamMemberID, iJointID, sRemarks,
        dTestValidUpto, iTestValid, iCheckListCount, iCommentCount, iUnreadComment, iEnclCount,
        dReqdQty, dProdQty, dProdCapacity, dProdTimeProjections, sActivityHistory, sUnitDs, 
        iEstimatedDtRevisionReason, sEstimatedDtRevisionRemarks,
        sItemTypeID, sItemTypeDescr, sCategoryID, sCategoryDescr, sMaterialID, sMaterialDescr, 
        sSubActivityDescr, sSubActivityID, dSubActEstimatedDt, sSubActivityNextAction, dSubActActualDt, sSubActivityNextActionRemarks, sSubActivityNextActionDs, iSubActivityDeleteLastAction,
        sTargetRevisionLogString, sSubActLogString, sSubActivityActionString, iCanLastSubAct, iCanNextSubAct, iMyActivity, iMachineQty, iAssoMachineCount, iAddOn, sAddOnText) 
{

    if (tblTnACalendar == null) return;
    
    var i, iCol, iRow, sRowID, iVal, sVal, sVal1, sVal2, sHTML, sAlign, iWidth, objRow, objCell, iCanTarget = 0, iCanActual = 0;

    var butup, bShow, bAny, bCan, sFld = '', aCells, aComps, arrOpt, arrOptCol, j, iOpt;

    iRow = TnACalendar_Records;
    objRow = tblTnACalendar.insertRow(iRow);
    TnACalendar_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sTnAID == undefined || sTnAID == null) sTnAID = "";
    sRowID = sTnAID; if (IsBlank(sRowID)) sRowID = 'New_' + iRow;

    iCanTarget = ((TnACalendar_TnAOwner > 0) ? 1 : TnACalendar_CanTarget);
    iCanActual = TnACalendar_CanActual; //  ((sActivityID.substring(0, 3) == 'SYS') ? TnACalendar_CanActualSys : TnACalendar_CanActual);

    sFld = allTrim(sActivityID) + allTrim(sMaterialID);

    for (i = 0, iCol = 0; i < TnACalendar_Cols; i++) {
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - TnACalendar_Heading_Rows + 1) + ".&nbsp;"
				    + "<input type='hidden' id='hdTnACalendar_ActivityDescr_" + iRow + "' name='hdTnACalendar_ActivityDescr_" + iRow + "' value='" + sActivityDescr + "' />"
				    + "<input type='hidden' id='hdTnACalendar_ActivityID_" + iRow + "' name='hdTnACalendar_ActivityID_" + iRow + "' value='" + sActivityID + "' />"
				    + "<input type='hidden' id='hdTnACalendar_ActivityType_" + iRow + "' name='hdTnACalendar_ActivityType_" + iRow + "' value='" + iActivityType + "' />"
                    + "<input type='hidden' id='hdTnACalendar_CommonActivity_" + iRow + "' name='hdTnACalendar_CommonActivity_" + iRow + "' value='" + iCommonActivity + "' />"
				    + "<input type='hidden' id='hdTnACalendar_ActivityStage_" + iRow + "' name='hdTnACalendar_ActivityStage_" + iRow + "' value='" + iActivityStage + "' />"
				    + "<input type='hidden' id='hdTnACalendar_ActivityStageDescr_" + iRow + "' name='hdTnACalendar_ActivityStageDescr_" + iRow + "' value='" + sActivityStageDescr + "' />"
				    + "<input type='hidden' id='hdTnACalendar_MyActivity_" + iRow + "' name='hdTnACalendar_MyActivity_" + iRow + "' value='" + iMyActivity + "' />"
			        + "<input type='hidden' id='hdTnACalendar_ActivityDays_" + iRow + "' name='hdTnACalendar_ActivityDays_" + iRow + "' value='" + iActivityDays + "' />"
                    + "<input type='hidden' id='hdTnACalendar_RowType_" + iRow + "' name='hdTnACalendar_RowType_" + iRow + "' value='" + iRowType + "' />";

                sHTML += "<input type='hidden' id='hdTnACalendar_ItemTypeID_" + iRow + "' name='hdTnACalendar_ItemTypeID_" + iRow + "' value='" + sItemTypeID + "' />"
                    + "<input type='hidden' id='hdTnACalendar_ItemTypeDescr_" + iRow + "' name='hdTnACalendar_ItemTypeDescr_" + iRow + "' value='" + sItemTypeDescr + "' />"
				    + "<input type='hidden' id='hdTnACalendar_CategoryID_" + iRow + "' name='hdTnACalendar_CategoryID_" + iRow + "' value='" + sCategoryID + "' />"
                    + "<input type='hidden' id='hdTnACalendar_CategoryDescr_" + iRow + "' name='hdTnACalendar_CategoryDescr_" + iRow + "' value='" + sCategoryDescr + "' />"
				    + "<input type='hidden' id='hdTnACalendar_MaterialID_" + iRow + "' name='hdTnACalendar_MaterialID_" + iRow + "' value='" + sMaterialID + "' />"
				    + "<input type='hidden' id='hdTnACalendar_MaterialDescr_" + iRow + "' name='hdTnACalendar_MaterialDescr_" + iRow + "' value='" + sMaterialDescr + "' />";
                
                sHTML += "<input type='hidden' id='hdTnACalendar_OriginalEstimatedDt_" + iRow + "' name='hdTnACalendar_OriginalEstimatedDt_" + iRow + "' value='" + dOriginalEstimatedDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_OriginalStartEstimatedDt_" + iRow + "' name='hdTnACalendar_OriginalStartEstimatedDt_" + iRow + "' value='" + dOriginalStartEstimatedDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_StartTarget2_" + iRow + "' name='hdTnACalendar_StartTarget2_" + iRow + "' value='" + dStartEstimatedDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_Target2_" + iRow + "' name='hdTnACalendar_Target2_" + iRow + "' value='" + dEstimatedDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_StartActual2_" + iRow + "' name='hdTnACalendar_StartActual2_" + iRow + "' value='" + dStartActualDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_Actual2_" + iRow + "' name='hdTnACalendar_Actual2_" + iRow + "' value='" + dActualDt + "' />"
			        + "<input type='hidden' id='hdTnACalendar_PlanDt2_" + iRow + "' name='hdTnACalendar_PlanDt2_" + iRow + "' value='" + dPlanDt + "' />";

                sHTML += "<input type='hidden' id='hdTnACalendar_SubActivityID_" + iRow + "' name='hdTnACalendar_SubActivityID_" + iRow + "' value='" + sSubActivityID + "' />"
			        + "<input type='hidden' id='hdTnACalendar_SubActivityNextAction_" + iRow + "' name='hdTnACalendar_SubActivityNextAction_" + iRow + "' value='" + sSubActivityNextAction + "' />"
			        + "<input type='hidden' id='hdTnACalendar_SubActivityNextActionDs_" + iRow + "' name='hdTnACalendar_SubActivityNextActionDs_" + iRow + "' value='" + sSubActivityNextActionDs + "' />"
			        + "<input type='hidden' id='hdTnACalendar_SubActivityDeleteLastAction_" + iRow + "' name='hdTnACalendar_SubActivityDeleteLastAction_" + iRow + "' value='" + iSubActivityDeleteLastAction + "' />"
                    + "<input type='hidden' id='hdTnACalendar_TargetRevisionLogString_" + iRow + "' name='hdTnACalendar_TargetRevisionLogString_" + iRow + "' value='" + sTargetRevisionLogString + "' />"
                    + "<input type='hidden' id='hdTnACalendar_RowID_" + iRow + "' name='hdTnACalendar_RowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' id='hdTnACalendar_Applicable_" + iRow + "' name='hdTnACalendar_Applicable_" + iRow + "' value='" + iSelected + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkTnACalendar_Include_" + iRow + "' name='chkTnACalendar_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " "
                    + " " + (((TnACalendar_TnAOwner > 0 || iMyActivity > 0) && IsBlank(dActualDt) && iRowType == 0 && dProdQty == 0) ? "" : " disabled ") + " />";
                break;

            case 2:             // Activity Descr
                sVal = "";
                if (!IsBlank(sMaterialDescr)) {
                    sVal = sMaterialDescr;
                    if (!IsBlank(sCategoryDescr)) sVal += " [" + sCategoryDescr + "]";
                    sVal += "<br /><span class='NinePX'>" + strTrans(sActivityDescr, "'", "&#39;") + "</span>";
                }
                else {
                    sVal = sActivityDescr;
                    if (iActivityStage != 0 && !IsBlank(sActivityStageDescr)) sVal += " [" + sActivityStageDescr + "]";
                }
                sHTML = "";
                if (iCommonActivity > 0)
                    sHTML += "<img alt='Common Activity' src='" + jRootPath + "/sysImages/starred.gif' />&nbsp;";
                
                if (TnACalendar_TnAOwner > 0 && IsBlank(dActualDt) && iRowType == 0 && dProdQty == 0) {
                    sHTML += "<a id='ancTnACalendar_ActivityDescr_" + iRow + "' name='ancTnACalendar_ActivityDescr_" + iRow + "' "
                        + " class='questext2' href=javascript:SetCheckBoxByID('chkTnACalendar_Include_" + iRow + "','',true) >" + sVal + "</a>&nbsp;";
                }
                else {sHTML += "<span class='questext2'>" + sVal + "</span>"}
                break;

            case 3:             // Icons
                sHTML = "";
                if (!IsBlank(sTnAID)) {

                    // Open Sub TnA
                    if (iRowType > 0)
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open " + sActivityDescr + " TnA' "
                                + " onclick=javascript:jsCallMasterForm('CAL','" + TnACalendar_POItemDtlRowID + "','" + TnACalendar_OptionID + "','" + iRowType + "') "
                                + " src='" + jRootPath + "/sysImages/icon_project.gif' name='imgTnACalendar_SubTnA_" + iRow + "' id='imgTnACalendar_SubTnA_" + iRow + "' />";

                    // Open Quality Report History
                    if (sActivityID.substring(0, 3) == 'SYS') {
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open Quality Report History' "
                                + " onclick=javascript:jsCallMasterForm('HIS','" + TnACalendar_POItemDtlRowID + "','" + sActivityID + "','301021000','||||||||||||||||||||||||||999||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||','" + sMaterialID + "','" + sItemTypeID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_wwwfolder.gif' name='imgTnACalendar_InspectionEntry_" + iRow + "' id='imgTnACalendar_InspectionEntry_" + iRow + "' />";
                    }
                    else {
                        //Feed Back Entry Link  By Deepak
                        if (TnACalendar_TnATypeID == '52') {
                            var FeedBackValid = "", MRPCostSheetID = "", VPOHdrID = "";
                            var FeedBackArray = new Array();
                            FeedBackValid = TnACalendar.FeedBackEntry(TnACalendar_POItemDtlRowID, sActivityID).value;
                            FeedBackArray = FeedBackValid.split("~");
                            if (FeedBackArray.length > 1) {
                                MRPCostSheetID = FeedBackArray[0];
                                VPOHdrID = FeedBackArray[1];
                            }

                            if (MRPCostSheetID != "" && VPOHdrID != "") {
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer' title='Production FeedBack'  alt='Production Activity FeedBack' "
                                + " onclick=javascript:jsCallMasterForm('VPO_Feed','302009000',1,'" + TnACalendar_POItemDtlRowID + "','" + sActivityID + "','" + MRPCostSheetID + "','" + VPOHdrID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_wwwfolder.gif' name='imgTnACalendar_InspectionEntry_" + iRow + "' id='imgTnACalendar_InspectionEntry_" + iRow + "' />";
                            }


                        }
                        //Feed Back Entry Link  By Deepak
                    }
                    // Open Test Report History
                    if (iRowType == 0 && '17'.indexOf(iActivityType) >= 0)
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open Test Report History' "
                                + " onclick=javascript:jsCallMasterForm('TESTRA','" + sTnAID + "','" + TnACalendar_OptionID + "','" + TnACalendar_POTypeID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_project.gif' name='imgTnACalendar_TestReportHistory_" + iRow + "' id='imgTnACalendar_TestReportHistory_" + iRow + "' />";

                    // Open Production Feedback
                    if (iRowType == 0 && (iActivityType == 3 || (iActivityType == 4 && !IsBlank(sMaterialDescr) && dReqdQty > 0)) && (dProdQty > 0 || IsBlank(dActualDt)))
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open Production Feedback' "
                                + " onclick=javascript:jsCallMasterForm('TNA_PROD_FEED','" + sTnAID + "','" + TnACalendar_OptionID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_toolbox.gif' name='imgTnACalendar_ProductionFeedback_" + iRow + "' id='imgTnACalendar_ProductionFeedback_" + iRow + "' />";

                    // Activity Check List
                    if (iRowType == 0 && iCheckListCount > 0)
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Activity Check List' "
                                + " onclick=javascript:jsCallMasterForm('TNA_CHECK_LIST','" + sTnAID + "','" + TnACalendar_OptionID + "','" + sActivityID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_TaskList.gif' name='imgTnACalendar_TnACheckList_" + iRow + "' id='imgTnACalendar_TnACheckList_" + iRow + "' />";

                    // Responsibility of LoggedIn User Team
                    if (iRowType == 0 && TnACalendar_UserType == 0 && (iCanTarget + iCanActual) > 0 && (TnACalendar_TnAOwner + iMyActivity) > 0)
                        sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open PO TnA Wizard' "
                                + " onclick=javascript:TnACalendar_OpenWizard('" + sTnAID + "'," + iRow + ") "
                                + " src='" + jRootPath + "/sysImages/wizard.gif' name='imgTnACalendar_TnAWizard_" + iRow + "' id='imgTnACalendar_TnAWizard_" + iRow + "' />";
                }
                if (IsBlank(sTnAID)) sHTML = "&nbsp;";
                objCell.noWrap = "nowrap";
                break;

            case 4:         // System Target Date 
                sHTML = "<table width='100%' cellpadding='1' cellspacing='0' border='0'>";

                // ---- Start Target Date ---------------------------- 
                bShow = ('23'.indexOf(iActivityType) >= 0 || iRowType > 0);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>" + ((iActivityType == 2) ? "Submission" : "Start") + "&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' colspan='3' class='questext2'>";
                    sHTML += "<input type='text' id='txtTnACalendar_StartSystemTarget_" + iRow + "' name='txtTnACalendar_StartSystemTarget_" + iRow + "' " 
                        + " readonly value='" + dStartSysEstimated + "' class='InputNoBorder questext2' style='width: 90px; background-color: transparent;' />";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // --------------------------------------------------- 

                // ---- Target Date ---------------------------------- 
                sHTML += "<tr>";
                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>" + ((iActivityType == 2) ? "Approval" : ((iActivityType == 3 || iRowType > 0) ? "End" : "")) + "&nbsp;</td>";
                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                sHTML += "<input type='text' id='txtTnACalendar_SystemTarget_" + iRow + "' name='txtTnACalendar_SystemTarget_" + iRow + "' "
                        + " readonly value='" + dSysEstimatedDt + "' class='InputNoBorder questext2' style='width: 90px; background-color: transparent;' />";
                sHTML += "</td>";
                sHTML += "</tr>";
                // --------------------------------------------------- 
                sHTML += "</table>";
                break;

            case 5:         // Target Date 
                sHTML = "<table width='100%' cellpadding='1' cellspacing='0' border='0'>";

                // ---- Start Target Date ---------------------------- 
                bCan = iCanTarget > 0 && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && IsBlank(dStartActualDt) && iRowType == 0;
                bShow = ('23'.indexOf(iActivityType) >= 0 || iRowType > 0);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap colspan='3' class='questext2'>";
                    sHTML += JSGetC1DateTextHTML("txtTnACalendar_StartTarget_" + iRow, "hdTnACalendar_StartTarget_" + iRow, dStartEstimatedDt, 0, bCan, true, 0, true, "TnACalendar_CheckTargetDate(" + iRow + ",1,0)", "OnMouseOver", "OnMouseOver", "", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // --------------------------------------------------- 

                // ---- Start Target Date - Holiday Descr ------------ 
                if (bShow) {
                    sHTML += "<tr id='trTnACalendar_StartTargetHoliday_" + iRow + "' name='trTnACalendar_StartTargetHoliday_" + iRow + "' style='display:" + (bShow && !IsBlank(sStartIsHoliday) ? "" : "none") + "'>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                    sHTML += "<td nowrap colspan='2' width='99%' class='ErrorMessage XXSmall' id='tdTnACalendar_StartTargetHoliday_" + iRow + "' name='tdTnACalendar_StartTargetHoliday_" + iRow + "'>" + strTrans(sStartIsHoliday, "'", "&#39;") + "</td>";
                    sHTML += "</tr>";
                }
                // --------------------------------------------------- 

                // ---- Target Date ---------------------------------- 
                bCan = iCanTarget > 0 && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;
                sHTML += "<tr>";
                sHTML += "<td nowrap colspan='3' class='questext2'>";
                sHTML += JSGetC1DateTextHTML("txtTnACalendar_Target_" + iRow, "hdTnACalendar_Target_" + iRow, dEstimatedDt, 0, bCan, true, 0, true, "TnACalendar_CheckTargetDate(" + iRow + ",0,0)", "OnMouseOver", "OnMouseOver", "", "");
                sHTML += "</td>";
                sHTML += "</tr>";
                // --------------------------------------------------- 

                // ---- Target Date - Holiday Descr ------------------ 
                sHTML += "<tr id='trTnACalendar_TargetHoliday_" + iRow + "' name='trTnACalendar_TargetHoliday_" + iRow + "' style='display:" + (!IsBlank(sIsHoliday) ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                sHTML += "<td nowrap colspan='2' width='99%' class='ErrorMessage XXSmall' id='tdTnACalendar_TargetHoliday_" + iRow + "' name='tdTnACalendar_TargetHoliday_" + iRow + "'>" + strTrans(sIsHoliday, "'", "&#39;") + "</td>";
                sHTML += "</tr>";
                // --------------------------------------------------- 

                // ---- Target Date - Revision Remarks --------------- 
                bCan = iCanTarget > 0 && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;

                bShow = bCan;
                if (bShow) bShow = !IsBlank(dOriginalEstimatedDt) && allTrim(dEstimatedDt) != allTrim(dOriginalEstimatedDt);
                if (!bShow && '23'.indexOf(iActivityType) >= 0) bShow = !IsBlank(dOriginalStartEstimatedDt) && allTrim(dStartEstimatedDt) != allTrim(dOriginalStartEstimatedDt);

                // Rejected Checkbox
                if (iActivityType == 2 || sActivityID.substring(0, 3) == 'SYS') {
                    sHTML += "<tr id='trTnACalendar_EstimatedDtRevisionCheckbox_" + iRow + "' name='trTnACalendar_EstimatedDtRevisionCheckbox_" + iRow + "' style='display:" + (bShow ? "" : "none") + "'>";
                    sHTML += "<td nowrap width='1%' colspan='1' align='right'>";
                    sHTML += "&nbsp;<input type='checkbox' id='chkTnACalendar_EstimatedDtRevisionReason_" + iRow + "' name='chkTnACalendar_EstimatedDtRevisionReason_" + iRow + "' "
                        + " value='" + sRowID + "' " + ((iEstimatedDtRevisionReason > 0) ? " checked " : "") + " />";
                    sHTML += "</td>";
                    sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                    sHTML += "<a class='questext' href=javascript:SetCheckBoxByID('chkTnACalendar_EstimatedDtRevisionReason_" + iRow + "') >Rejected</a>";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // Reason
                sHTML += "<tr id='trTnACalendar_EstimatedDtRevisionRemarks_" + iRow + "' name='trTnACalendar_EstimatedDtRevisionRemarks_" + iRow + "' style='display:" + (bShow ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='ErrorMessage'>*</td>";
                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                sHTML += "<input type='text' id='txtTnACalendar_EstimatedDtRevisionRemarks_" + iRow + "' name='txtTnACalendar_EstimatedDtRevisionRemarks_" + iRow + "' "
                        + " maxlength='500' value='" + sEstimatedDtRevisionRemarks + "' class='InputBorder questext2' style='width: 95%; background-color: transparent;' />";
                sHTML += "</td>";
                sHTML += "</tr>";
                // --------------------------------------------------- 

                // ---- Target Revision Log -------------------------- 
                sVal = TnACalendar_DisplayTargetRevisionLog(sFld, iRow, iActivityType, sTargetRevisionLogString);
                if (!IsBlank(sVal)) sHTML += "<tr><td nowrap colspan='3'>" + sVal + "</td></tr>";
                // --------------------------------------------------- 
                sHTML += "</table>";
                break;

            case 6:         // Actual Date
                bAny = false;
                sHTML = "<table width='100%' cellpadding='0' cellspacing='0' border='0'>";

                bCan = '5678'.indexOf(iActivityType) < 1 && iMyActivity > 0 && IsBlank(dActualDt) && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TnACalendar_CanActualSys : TnACalendar_CanActual) > 0;
                // ---- Start Actual Date ----------------------------
                bShow = ('23'.indexOf(iActivityType) >= 0 || iRowType > 0); if (!bAny) bAny = bShow;
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>";
                    sHTML += "<input type='checkbox' id='chkTnACalendar_StartActual_" + iRow + "' name='chkTnACalendar_StartActual_" + iRow + "' "
                        + " " + (IsBlank(dStartActualDt) ? "" : " checked ") + " value='1' "
                        + " " + (bCan ? " onclick=javascript:TnACalendar_SetActualDate(" + iRow + ",1) " : " disabled ") + " />";
                    sHTML += "</td>"
                    sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                    sHTML += JSGetC1DateTextHTML("txtTnACalendar_StartActual_" + iRow, "hdTnACalendar_StartActual_" + iRow, dStartActualDt, 0,
                            bCan, false, 0, true, "TnACalendar_CheckActualDate(" + iRow + ",1)", "OnMouseOver", "OnMouseOver", "", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";

                    // ---- Resubmit -------------------------------------
                    if (bCan && iActivityType == 2 && !IsBlank(dStartActualDt)) {
                        sHTML += "<tr>";
                        sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>&nbsp;</td>"
                        sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                        sHTML += "<input type='checkbox' id='chkTnACalendar_Resubmit_" + iRow + "' name='chkTnACalendar_Resubmit_" + iRow + "' "
                            + " " + ((iResubmit > 0) ? " checked " : "") + " value='1' />";
                        sHTML += "<a class='questext' href=javascript:SetCheckBoxByID('chkTnACalendar_Resubmit_" + iRow + "') >Resubmit</a>";
                        sHTML += "</td>";
                        sHTML += "</tr>";
                    }
                    // ---------------------------------------------------
                }
                // ---------------------------------------------------

                // ---- Actual Date ----------------------------------
                bCan = '5678'.indexOf(iActivityType) < 1 && iMyActivity > 0 && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TnACalendar_CanActualSys : TnACalendar_CanActual) > 0;
                bShow = ('5678'.indexOf(iActivityType) < 1 || !IsBlank(dActualDt)); if (!bAny) bAny = bShow;

                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>";
                    if ('5678'.indexOf(iActivityType) < 1) {
                        sHTML += "<input type='checkbox' id='chkTnACalendar_Actual_" + iRow + "' name='chkTnACalendar_Actual_" + iRow + "' "
                            + " " + (IsBlank(dActualDt) ? "" : " checked ") + " value='1' "
                            + " " + (bCan ? " onclick=javascript:TnACalendar_SetActualDate(" + iRow + ",0) " : " disabled ") + " />";
                    }
                    sHTML += "</td>"
                    sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                    sHTML += JSGetC1DateTextHTML("txtTnACalendar_Actual_" + iRow, "txtTnACalendar_Actual_" + iRow, dActualDt, 0,
                            bCan, false, 0, true, "TnACalendar_CheckActualDate(" + iRow + ",0)", "OnMouseOver", "OnMouseOver", "", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Next Sub Activity ----------------------------
                bCan = '5678'.indexOf(iActivityType) >= 0 && iMyActivity > 0 && IsBlank(dActualDt) && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TnACalendar_CanActualSys : TnACalendar_CanActual) > 0;
                bShow = bCan && !IsBlank(sTnAID) && !IsBlank(sSubActivityActionString) && iCanNextSubAct > 0;
                if (bShow) {
                    sHTML += "<tr><td colspan='3'>";
                    sHTML += "<table id='tblTnACalendar_SubActNext_" + iRow + "' name='tblTnACalendar_SubActNext_" + iRow + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";

                    sHTML += "<tr><td nowrap colspan='2' class='silver questext2 Bold'>"
                    sHTML += "" + sSubActivityDescr + "</td>";
                    sHTML += "<td nowrap align='right' valign='bottom' class='silver ErrorMessage Bold'>";
                    sHTML += JSGetC1DateTextHTML("txtTnACalendar_SubActivityEstimatedDt_" + iRow, "hdTnACalendar_SubActivityEstimatedDt_" + iRow, dSubActEstimatedDt, 0, true, true, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";

                    arrOpt = sSubActivityActionString.split("|");
                    for (iOpt = 0; iOpt < arrOpt.length; iOpt++) {
                        if (IsBlank(arrOpt[iOpt])) continue;
                        arrOptCol = arrOpt[iOpt].split("~");
                        if (arrOptCol.length < 2) continue;

                        sHTML += "<tr><td nowrap width='1%' align='right' valign='top' class='questext2'>"
                        sHTML += "<input type='hidden' id='hdTnACalendar_SubActivityActionDs_" + iRow + "_" + iOpt + "' name='hdTnACalendar_SubActivityActionDs_" + iRow + "' value='" + arrOptCol[0] + "' />";
                        sHTML += "<input type=radio id='rdTnACalendar_SubActivityNextAction_" + iRow + "_" + iOpt + "' name='rdTnACalendar_SubActivityNextAction_" + iRow + "' "
                            + " value='" + arrOptCol[1] + "' " + ((allTrim(arrOptCol[1]) == allTrim(sSubActivityNextAction)) ? " checked " : "") + " "
                            + " onclick='TnACalendar_SetSubActivityAction(" + iRow + "," + iOpt + ")' /></td>";

                        sHTML += "<td nowrap width='98%' align='left' valign='top' class='BorderBottom questext2'>";
                        sHTML += "<a class='questext' href='javascript:TnACalendar_SetSubActivityAction(" + iRow + "," + iOpt + ")'>" + arrOptCol[0] + "</a>";
                        sHTML += "</td>";

                        if (iOpt == 0) {
                            sHTML += "<td noWrap width='1%' align='right' valign='top' rowspan='" + arrOpt.length + "' class='questext2'>";
                            sHTML += "<span id='spnTnACalendar_SubActivityActualDt_" + iRow + "' name='spnTnACalendar_SubActivityActualDt_" + iRow + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                            sHTML += JSGetC1DateTextHTML("txtTnACalendar_SubActivityActualDt_" + iRow, "hdTnACalendar_SubActivityActualDt_" + iRow, dSubActActualDt, 0, true, true, 0, true, "", "Always", "OnMouseOver", "", "");
                            sHTML += "</span></td>";
                        }
                        sHTML += "</tr>";
                    }

                    sHTML += "<tr id='trTnACalendar_SubActivityRemark_" + iRow + "' name='trTnACalendar_SubActivityRemark_" + iRow + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                    sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2'>&nbsp;";
                    sHTML += "<img alt='' src='" + jRootPath + "/sysImages/clipempty.gif' /></td>";
                    sHTML += "<td nowrap colspan='2' width='99%' align='right' valign='top' class='questext2'>";
                    sHTML += "<input type='text' name='txtTnACalendar_SubActivityNextActionRemarks_" + iRow + "' id='txtTnACalendar_SubActivityNextActionRemarks_" + iRow + "' maxlength='100' value='" + sSubActivityNextActionRemarks + "' class='InputBorder questext2' style='width: 100%; background-color: transparent;' />";
                    sHTML += "</td></tr>";
                    sHTML += "</table>";
                    sHTML += "</td></tr>";
                    bAny = true;
                }
                // ---------------------------------------------------

                // ---- Sub Activity Log -----------------------------
                sVal = TnACalendar_DisplaySubActLog(sFld, iRow, sSubActLogString, iCanLastSubAct, iSubActivityDeleteLastAction);
                if (!IsBlank(sVal))
                { sHTML += "<tr><td colspan='3'>" + sVal + "</td></tr>"; bAny = true; }
                // ---------------------------------------------------
                //----------------- Add on Field ------------------------
                if (iAddOn > 0) {
                    sHTML += "<tr><td colspan='3' class='questext2'>"
                    sHTML += "<input title='Add On Info' placeholder='Add On Info' type='text' name='txtTnACalendar_AddOn_" + iRow + "' id='txtTnACalendar_AddOn_" + iRow + "' maxlength='200' value='" + sAddOnText + "' class='InputBorder questext2' style='width: 100%; background-color: transparent;' />";
                    sHTML += " </td></tr>";
                }
                if (!bAny) sHTML += "<tr><td colspan='3' class='FourPX'>&nbsp;</td></tr>";

                sHTML += "</table>";
                break;

            case 7:             // Responsibility
                sHTML = "";
                if (iRowType == 0) {
                    iVal = 0; if (TnACalendar_TnAOwner > 0 && IsBlank(dActualDt) && iRowType == 0) iVal = 1;
                    sHTML = jsBuildComboString("cboTnACalendar_Responsibility_" + iRow + "", TnACalendar_TeamCombo,
                        sSubTeamID, iVal, "120px", (iRowType == 0 && TnACalendar_UserType < 1), "");
                }
                if (IsBlank(sHTML)) sHTML = "&nbsp;";
                break;

            case 8:             // Joint Responsibility
                sHTML = "";
                if (iRowType == 0 && iActivityType < 5) {
                    iVal = 0; if (iCanTarget > 0 && IsBlank(dActualDt) && iRowType == 0 && iActivityType < 5) iVal = 1;
                    sHTML = jsBuildComboString("cboTnACalendar_JointResponsibility_" + iRow + "", strTrans(TnACalendar_AssoCombo, 'Employee', '[None]'),
                        iJointID, iVal, "70px", (iRowType == 0 && TnACalendar_UserType < 1 && iActivityType < 5), "");
                }
                if (IsBlank(sHTML)) sHTML = "&nbsp;";
                break;

            case 9:            // Remarks 
                sHTML = "<table width='100%' cellpadding='1' cellspacing='0' border='0'>";

                // ---- Plan Date ------------------------------------
                bCan = (iCanTarget + iCanActual > 0) && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;
                bShow = (iRowType == 0 && (bCan || !IsBlank(dPlanDt)));
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Plan Date:&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' align='left' colspan='2' class='questext2'>";
                    sHTML += JSGetC1DateTextHTML("txtTnACalendar_PlanDt_" + iRow, "txtTnACalendar_PlanDt_" + iRow, dPlanDt, 0, bCan,
                        true, 0, true, "TnACalendar_CheckPlanDate(" + iRow + ")", "Always", "OnMouseOver", "100px", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";

                    // Is Plan a Holiday
                    sHTML += "<tr id='trTnACalendar_PlanHoliday_" + iRow + "' name='trTnACalendar_PlanHoliday_" + iRow + "' style='display:" + (!IsBlank(sPlanIsHoliday) ? "" : "none") + "'>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                    sHTML += "<td nowrap colspan='2' class='ErrorMessage XXSmall' id='tdTnACalendar_PlanHoliday_" + iRow + "' name='tdTnACalendar_PlanHoliday_" + iRow + "'>";
                    sHTML += "" + strTrans(sPlanIsHoliday, "'", "&#39;") + "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Inspector ------------------------------------
                bCan = iRowType == 0 && ((iCanTarget + iCanActual > 0) && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && sActivityID.substring(0, 3) == 'SYS') || iCheckListCount > 0;
                bShow = iRowType == 0 && (sActivityID.substring(0, 3) == 'SYS' && (bCan || !IsBlank(sSubTeamMemberID))) || iCheckListCount > 0;
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Inspector:&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                    sHTML += jsBuildComboString("cboTnACalendar_SubTeamMember_" + iRow + "", TnACalendar_TeamMemberCombo, sSubTeamMemberID, (bShow ? 2 : 0), "120px", bCan, "", "questext2");
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Test Report ----------------------------------
                bShow = (!IsBlank(sTnAID) && '17'.indexOf(iActivityType) >= 0 && iRowType == 0);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Test Report:&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                    sHTML += "<a class='" + ((iTestValid < 1 && !IsBlank(dTestValidUpto)) ? "ErrorMessage Bold" : "AncHomePage") + "' "
                        + " href=javascript:jsCallMasterForm('TESTRA','" + sTnAID + "','" + TnACalendar_OptionID + "','" + TnACalendar_POTypeID + "') >"
                        + "" + (IsBlank(dTestValidUpto) ? 'None' : 'Valid till:&nbsp;' + dTestValidUpto) + "</a>";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Production History ---------------------------
                bShow = (!IsBlank(sTnAID) && '34'.indexOf(iActivityType) >= 0 && iRowType == 0 && dProdQty > 0);
                if (bShow) {
                    sVal = "href=javascript:jsCallMasterForm('TNA_PROD_FEED','" + sTnAID + "','" + TnACalendar_OptionID + "')";
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>";
                    sHTML += "&nbsp;<a class='questions' " + sVal + ">" + ((iActivityType == 3) ? "Produced" : "Received") + "</a>:&nbsp;</td>";
                    sHTML += "<td nowrap width='1%' align='right' colspan='1' class='questext2'>";
                    sHTML += "<a class='AncHomePage' " + sVal + ">" + dProdQty + "</a>&nbsp;</td>";
                    sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>";

                    if (iActivityType == 3 && dProdTimeProjections > 0)
                        sHTML += "&nbsp;-&nbsp;Total&nbsp;<span class='ErrorMessage Bold'>" + dProdTimeProjections + "&nbsp;days</span> required";
                    else if (iActivityType == 4) {
                        if (dReqdQty > 0 && dProdQty < dReqdQty)
                            sHTML += "&nbsp;-&nbsp;Balance&nbsp;<span class='ErrorMessage Bold'>" + (dReqdQty - dProdQty) + "</span>" + (!IsBlank(sUnitDs) ? "&nbsp;" + sUnitDs : "");
                    }
                    sHTML += "&nbsp;</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Production Capacity --------------------------
                bCanCap = IsBlank(dActualDt);
                if (TnACalendar_UserType < 1) bCanCap = bCanCap && iCanTarget > 0;
                else bCanCap = bCanCap && dProdCapacity == 0;
                bShow = (!IsBlank(sTnAID) && iActivityType == 3 && iRowType < 1) && (bCanCap || dProdCapacity > 0);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Capacity:&nbsp;</td>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                    sHTML += "<input type=text name='txtTnACalendar_ProdCapacity_" + iRow + "' id='txtTnACalendar_ProdCapacity_" + iRow + "' "
                        + " " + ((bCanCap) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + dProdCapacity + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                    sHTML += "</td>";
                    sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;per day&nbsp;";
                    sHTML += "&nbsp;</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Required Quantity ----------------------------
                bCanCap = IsBlank(dActualDt);
                if (TnACalendar_UserType < 1) bCanCap = bCanCap && iCanTarget > 0;
                else bCanCap = bCanCap && dReqdQty == 0;
                bShow = (!IsBlank(sTnAID) && (iActivityType == 4 || !IsBlank(sMaterialDescr)) && iRowType < 1) && (bCanCap || dReqdQty > 0);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Required:&nbsp;</td>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                    sHTML += "<input type=text name='txtTnACalendar_ReqdQty_" + iRow + "' id='txtTnACalendar_ReqdQty_" + iRow + "' "
                        + " " + ((bCanCap) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + dReqdQty + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                    sHTML += "</td>";
                    sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;" + (!IsBlank(sUnitDs) ? sUnitDs : "") + "&nbsp;";
                    sHTML += "&nbsp;</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Machine Count --------------------------------
                bCan = iCanTarget > 0 && (TnACalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;
                bShow = (!IsBlank(sTnAID) && iAssoMachineCount > 0 && iActivityType == 3 && iRowType < 1);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Machine:&nbsp;</td>";
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                    sHTML += "<input type=text name='txtTnACalendar_MachineQty_" + iRow + "' id='txtTnACalendar_MachineQty_" + iRow + "' "
                        + " " + ((bCan) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + iMachineQty + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                    sHTML += "</td>";
                    sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;&nbsp;&nbsp;</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- TnA History ----------------------------------
                sVal = TnACalendar_DisplayTnAHistory(iRowType, sActivityHistory);
                bShow = (!IsBlank(sTnAID) && !IsBlank(sVal) && iRowType < 1);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='1%' valign='top' class='questext2'>&nbsp;TnA History:&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                    sHTML += sVal;
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---- Activity Remarks -----------------------------
                bShow = (iRowType < 1);
                if (bShow) {
                    sHTML += "<tr>";
                    sHTML += "<td nowrap width='100%' colspan='3' class='questext2'>";
                    sHTML += "<input type='text' id='txtTnACalendar_ActivityRemarks_" + iRow + "' name='txtTnACalendar_ActivityRemarks_" + iRow + "' "
                        + " maxlength='2000' " + ((iCanTarget + iCanActual > 0) ? "" : " readOnly ") + " "
                        + " value='" + strTrans(sRemarks, "'", "&#39;") + "' class='InputBorder questext2' style='Width:98%; background-color:transparent' />";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------
                sHTML += "</table>";
                break;

            case 10:         // Comments
                if (iRowType == 0 && TnACalendar_CanViewLog == 1 && !IsBlank(sTnAID)) {
                    sVal = jRootPath + "/sysImages/" + ((iCommentCount < 1) ? "clipempty.gif" : ((iUnreadComment > 0) ? "clipred.gif" : "clip.gif"));
                    sVal1 = ((iCommentCount < 1) ? "" : ((iUnreadComment > 0) ? iUnreadComment + " of " : "") + iCommentCount + " ") + "Comments";
                    sVal2 = "javascript:jsCallMasterForm(\"COMMENTS\", \"" + sTnAID + "\", \"41\", \"\", \"" + TnACalendar_OptionID + "\")";
                    sHTML = "<img style='cursor: pointer' alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                }
                else { sHTML = "&nbsp;" }
                break;

            case 11:         // Enclosures
                if (iRowType == 0 && TnACalendar_CanViewLog == 1 && !IsBlank(sTnAID)) {
                    sVal = jRootPath + "/sysImages/" + ((iEnclCount < 1) ? "icon_saveallempty.gif" : "icon_saveall.gif");
                    sVal1 = iEnclCount + " Enclosures";
                    sVal2 = "javascript:jsCallMasterForm(\"ENCLOSURES\", \"" + sTnAID + "\", \"41\", \"\", \"" + TnACalendar_OptionID + "\")";
                    sHTML = "<img style='cursor: pointer'  alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                }
                else { sHTML = "&nbsp;" }
                break;

            default: 		// Any column
                sHTML = i;
                break;
        } // switch


        objCell.innerHTML = sHTML;

        iWidth = ((i == 2 || i == 9) ? "30%" : "1%");
        sAlign = ((i < 2 || i == 3) ? "right" : ((i == 7 || i == 8) ? "center" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1 && i != 2 && i != 10) ? 1 : 0), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "TnACalendar_SetIndex(" + iRow + ");");

    sVal = (TnACalendar_TnAOwner > 0 && TnACalendar_Records > TnACalendar_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkTnACalendar_IncludeAll', 'chk', 'visibility', sVal);

}
// --------------------------------------------------------------------------------------
// ================================================================================================

// ===================== Display TnA History ======================================================
function TnACalendar_DisplayTnAHistory(iRowType,sActivityString) {
    var arr, sStr = '', siStr = '';
    if (IsBlank(sActivityString)) return '';

    arr = sActivityString.split("|");
    if (arr.length < 5 || IsBlank(arr[0])) return '';

    siStr = "javascript:jsCallMasterForm('CAL','','" + TnACalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[0]) + "') "

    if (getInteger(arr[2]) <= getInteger(arr[3])) {
        sStr = "Done <a class='AncHomePage' href=" + siStr + " >" + getInteger(arr[2]) + "<a/> times earlier";
    }
    else {
        sStr = "Pending <a class='ErrorMessage Bold' style='text-decoration:none' href=" + siStr + ">" + (getInteger(arr[2]) + 1 - getInteger(arr[3])) + " of " + (getInteger(arr[2]) + 1) + "<a/> times";
    }

    if (getInteger(arr[2]) > 0 && !IsBlank(arr[1]) && !IsBlank(arr[4])) {
        siStr = "javascript:jsCallMasterForm('CAL','','" + TnACalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[4]) + "') "
        sStr += (IsBlank(sStr) ? "" : "<br />")
            + "Last done: <a class='AncHomePage' href=" + siStr + " >on " + arr[1] + "</a>"
    }

    if (arr.length > 5 && !IsBlank(arr[5])) {
        siStr = "javascript:jsCallMasterForm('CAL','','" + TnACalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[5]) + "') "
        sStr += (IsBlank(sStr) ? "" : "&nbsp;")
            + "<img style='cursor: pointer;' src='../sysImages/icon_saveall.gif' "
		            + " onclick=" + siStr + " name='imgViewEnclHistory' id='imgViewEnclHistory' />";
        // +"<a class='AncHomePage' href=" + siStr + " >Last Enclosure</a>"
    }

    return sStr;

} // ================================================================================================

// ===================== Display Target Revision Log ==============================================
function TnACalendar_DisplayTargetRevisionLog(sActID, iRow, iActType, sSubActLogStr) {
    var iLoop, iLen, sSubHTML = '', sRtnVal = '', sVal = '', aSALog, aSARow;
   
    if (IsBlank(sSubActLogStr)) return "";
    aSALog = sSubActLogStr.split("|");
    if (IsBlank(aSALog[0])) return "";

    iLen = 0;
    for (iLoop = 0; iLoop < aSALog.length; iLoop++) {
        if (IsBlank(aSALog[iLoop])) continue;

        aSARow = aSALog[iLoop].split("~");

        sVal = "title='header=[Target Revision Log] body=[" + strTrans("By: " + aSARow[6] + "<br />On: " + aSARow[7], "'", "&#039;") + "]'";

        if (iLoop == 0)
            sSubHTML += "<tr id='exHdrTnACalendar_TargetRevisionLog_" + sActID + "' name='exHdrTnACalendar_TargetRevisionLog_" + sActID + "' style='display:block'>";
        else sSubHTML += "<tr " + sVal + " id='exRowTnACalendar_TargetRevisionLog_" + sActID + "_" + (iLoop - 1) + "' name='exRowTnACalendar_TargetRevisionLog_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

        sSubHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2 BorderTop'>";
        if (iLoop == 0 && aSALog.length > 1) {
            sSubHTML += "<img style='cursor: pointer' onclick=ShowTreeByID('RowTnACalendar_TargetRevisionLog_" + sActID + "') "
                + " alt='' src='" + jRootPath + "/sysImages/plus.gif' name='exImgRowTnACalendar_TargetRevisionLog_" + sActID + "' id='exImgRowTnACalendar_TargetRevisionLog_" + sActID + "' />";
        }
        sSubHTML += "&nbsp;</td>";

        sSubHTML += "<td " + sVal + " width='99%' colspan='3' align='left' valign='top' class='questext2 BorderTop'>";
        if (iLoop == 0 && aSALog.length > 1)
            sSubHTML += "<a class='questext' href=javascript:ShowTreeByID('RowTnACalendar_TargetRevisionLog_" + sActID + "') >";
        sVal = "";
        if ('23'.indexOf(iActType) >= 0 && !IsBlank(aSARow[1]))
            sVal += "Submitted on " + aSARow[1];

        if (IsBlank(sVal) && !IsBlank(aSARow[2])) sVal += "Target of " + aSARow[2];
        if (IsBlank(sVal) && '23'.indexOf(iActType) >= 0 && !IsBlank(aSARow[3]))
            sVal += ((iActType == 3) ? "Start" : "Submission") + " on " + aSARow[3];
        sVal += " was rescheduled";
        if (getNumeric(aSARow[4]) > 0) sVal += " as <span class='ErrorMessage Bold'>Rejected</span>";

        if (!IsBlank(aSARow[5])) sVal += "<br />" + aSARow[5];
        sSubHTML += sVal;
        sSubHTML += "</a></td>";

        sSubHTML += "</tr>";
        iLen++;
    }

    if (IsBlank(sSubHTML)) return "";
    
    sRtnVal += "<table id='tblTnACalendar_TargetRevisionLog_" + sActID + "' name='tblTnACalendar_TargetRevisionLog_" + sActID + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";
    sRtnVal += sSubHTML + "</table>";
    sRtnVal += "<input type='hidden' name='hdRowTnACalendar_TargetRevisionLog_" + sActID + "_Length' id='hdRowTnACalendar_TargetRevisionLog_" + sActID + "_Length' value='" + (iLen - 1) + "' />";
    return sRtnVal;
}
// ================================================================================================

// ===================== Sub Activity =========================================================== 
// --- Display Sub-TnA Log --------------------------------------------------------------
function TnACalendar_DisplaySubActLog(sActID, iRow, sSubActLogStr, iCanUnDoLastSubAct, iSADelLastAction) {
    var iLoop, iLen, sHTML = '', sRtnVal = '', aSALog, aSARow, sToolTip, iCanActual;
    if (IsBlank(sSubActLogStr)) return '';

    aSALog = sSubActLogStr.split("|");
    if (IsBlank(aSALog[0])) return '';
    iCanActual = ((sActID.substring(0, 3) == 'SYS') ? TnACalendar_CanActualSys : TnACalendar_CanActual);

    iLen = 0;
    for (iLoop = 0; iLoop < aSALog.length; iLoop++) {
        if (IsBlank(aSALog[iLoop])) continue;
        aSARow = aSALog[iLoop].split("~");
        if (aSARow.length < 8) continue;
        sToolTip = "title='header=[Updation Log] body=[" + strTrans("By: " + aSARow[6] + "<br />On: " + aSARow[7], "'", "&#039;") + "]'";

        if (iLoop == 0)
            sHTML += "<tr " + sToolTip + " id='exHdrTnACalendar_SubActLastLog_" + sActID + "' name='exHdrTnACalendar_SubActLastLog_" + sActID + "' style='display:block'>";
        else sHTML += "<tr " + sToolTip + " id='exRowTnACalendar_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' name='exRowTnACalendar_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

        sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2 " + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "'>";
        if (iLoop == 0 && aSALog.length > 1) {
            sHTML += "<img style='cursor: hand' onclick=TnACalendar_ShowSubActivityLog('" + sActID + "') "
                + " alt='' src='" + jRootPath + "/sysImages/plus.gif' name='exImgRowTnACalendar_SubActLastLog_" + sActID + "' id='exImgRowTnACalendar_SubActLastLog_" + sActID + "' />";
        }
        else sHTML += "&nbsp;";
        sHTML += "&nbsp;</td>";
        sHTML += "<td nowrap " + sToolTip + " width='99%' colspan='3' align='left' valign='top' "
                + " id='exTdTnACalendar_SubActLastLog_" + sActID + "_" + iLoop + "' name='exTdTnACalendar_SubActLastLog_" + sActID + "_" + iLoop + "' "
                + " class='questext2 " + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "' "
                + " style='" + ((iLoop == 0 && iSADelLastAction > 0) ? "text-Decoration:line-through;" : "") + "'>";
        if (iLoop == 0 && aSALog.length > 1)
            sHTML += "<a class='questext2' href=javascript:TnACalendar_ShowSubActivityLog('" + sActID + "') >";

        sHTML += aSARow[1] + (IsBlank(aSARow[8]) ? "" : " (" + aSARow[8] + ")") + "</a>";
        if (!IsBlank(aSARow[4])) sHTML += " on " + aSARow[4];
        sHTML += "</td>";
        if (iCanActual > 0 && iCanUnDoLastSubAct > 0) {
            sHTML += "<td nowrap width='1%' " + (!IsBlank(aSARow[5]) ? "rowspan='2'" : "") + " align='right' valign='top' "
                    + " title='header=[Undo] body=[This shall remove the last action, i.e., " + strTrans(aSARow[1], "&#039;") + "]' "
                    + " class='" + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "'>";
            if (iLoop == 0) sHTML += "<img style='cursor:hand' alt='' onclick='TnACalendar_DeleteSubActivity(\"" + sActID + "\", " + iRow + ")' "
                    + " src='" + jRootPath + "/sysImages/" + (iSADelLastAction > 0 ? "redo.gif" : "undo.gif") + "' "
                    + " name='exImgTrTnACalendar_SubActLastLog_" + sActID + "' id='exImgTrTnACalendar_SubActLastLog_" + sActID + "' />";
            else sHTML += "";
            sHTML += "</td>";
        }
        sHTML += "</tr>";
        if (!IsBlank(aSARow[5])) {

            if (iLoop == 0)
                sHTML += "<tr " + sToolTip + " id='exHdrTnACalendar_SubActLastLog_" + sActID + "' name='exHdrTnACalendar_SubActLastLog_" + sActID + "' style='display:block'>";
            else sHTML += "<tr " + sToolTip + " id='exRowTnACalendar_SubActLogs_" + sActID + "_" + (iLoop - 1) + "' name='exRowTnACalendar_SubActLogs_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

            sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2'>&nbsp;";
            sHTML += "&nbsp;</td>";
            sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2'>&nbsp;";
            sHTML += "<img alt='' src='" + jRootPath + "/sysImages/clipempty.gif' /></td>";
            sHTML += "<td width='98%' colspan='2' align='left' valign='top' class='questext2'>";
            sHTML += aSARow[5] + "</td>";
            sHTML += "</tr>";
        }
        iLen++;
    }

    if (IsBlank(sHTML)) return ""

    sRtnVal += "<table id='tblTnACalendar_SubActLastLog_" + sActID + "' name='tblTnACalendar_SubActLastLog_" + sActID + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";
    sRtnVal += sHTML + "</table>";
    sRtnVal += "<input type='hidden' name='hdRowTnACalendar_SubActLastLog_" + sActID + "_Length' id='hdRowTnACalendar_SubActLastLog_" + sActID + "_Length' value='" + (iLen - 1) + "' />";
    sRtnVal += "<input type='hidden' name='hdRowTnACalendar_SubActLogs_" + sActID + "_Length' id='hdRowTnACalendar_SubActLogs_" + sActID + "_Length' value='" + (iLen - 1) + "' />";
    return sRtnVal;
}
// --------------------------------------------------------------------------------------
function TnACalendar_ShowSubActivityLog(sActID) {
    ShowTreeByID("RowTnACalendar_SubActLastLog_"+ sActID);
    ShowTreeByID("RowTnACalendar_SubActLogs_" + sActID);
}
// --- Delete Sub Activity --------------------------------------------------------------
function TnACalendar_DeleteSubActivity(sActID, iRowIdx) {
    var sActID, objLogRow0, sVal, objSALastAct;

    objSALastAct = GetObjectByID("hdTnACalendar_SubActivityDeleteLastAction_" + iRowIdx);
    if (objSALastAct == null) return;

    objSALastAct.value = (objSALastAct.value > 0 ? 0 : 1);
    sVal = (objSALastAct.value > 0 ? "line-through" : "");
    SetAttributeByID('exTdTnACalendar_SubActLastLog_' + sActID + '_0', '', 'textDecoration', sVal);
    sVal = jRootPath + "/sysImages/" + (objSALastAct.value > 0 ? "redo.gif" : "undo.gif") + "";
    SetParentAttributeByID('exImgTrTnACalendar_SubActLastLog_' + sActID + '', '', 'src', sVal);
}

function TnACalendar_SetSubActivityAction(iRow, iOpt) {
    var oRd, bShow, sVal;

    oRd = GetObjectByID('rdTnACalendar_SubActivityNextAction_' + iRow + '_' + iOpt);
    if (oRd == null) return;
    oRd.checked = true;
    SetValueByID("hdTnACalendar_SubActivityNextAction_" + iRow, '', oRd.value);

    sVal = GetValueByID('hdTnACalendar_SubActivityActionDs_' + iRow + '_' + iOpt);
    if (!IsBlank(sVal)) SetValueByID("hdTnACalendar_SubActivityNextActionDs_" + iRow, '', sVal);

    bShow = getNumeric(oRd.value.substr(1)) > 0;
    SetAttributeByID('trTnACalendar_SubActivityRemark_' + iRow, '', 'display', (bShow ? "" : "none"));
    SetAttributeByID('spnTnACalendar_SubActivityActualDt_' + iRow, 'html', 'display', (bShow ? "" : "none"));

    if (bShow) {
        sVal = GetSystemDateV5(0);
        SetValueByID("txtTnACalendar_SubActivityActualDt_ " + iRow, '', sVal);
        SetValueByID("hdTnACalendar_SubActivityActualDt_ " + iRow, '', sVal);
        SetAttributeByID('txtTnACalendar_SubActivityActualDt_' + iRow, '', 'select', '');
    }
}
// ============================================================================================== 

// ===================== Working on Dates =======================================================        
// ------- Check Target & Start Target Date ----------------
function TnACalendar_CheckPlanDate(iRow)      //jType = 0~Target|1~StartTarget
{
    if (TnACalendar_CanTarget < 1) return;

    var sDt, oDt2, oDt, sHoliday = '';

    // ------- Check If Plan Date is Valid Date ----------------
    sDt = "TnACalendar_PlanDt_" + iRow;
    oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 0);

    oDt2 = GetObjectByID("hdTnACalendar_PlanDt2_" + iRow);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;

    if (IsBlank(oDt.value)) return true;
    // ---------------------------------------------------------

    // ------  Check for Holiday ------------------------------
    if (AjaxObj != null) {
        sHoliday = AjaxObj.CheckIfHoliday(oDt.value, -1).value;
        sDt = "TnACalendar_PlanHoliday_" + iRow;
        SetValueByID("td" + sDt, "html", sHoliday);
        SetAttributeByID("tr" + sDt, "", "display", (IsBlank(sHoliday) ? "none" : ""));
    }
    // ---------------------------------------------------------

    return true;
}
function TnACalendar_CheckTargetDate(iRow, jType, jCalledFrom)      //jType = 0~Target|1~StartTarget
{
    if (TnACalendar_CanTarget < 1) return true;

    var sDt, sDt2, oDt, iActivityStage = 0, sDeliveryTargetLimit = '', sDeliveryTargetCaption, bVal = false, bAllOkay = true, sHoliday = '';

    // --- Initialize Variables -------------------------------------------------
    iActivityStage = getNumeric(GetValueByID("hdTnACalendar_ActivityStage_" + iRow));
    if (iActivityStage < 5) {
        sDeliveryTargetCaption = TnACalendar_DeliveryTargetCaption;
        sDeliveryTargetLimit = TnACalendar_DeliveryTargetLimit;
        if (TnACalendar_TnAOwner < 1 && !IsBlank(TnACalendar_TnAEndDt)) 
        { sDeliveryTargetCaption = "TnA End Date"; sDeliveryTargetLimit = TnACalendar_TnAEndDt; }
    }

    if (jType > 0) 
    { sDt = "TnACalendar_StartTarget_" + iRow; sDt2 = "hdTnACalendar_StartTarget2_" + iRow; }
    else 
    { sDt = "TnACalendar_Target_" + iRow; sDt2 = "hdTnACalendar_Target2_" + iRow; }
    // ---------------------------------------------------------

    // ------- Check Target Date is Valid Date ------------------
    oDt = GetObjectByID("txt" + sDt);
    if(oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 1);

    oDt2 = GetObjectByID(sDt2);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;
    // ---------------------------------------------------------

    // ------  Check Target Date Against Cap -------------------
    if (!IsBlank(oDt.value) && !IsBlank(sDeliveryTargetLimit) && compareDateV5(oDt.value, sDeliveryTargetLimit, 0) > 0) {
        SetValueByID("txt" + sDt, '', sDeliveryTargetLimit); SetValueByID("hd" + sDt, '', sDeliveryTargetLimit);
        if(jCalledFrom < 1) alert("Cannot Target " + ((jType > 0) ? "to Start " : "") + "Activity beyond " + sDeliveryTargetCaption + " of " + sDeliveryTargetLimit);
        bAllOkay = false;
    }
    // ---------------------------------------------------------

    // ------  Force Reason for change -------------------------
	bVal = TnACalendar_CheckIfTargetChanged(iRow);
	SetAttributeByID('trTnACalendar_EstimatedDtRevisionCheckbox_' + iRow, '', 'display', (bVal ? "" : "none"));
    SetAttributeByID('trTnACalendar_EstimatedDtRevisionRemarks_' + iRow, '', 'display', (bVal ? "" : "none"));
    // ---------------------------------------------------------

    // ------  Check for Holiday ------------------------------
    if (AjaxObj != null) {
        sHoliday = AjaxObj.CheckIfHoliday(oDt.value, -1).value;
        sDt = "TnACalendar_" + ((jType > 0) ? "StartTarget" : "Target") + "Holiday_" + iRow;
        SetValueByID("td" + sDt, "html", sHoliday);
        SetAttributeByID("tr" + sDt, "", "display", (IsBlank(sHoliday) ? "none" : ""));
    }
    // ---------------------------------------------------------

    // ------ Calculate Target End Date ------------------------
    if (jType > 0) {
       bAllOkay = TnACalendar_CalculateTargetEndDate(iRow, jCalledFrom);
    }
    // ---------------------------------------------------------

    return bAllOkay;
}
// ---------------------------------------------------------

// ------- Check if Target Date Changed --------------------
function TnACalendar_CheckIfTargetChanged(iRow) {
    if (TnACalendar_MaintainTargetRevisionLog < 1) return false;

    var sDateVal, sDateVal2, oDate, bVal, iActivityType;
    iActivityType = getNumeric(GetValueByID('hdTnACalendar_ActivityType_' + iRow, ''));

    // Check if Target is Revised
    sDateVal = GetValueByID('txtTnACalendar_Target_' + iRow, '');
    sDateVal2 = GetValueByID('hdTnACalendar_OriginalEstimatedDt_' + iRow, '');
    bVal = !IsBlank(sDateVal2) && allTrim(sDateVal) != allTrim(sDateVal2);

    // Check if Start Target is Revised 
    if (!bVal && '23'.indexOf(iActivityType) >= 0) {
        sDateVal = GetValueByID('txtTnACalendar_StartTarget_' + iRow, '');
        sDateVal2 = GetValueByID('hdTnACalendar_OriginalStartEstimatedDt_' + iRow, '');
        bVal = !IsBlank(sDateVal2) && allTrim(sDateVal) != allTrim(sDateVal2);
    }
    return bVal;
}
// ---------------------------------------------------------

// ------ Calculate Target End Date ------------------------
function TnACalendar_CalculateTargetEndDate(iRow, jCalledFrom) {
    var sDt, sDtVal, sDeliveryTargetLimit, iVal;
    
    if (TnACalendar_CanTarget < 1) return;

    iVal = getNumeric(GetValueByID('hdTnACalendar_ActivityType_' + iRow, ''));
    if ('23'.indexOf(iVal) < 0) return true;

    // --- Initialize Variables -------------------------------------------------
    sDtVal = GetValueByID("txtTnACalendar_StartActual_" + iRow);
    if (IsBlank(sDtVal)) 
        sDtVal = GetValueByID("txtTnACalendar_StartTarget_" + iRow);
    if (IsBlank(sDtVal)) return true;

    sDeliveryTargetLimit = GetValueByID("txtTnACalendar_Target_" + iRow);
    if (IsBlank(sDeliveryTargetLimit)) return true;
    // ---------------------------------------------------------

    // ------  Check Target Date Against Cap -------------------
    if (compareDateV5(sDtVal, sDeliveryTargetLimit, 0) <= 0) return true;
    // ---------------------------------------------------------

    // ------ Calculate Target Date ----------------------------
    iVal = getNumeric(GetValueByID("hdTnACalendar_ActivityDays_" + iRow));
    if (iVal < 0) iVal = 0;
    sDtVal = jsDateAdd(sDtVal, iVal, 0, 0);
    // ---------------------------------------------------------

    // ------ Set Target Date ----------------------------------
    sDt = "TnACalendar_Target_" + iRow;
    SetValueByID("txt" + sDt, '', sDtVal); SetValueByID("hd" + sDt, '', sDtVal);
    return TnACalendar_CheckTargetDate(iRow, 0, jCalledFrom);
    // ---------------------------------------------------------
}
// ---------------------------------------------------------

// ------- Check And Set Actual & Start Actual Date --------
function TnACalendar_CheckActualDate(iRow, jType) {
    var sDt, sDt2, oDt, oDt2, sCompareDt, sSetValue;
        // --- Initialize Variables --------------------------------
    if (jType > 0)
    { sDt = "TnACalendar_StartActual_" + iRow; sDt2 = "hdTnACalendar_StartActual2_" + iRow; }
    else
    { sDt = "TnACalendar_Actual_" + iRow; sDt2 = "hdTnACalendar_Actual2_" + iRow; }
    // ---------------------------------------------------------

    // ------- Check Actual Date is Valid Date ------------------
    oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;
    //------------------------------BY VIJAY-----------------------------------------------
    
        var x1 = GetValueByID("blnGraceDay");
        var x0 = document.getElementById("chkTnACalendar_Actual_" + iRow);
        if (x1 >= 0 && !IsBlank(oDt.value)) {
            // alert(x1);
            var x2 = 0;
            var day_diff = x2 - x1;
            var x3;
            var date1 = (oDt.value);
            //alert(date1);
            var date2 = GetSystemDateV5(0);
            // alert(date2);
            var date3 = jsDateAdd(date2, day_diff, 0, 0);
            // alert(date3)
            if ((date1 < date3) || date1 > date2) { alert('Actual Date is Not Valid  \n Please select a Valid Date !!'); oDt.value = ''; x0.checked = false; return false; }
        }
  
    //------------------------------BY VIJAY-----------------------------------------------
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 0);
    SetValueByID("chk" + sDt, 'chk', !IsBlank(oDt.value));

    oDt2 = GetObjectByID(sDt2);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;
    // ---------------------------------------------------------
    // ------ Calculate Limit ----------------------------------
    if(!IsBlank(oDt.value) && (TnACalendar_TnAMinDays > -1 || TnACalendar_TnAMaxDays > -1)){
        sSetValue = "";
        // Min Limit
        if (TnACalendar_TnAMinDays > -1) {
            sCompareDt = jsDateAdd("", 0 - TnACalendar_TnAMinDays, 0, 0);
            if (compareDateV5(oDt.value, sCompareDt, 0) < 0) { sSetValue = sCompareDt; }
        }
        // Max Limit
        if (IsBlank(sSetValue) && (TnACalendar_TnAMaxDays > -1)) {
            sCompareDt = jsDateAdd("", TnACalendar_TnAMaxDays, 0, 0);
            if (compareDateV5(oDt.value, sCompareDt, 0) > 0) { sSetValue = sCompareDt; }
        }
        // Set Date
        if (!IsBlank(sSetValue)) {
            oDt.value = sSetValue;
            SetValueByID("hd" + sDt, '', oDt.value);
            if (oDt2 != null) oDt2.value = oDt.value;
        }
        oDt.style.fontWeight = ((IsBlank(sSetValue)) ? "" : "Bold");
    }
    // ---------------------------------------------------------

    // ------ Calculate Target End Date ------------------------
    if (jType > 0) {
        return TnACalendar_CalculateTargetEndDate(iRow, 0);
    }
    // ---------------------------------------------------------
    return true;
}

function TnACalendar_SetActualDate(iRow, jType) {
    var sDt, sVal = "";

    // --- Initialize Variables --------------------------------
    sDt = "TnACalendar_" + ((jType > 0) ? "StartActual" : "Actual") + "_" + iRow;
    if (GetValueByID("chk" + sDt, 'chk')) sVal = GetSystemDateV5(0);
    SetValueByID("txt" + sDt, '', sVal);
    SetValueByID("hd" + sDt, '', sVal);
    SetAttributeByID("txt" + sDt, '', 'select', '');
    // ---------------------------------------------------------
}
// ---------------------------------------------------------

// ------- Open PO TnA Wizard ------------------------------
function TnACalendar_OpenWizard(sTnARowID, iRow) {
    var sActualDt = GetValueByID('txtTnACalendar_Actual_' + iRow);
    jsCallMasterForm('POTNAWIZ', TnACalendar_POItemDtlRowID, TnACalendar_OptionID, sTnARowID, sActualDt);
}
// ---------------------------------------------------------
// ==============================================================================================

// ===================== Validate & Save Calendar ===============================================
function TnACalendar_SaveTnA() {
    var str = '', strVal = '', iActivityType, iActivityCount = 0, bVal = false, bIsInclude;

    for (i = TnACalendar_Heading_Rows; i < TnACalendar_Records; i++) {
        bIsInclude = GetValueByID('chkTnACalendar_Include_' + i, 'chk');
        iActivityType = getNumeric(GetValueByID('hdTnACalendar_ActivityType_' + i, ''));
        
        if (bIsInclude) iActivityCount++;
        if (getNumeric(GetValueByID('hdTnACalendar_RowType_' + i, '')) > 50) continue;

        bVal = false;
        if (bIsInclude) {
            if (!TnACalendar_CheckTargetDate(i, 0, 1)) { TnACalendar_SetIndex(i); return false; }
            if (!TnACalendar_CheckActualDate(i, 0)) { TnACalendar_SetIndex(i); return false; }
            
            if ('23'.indexOf(iActivityType) >= 0) {
                if (!TnACalendar_CheckTargetDate(i, 1, 1)) { TnACalendar_SetIndex(i); return false; }
                if (!TnACalendar_CheckActualDate(i, 1)) { TnACalendar_SetIndex(i); return false; }
            }
            bVal = TnACalendar_CheckIfTargetChanged(i);
            if (bVal && !GetValueByID('chkTnACalendar_EstimatedDtRevisionReason_' + i, 'chk') && IsBlank(GetValueByID('txtTnACalendar_EstimatedDtRevisionRemarks_' + i, '')))       // Target Revised
            {
                alert('Activity Target has been revised.\n\nPlease specify the reason for the change.');
                SetAttributeByID('txtTnACalendar_EstimatedDtRevisionRemarks_' + i, '', 'focus', '');
                TnACalendar_SetIndex(i); return false;
            }
        }      // Chk Include

        str += (IsBlank(str) ? "" : "|~!");

        //TnaID & Include (2)0-1
        str += GetValueByID('hdTnACalendar_RowID_' + i, '');
        str += '|' + ((bIsInclude) ? 1 : 0);
                    
        // Activity(4)2-5
        str += '|' + GetValueByID('hdTnACalendar_ActivityDescr_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_ActivityID_' + i, '');
        str += '|' + iActivityType;
        str += '|' + GetValueByID('txtTnACalendar_ActivityRemarks_' + i, '');

//        if (document.Form1.chkNotReqd != null && document.Form1.chkNotReqd[i] != null)
//            str += ((document.Form1.chkNotReqd[i].checked) ? 1 : 0);

        // Dates(4)6-9
        str += '|' + GetValueByID('txtTnACalendar_Target_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_StartTarget_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_Actual_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_StartActual_' + i, '');

        // Responsibility(2) 10-11
        str += '|' + GetValueByID('cboTnACalendar_Responsibility_' + i, '');
        str += '|' + GetValueByID('cboTnACalendar_JointResponsibility_' + i, '');

        //Item Material(6) 12-17
        str += '|' + GetValueByID('hdTnACalendar_ItemTypeID_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_ItemTypeDescr_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_CategoryID_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_CategoryDescr_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_MaterialID_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_MaterialDescr_' + i, '');

        // Qty(2) 18-19
        str += '|' + GetValueByID('txtTnACalendar_ReqdQty_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_ProdCapacity_' + i, ''); 
      
        //Remarks & Holiday(5) 20-24
        str += '|' + GetValueByID('tdTnACalendar_TargetHoliday_' + i, 'html');
        str += '|' + GetValueByID('tdTnACalendar_StartTargetHoliday_' + i, 'html');
        str += '|' + GetValueByID('txtTnACalendar_PlanDt_' + i, '');
        str += '|' + GetValueByID('tdTnACalendar_PlanHoliday_' + i, 'html');
        str += '|' + GetValueByID('cboTnACalendar_SubTeamMember_' + i, '');
        
        //Revision(2) 25-26
        str += '|' + GetValueByID('chkTnACalendar_EstimatedDtRevisionReason_' + i, 'nchk');
        str += '|' + GetValueByID('txtTnACalendar_EstimatedDtRevisionRemarks_' + i, '');
   
        // Sub Activity(7) 27-33
        str += '|' + GetValueByID('hdTnACalendar_SubActivityID_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_SubActivityEstimatedDt_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_SubActivityActualDt_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_SubActivityNextAction_' + i, '');
        str += '|' + GetValueByID('txtTnACalendar_SubActivityNextActionRemarks_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_SubActivityNextActionDs_' + i, '');
        str += '|' + GetValueByID('hdTnACalendar_SubActivityDeleteLastAction_' + i, '');

        // Re-Submit(1) 34
        str += '|' + GetValueByID('chkTnACalendar_Resubmit_' + i, 'nchk');

        // Common Activity(1) 35
        str += '|' + getInteger(GetValueByID('hdTnACalendar_CommonActivity_' + i));

        // Machine Qty 36
        str += '|' + getInteger(GetValueByID('txtTnACalendar_MachineQty_' + i));
        
        // Is Applicable 37
        str += '|' + getInteger(GetValueByID('hdTnACalendar_Applicable_' + i));
        // Add On text 38
        str += '|' + GetValueByID('txtTnACalendar_AddOn_' + i, '');

    }
            
    if (iActivityCount < 1) {
        alert("Please select atleast ONE Activity!!");
        return false;
    }

    SetValueByID('hdTnACalendar_Save', '', str);
    return true;
}
// ============================================================================================== /

// ============= Add An Activity Row ==============================================================
function TnACalendar_OpenActivityHelp(sAddOnInfo, iTnATypeID) {
    if (TnACalendar_CanTarget < 1) return;

    var sSearchON = 'numVal6 > -2';
    if (iTnATypeID == 52) sSearchON += ' AND numVal3 = 3 ';
    SetValueByID('hdTnACalendar_AddRowAddOnInfo', '', sAddOnInfo);
    jsOpenHelp("228", 'hdTnACalendar_AddRowDs', 'hdTnACalendar_AddRowID', 'btnTnACalendar_AddRow', sSearchON, -1, 1);
}

function TnACalendar_HelpSelected() {
    var i, arrIDs, arrMat, strIDs, sActivityID, sActivityDescr, sMaterialID = '', sVal;
    sActivityDescr = strTrans(GetValueByID('hdTnACalendar_AddRowDs'), "'", "&#39;");
    strIDs = GetValueByID('hdTnACalendar_AddRowID');
    if (IsBlank(strIDs)) return;
       
    arrIDs = strIDs.split("|"); 
    if (arrIDs.length < 4) return;
    sActivityID = arrIDs[0];
    if (IsBlank(sActivityID)) return;

    sVal = GetValueByID('hdTnACalendar_AddRowAddOnInfo');
    arrMat = sVal.split("|");
    if (arrMat.length > 5) sMaterialID = arrMat[5];

    // --- check for Duplicacy -------------------------------------------------------------
    for (i = TnACalendar_Heading_Rows; i < TnACalendar_Records; i++) {
        if (allTrim(GetValueByID('hdTnACalendar_ActivityID_' + i)) == allTrim(sActivityID) && allTrim(GetValueByID('hdTnACalendar_MaterialID_' + i)) == allTrim(sMaterialID)) {
                TnACalendar_SetIndex(i);
                SetValueByID('chkTnACalendar_Include_' + i, 'chk', true);
                SetAttributeByID('txtTnACalendar_Target_' + i, '', 'focus', '');
                return false;           
        }
    } //for
    // --------------------------------------------------------------------------------------

    // --- Initialize Variables -------------------------------------------------------------
    var iRowType = 0, sTnAID = '', iActivityType = 0, iActivityStage = 0, sActivityStageDescr = '', iSelected = 1, iResubmit = 0,
        dSysEstimatedDt = '', dEstimatedDt = '', dPlanDt = '', dActualDt = '', dStartSysEstimated = '', dStartEstimatedDt = '', dStartActualDt = '', iActivityDays = 0,
        dOriginalEstimatedDt = '', dOriginalStartEstimatedDt = '', sIsHoliday = '', sStartIsHoliday = '', sPlanIsHoliday = '', sSubTeamID = '', sSubTeamMemberID = '', iJointID = 0, sRemarks = '',
        dTestValidUpto = '', iTestValid = 0, iCheckListCount = 0, iCommentCount = 0, iUnreadComment = 0, iEnclCount = 0,
        dReqdQty = 0, dProdQty = 0, dProdCapacity = 0, dProdTimeProjections = 0, sActivityHistory = '', sUnitDs = '',
        iEstimatedDtRevisionReason = 0, sEstimatedDtRevisionRemarks = '',
        sItemTypeID = '', sItemTypeDescr = '', sCategoryID = '', sCategoryDescr = '', sMaterialDescr = '',
        sSubActivityDescr = '', sSubActivityID = '', dSubActEstimatedDt = '', sSubActivityNextAction = '', dSubActActualDt = '', sSubActivityNextActionRemarks = '', sSubActivityNextActionDs = '', iSubActivityDeleteLastAction = 0,
        sTargetRevisionLogString = '', sSubActLogString = '', sSubActivityActionString = '', iCanLastSubAct = 0, iCanNextSubAct = 0, iMyActivity = 1, iCommonActivity = 0, iMachineQty = 0,  iAssoMachineCount = 0;
    // --------------------------------------------------------------------------------------   

   // --- Build Variables ------------------------------------------------------------------
    sActivityDescr = strTrans(sActivityDescr, "'", "&#39;");
    iActivityType = getInteger(arrIDs[2]);
    dTestValidUpto = arrIDs[3];
    if (arrIDs.length > 7) iActivityStage = getNumeric(arrIDs[7]);
    dEstimatedDt = GetSystemDateV5(0);
    dStartEstimatedDt = GetSystemDateV5(0);

    if (arrMat.length > 0) sItemTypeID = arrMat[0];
    if (arrMat.length > 1) sItemTypeDescr = arrMat[1];
    if (arrMat.length > 2) sCategoryDescr = arrMat[2];
    if (arrMat.length > 2) sMaterialDescr = arrMat[3];
    if (arrMat.length > 4) sCategoryID = arrMat[4];
    // --------------------------------------------------------------------------------------

    // --- Add Row --------------------------------------------------------------------------
    TnACalendar_addItem(iRowType, sTnAID, sActivityDescr, sActivityID, iActivityType, iCommonActivity, iActivityStage, sActivityStageDescr, iSelected, iResubmit, 
        dSysEstimatedDt, dEstimatedDt, dPlanDt, dActualDt, dStartSysEstimated, dStartEstimatedDt, dStartActualDt, iActivityDays, 
        dOriginalEstimatedDt, dOriginalStartEstimatedDt, sIsHoliday, sStartIsHoliday, sPlanIsHoliday, sSubTeamID, sSubTeamMemberID, iJointID, sRemarks,
        dTestValidUpto, iTestValid, iCheckListCount, iCommentCount, iUnreadComment, iEnclCount,
        dReqdQty, dProdQty, dProdCapacity, dProdTimeProjections, sActivityHistory, sUnitDs, iEstimatedDtRevisionReason, sEstimatedDtRevisionRemarks,
        sItemTypeID, sItemTypeDescr, sCategoryID, sCategoryDescr, sMaterialID, sMaterialDescr, 
        sSubActivityDescr, sSubActivityID, dSubActEstimatedDt, sSubActivityNextAction, dSubActActualDt, sSubActivityNextActionRemarks, sSubActivityNextActionDs, iSubActivityDeleteLastAction,
        sTargetRevisionLogString, sSubActLogString, sSubActivityActionString, iCanLastSubAct, iCanNextSubAct, iMyActivity, iMachineQty, iAssoMachineCount);
    // --------------------------------------------------------------------------------------

    // --- Focus on New Row -----------------------------------------------------------------
    TnACalendar_SetIndex(TnACalendar_Records - 1);
    SetValueByID('hdTnACalendar_Target2_' + (getInteger(TnACalendar_Records) - 1), '', '');
    SetValueByID('hdTnACalendar_StartTarget2_' + (getInteger(TnACalendar_Records) - 1), '', '');
    SetAttributeByID('txtTnACalendar_Target_' + (getInteger(TnACalendar_Records) - 1), '', 'select', '');
    // --------------------------------------------------------------------------------------
}
// ================================================================================================

// ===================== Validate & Save Calendar ===============================================
function TnACalendar_ActivityNotApplicable() {
    var str = '', strVal = '', iActivityType, iActivityCount = 0, bVal = false, bIsInclude;

    for (i = TnACalendar_Heading_Rows; i < TnACalendar_Records; i++) {
        bIsInclude = GetValueByID('chkTnACalendar_Include_' + i, 'chk');
        iActivityType = getNumeric(GetValueByID('hdTnACalendar_ActivityType_' + i, ''));

        if (!bIsInclude) {
            iActivityCount++;
            if (GetValueByID('txtTnACalendar_ActivityRemarks_' + i, '') == '') {
                alert("Please Enter Remarks for Not Applicable Activity!!");
                return false;
            }
            str += (IsBlank(str) ? "" : "|~!");

            //TnaID & Include (2)0-1
            str += GetValueByID('hdTnACalendar_RowID_' + i, '');
            str += '|' + ((bIsInclude) ? 1 : 0);

            // Activity(4)2-5
            str += '|' + GetValueByID('hdTnACalendar_ActivityDescr_' + i, '');
            str += '|' + GetValueByID('hdTnACalendar_ActivityID_' + i, '');
            str += '|' + iActivityType;
            str += '|' + GetValueByID('txtTnACalendar_ActivityRemarks_' + i, '');
        }   
    }

    if (iActivityCount < 1) {
        alert("Please uncheck atleast ONE Activity!!");
        return false;
    }

    SetValueByID('hdTnACalendar_NotApplicable', '', str);
    SetAttributeByID('btnNotApplicable', '', 'click', '');
    return true;
}
// ============================================================================================== /
