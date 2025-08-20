// ============= Constants ========================================================================
//------ Constants ------//
var tblSamplingTnA = null;
var SamplingTnA_Cols = 0;
var SamplingTnA_Heading_Rows = 0;
var SamplingTnA_Records = 0;

var SamplingTnA_ListIndex = -1;
var SamplingTnA_TnAMinDays = -1;
var SamplingTnA_TnAMaxDays = -1;
var SamplingTnA_CanTarget = 0;
var SamplingTnA_CanActual = 0;
var SamplingTnA_UserType = 0;
var SamplingTnA_CanViewLog = 0;
var SamplingTnA_IsColor = 0;
var SamplingTnA_TeamCombo = '';
var SamplingTnA_AssoCombo = '';
var SamplingTnA_RqstDT = '';
var SamplingTnA_TnAEndDt = '';
var SamplingTnA_TnADays = 0;
var SamplingTnA_SamplingDays = 0;
var SamplingTnA_MaintainTargetRevisionLog = 0;
var SamplingTnA_OptionID = '';

function SamplingTnA_setVars(sOptionID, iScreenType, iUserType, iTnAMinDays, iTnAMaxDays, iCanTarget, iCanActual, 
        iMaintainTargetRevisionLog, iCanViewLog, iIsColor, sTeamCombo, sAssoCombo, sRqstDT, sTnAEndDt, iTnADays) 
 {
    var sVal;
    SamplingTnA_OptionID = sOptionID;
    SamplingTnA_UserType = iUserType;

    SamplingTnA_TnAMinDays = iTnAMinDays;
    SamplingTnA_TnAMaxDays = iTnAMaxDays;
    SamplingTnA_CanTarget = iCanTarget;
    SamplingTnA_CanActual = iCanActual;
    SamplingTnA_MaintainTargetRevisionLog = iMaintainTargetRevisionLog;
    SamplingTnA_CanViewLog = iCanViewLog;

    SamplingTnA_IsColor = iIsColor;
    SamplingTnA_TeamCombo = sTeamCombo;
    SamplingTnA_AssoCombo = sAssoCombo;

    SamplingTnA_RqstDT = sRqstDT;
    SamplingTnA_TnAEndDt = sTnAEndDt;
    SamplingTnA_TnADays = ((iTnADays > 0) ? iTnADays : 1);    
    SamplingTnA_SamplingDays = DateDifferenceV5(SamplingTnA_RqstDT, SamplingTnA_TnAEndDt, 0);

    tblSamplingTnA = GetObjectByID('SamplingTnA_Table');
    
    // ------- Put Heading ---------------------------------------------
    SamplingTnA_Cols = 11;

    sVal = "&nbsp;"
        + "|<input type='checkbox' name='chkSamplingTnA_IncludeAll' id='chkSamplingTnA_IncludeAll' value='1' onclick=SetArrayValueByID('chkSamplingTnA_Include','chk',this.checked,SamplingTnA_Records,true) style='visibility:hidden' />"
        + "|<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('047') >Activity</a>"
        + "|Color|Target<br />Date|Actual<br />Date|Responsibility|Joint|Remarks";
    SamplingTnA_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function SamplingTnA_SetIndex(iNewIndex) {
    if (iNewIndex == SamplingTnA_ListIndex) return;
    SamplingTnA_ListIndex = iNewIndex;
    jsTableSelectRow(tblSamplingTnA, iNewIndex, SamplingTnA_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
// --- Column Headings ------------------------------------------------------------------
function SamplingTnA_putHeading(sHeading) {
    if (tblSamplingTnA == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

	jsTableClearRows(objRow);

	objRow = tblSamplingTnA.rows[0];
	if (objRow == undefined) {
	    objRow = tblSamplingTnA.insertRow(SamplingTnA_Records);
	    SamplingTnA_Records++;
	}
	SamplingTnA_Heading_Rows++;

	aCells = sHeading.split("|");

	for (i = 0, iCol = 0; i < aCells.length; i++) {
	    if (SamplingTnA_IsColor < 1 && i == 3) continue;
	    objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";
		if (i == 8) objCell.colSpan = "3";

		iWidth = ((i == 2 || i == 8) ? "30%" : ((i == 3) ? "10%" : "1%"));

		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
// --------------------------------------------------------------------------------------

// --- Add Item Row ---------------------------------------------------------------------
function SamplingTnA_addItem(sTnAID, sActivityDescr, sActivityID, iActivityType, iResubmit, dEstimatedDt, dStartEstimatedDt, dActualDt, dStartActualDt, iActivityDays,
        sSubTeamID, iJointID, sRemarks, iSelected, iCommentCount, iUnreadComment, iEnclCount,
        dOriginalEstimatedDt, dOriginalStartEstimatedDt, sIsHoliday, sStartIsHoliday, iEstimatedDtRevisionReason, sEstimatedDtRevisionRemarks,
        sColorDescr, sColorID, sSRColorRowID, iIsColor, sComponentDescr, sSRComponentRowID, iIsComponent,
        sSubActivityDescr, sSubActivityID, dSubActEstimatedDt, sSubActivityNextAction, dSubActActualDt, sSubActivityNextActionRemarks, sSubActivityNextActionDs, iSubActivityDeleteLastAction, 
        sTargetRevisionLogString, sSubActLogString, sSubActivityActionString, iCanLastSubAct, iCanNextSubAct, iMyActivity) 
{

    if (tblSamplingTnA == null) return;

    var i, iCol, iRow, sRowID, iVal, sVal, sVal1, sVal2, sHTML, sAlign, iWidth, objRow, objCell;

    var butup, bShow, bAny, bCan, sFld = '', aCells, aComps, arrOpt, arrOptCol, j, iOpt;

    iRow = SamplingTnA_Records;
    objRow = tblSamplingTnA.insertRow(iRow);
    SamplingTnA_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sTnAID == undefined || sTnAID == null) sTnAID = "";
    sRowID = sTnAID; if (IsBlank(sRowID)) sRowID = 'New_' + iRow;

    sFld = allTrim(sActivityID) + allTrim(sColorID) + allTrim(sSRComponentRowID);

    for (i = 0, iCol = 0; i < SamplingTnA_Cols; i++) {
        if (SamplingTnA_IsColor < 1 && i == 3) continue;
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - SamplingTnA_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdSamplingTnA_RowID_" + iRow + "' name='hdSamplingTnA_RowID_" + iRow + "' value='" + sRowID + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_ActivityDescr_" + iRow + "' name='hdSamplingTnA_ActivityDescr_" + iRow + "' value='" + sActivityDescr + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_ActivityID_" + iRow + "' name='hdSamplingTnA_ActivityID_" + iRow + "' value='" + sActivityID + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_ActivityType_" + iRow + "' name='hdSamplingTnA_ActivityType_" + iRow + "' value='" + iActivityType + "' />"
                    + "<input type='hidden' id='hdSamplingTnA_ActivityDays_" + iRow + "' name='hdSamplingTnA_ActivityDays_" + iRow + "' value='" + iActivityDays + "' />";

                sHTML += "<input type='hidden' id='hdSamplingTnA_ColorDescr_" + iRow + "' name='hdSamplingTnA_ColorDescr_" + iRow + "' value='" + sColorDescr + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_ColorID_" + iRow + "' name='hdSamplingTnA_ColorID_" + iRow + "' value='" + sColorID + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_SRColorRowID_" + iRow + "' name='hdSamplingTnA_SRColorRowID_" + iRow + "' value='" + sSRColorRowID + "' />"
                    + "<input type='hidden' id='hdSamplingTnA_IsColor_" + iRow + "' name='hdSamplingTnA_IsColor_" + iRow + "' value='" + iIsColor + "' />";

                sHTML += "<input type='hidden' id='hdSamplingTnA_OriginalEstimatedDt_" + iRow + "' name='hdSamplingTnA_OriginalEstimatedDt_" + iRow + "' value='" + dOriginalEstimatedDt + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_OriginalStartEstimatedDt_" + iRow + "' name='hdSamplingTnA_OriginalStartEstimatedDt_" + iRow + "' value='" + dOriginalStartEstimatedDt + "' />"
                    + "<input type='hidden' id='hdSamplingTnA_StartTarget2_" + iRow + "' name='hdSamplingTnA_StartTarget2_" + iRow + "' value='" + dStartEstimatedDt + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_Target2_" + iRow + "' name='hdSamplingTnA_Target2_" + iRow + "' value='" + dEstimatedDt + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_StartActual2_" + iRow + "' name='hdSamplingTnA_StartActual2_" + iRow + "' value='" + dStartActualDt + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_Actual2_" + iRow + "' name='hdSamplingTnA_Actual2_" + iRow + "' value='" + dActualDt + "' />";
                    
                sHTML += "<input type='hidden' id='hdSamplingTnA_ComponentDescr_" + iRow + "' name='hdSamplingTnA_ComponentDescr_" + iRow + "' value='" + sComponentDescr + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_SRComponentRowID_" + iRow + "' name='hdSamplingTnA_SRComponentRowID_" + iRow + "' value='" + sSRComponentRowID + "' />"
				    + "<input type='hidden' id='hdSamplingTnA_IsComponent_" + iRow + "' name='hdSamplingTnA_IsComponent_" + iRow + "' value='" + iIsComponent + "' />";

                sHTML += "<input type='hidden' id='hdSamplingTnA_SubActivityID_" + iRow + "' name='hdSamplingTnA_SubActivityID_" + iRow + "' value='" + sSubActivityID + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_SubActivityNextAction_" + iRow + "' name='hdSamplingTnA_SubActivityNextAction_" + iRow + "' value='" + sSubActivityNextAction + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_SubActivityNextActionDs_" + iRow + "' name='hdSamplingTnA_SubActivityNextActionDs_" + iRow + "' value='" + sSubActivityNextActionDs + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_SubActivityDeleteLastAction_" + iRow + "' name='hdSamplingTnA_SubActivityDeleteLastAction_" + iRow + "' value='" + iSubActivityDeleteLastAction + "' />"
			        + "<input type='hidden' id='hdSamplingTnA_TargetRevisionLogString_" + iRow + "' name='hdSamplingTnA_TargetRevisionLogString_" + iRow + "' value='" + sTargetRevisionLogString + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkSamplingTnA_Include_" + iRow + "' name='chkSamplingTnA_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (SamplingTnA_CanTarget > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Activity Descr
                sVal = sActivityDescr;
                if (iIsComponent > 0 && !IsBlank(sComponentDescr)) sVal += " (" + sComponentDescr + ")"
                sHTML = "<a id='ancSamplingTnA_ActivityDescr_" + iRow + "' name='ancSamplingTnA_ActivityDescr_" + iRow + "' "
                    + " class='questext2' " + (SamplingTnA_CanTarget > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkSamplingTnA_Include_" + iRow + "') >" + sVal + "</a>&nbsp;";
                break;

            case 3:             // Color Descr
                if (iIsColor < 1) sColorDescr = "";
                sHTML = "<span id='spnSamplingTnA_ColorDescr_" + iRow + "' name='spnSamplingTnA_ColorDescr_" + iRow + "' "
                    + " class='questext2' >" + sColorDescr + "</span>&nbsp;";
                break;

            case 4:         // Target Date
                sHTML = "<table width='100%' cellpadding='0' cellspacing='0' border='0'>";

                // ---- Start Target Date ----------------------------
                bCan = (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt) && IsBlank(dStartActualDt));
                bShow = ('23'.indexOf(iActivityType) >= 0);
                sHTML += "<tr style='display:" + (bShow ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>" + ((iActivityType == '2') ? "Submission" : "Start") + ":&nbsp;</td>";
                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                sHTML += JSGetC1DateTextHTML("txtSamplingTnA_StartTarget_" + iRow, "hdSamplingTnA_StartTarget_" + iRow, dStartEstimatedDt, 0, bCan, true, 0, true, "SamplingTnA_CheckTargetDate(" + iRow + ", 1)", "OnMouseOver", "OnMouseOver", "", "");
                sHTML += "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Start Target Date - Holiday Descr ------------
                sHTML += "<tr id='trSamplingTnA_StartTargetHoliday_" + iRow + "' name='trSamplingTnA_StartTargetHoliday_" + iRow + "' style='display:" + (bShow && !IsBlank(sStartIsHoliday) ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                sHTML += "<td nowrap colspan='2' class='ErrorMessage XXSmall' id='tdSamplingTnA_StartTargetHoliday_" + iRow + "' name='tdSamplingTnA_StartTargetHoliday_" + iRow + "'>" + sStartIsHoliday + "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Target Date ----------------------------------
                bCan = (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt));
                bShow = true;
                sHTML += "<tr>";
                if ('23'.indexOf(iActivityType) >= 0) {
                    sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>" + ((iActivityType == '2') ? "Approval" : "End") + ":&nbsp;</td>";
                    sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                }
                else sHTML += "<td nowrap width='100%' colspan='3' class='questext2'>";

                sHTML += JSGetC1DateTextHTML("txtSamplingTnA_Target_" + iRow, "hdSamplingTnA_Target_" + iRow, dEstimatedDt, 0, bCan, true, 0, true, "SamplingTnA_CheckTargetDate(" + iRow + ", 0)", "OnMouseOver", "OnMouseOver", "", "");
                sHTML += "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Target Date - Holiday Descr ------------------
                sHTML += "<tr id='trSamplingTnA_TargetHoliday_" + iRow + "' name='trSamplingTnA_TargetHoliday_" + iRow + "' style='display:" + (!IsBlank(sIsHoliday) ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                sHTML += "<td nowrap colspan='2' class='ErrorMessage XXSmall' id='tdSamplingTnA_TargetHoliday_" + iRow + "' name='tdSamplingTnA_TargetHoliday_" + iRow + "'>" + sIsHoliday + "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Target Date - Revision Remarks ---------------
                bShow = (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt));
                if (bShow) bShow = !IsBlank(dOriginalEstimatedDt) && allTrim(dEstimatedDt) != allTrim(dOriginalEstimatedDt);
                if (!bShow && '23'.indexOf(iActivityType) >= 0) bShow = !IsBlank(dOriginalStartEstimatedDt) && allTrim(dStartEstimatedDt) != allTrim(dOriginalStartEstimatedDt);
                sHTML += "<tr id='trSamplingTnA_EstimatedDtRevisionRemarks_" + iRow + "' name='trSamplingTnA_EstimatedDtRevisionRemarks_" + iRow + "' style='display:" + (bShow ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='ErrorMessage XXSmall'>";

                sHTML += "<table width='100%' cellpadding='0' cellspacing='0' border='0'><tr>";
                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='ErrorMessage XXSmall'>";
                sHTML += "&nbsp;<input type='checkbox' id='chkSamplingTnA_EstimatedDtRevisionReason_" + iRow + "' name='chkSamplingTnA_EstimatedDtRevisionReason_" + iRow + "' "
                    + " value='" + sRowID + "' " + ((iEstimatedDtRevisionReason > 0) ? " checked " : "") + "  style='display:" + (iActivityType == 2 ? "" : "none") + "' />";
                if (iActivityType != 2) sHTML += "*";
                sHTML += "&nbsp;</td>";
                if (iActivityType == 2) {
                    sHTML += "<td nowrap width='99%' colspan='1' align='' class='ErrorMessage XXSmall'>";
                    sHTML += "<a class='questext' href=javascript:SetCheckBoxByID('chkSamplingTnA_EstimatedDtRevisionReason_" + iRow + "') >Rejected</a>";
                    sHTML += ":&nbsp;</td>";
                }
                sHTML += "</tr></table>";
                sHTML += "</td>";

                sHTML += "<td nowrap colspan='2' class=''>";
                sHTML += "<input type='text' id='txtSamplingTnA_EstimatedDtRevisionRemarks_" + iRow + "' name='txtSamplingTnA_EstimatedDtRevisionRemarks_" + iRow + "' maxlength='500' value='" + sEstimatedDtRevisionRemarks + "' class='InputBorder questext2' style='width: 95%; background-color: transparent;' />";
                sHTML += "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Target Revision Log --------------------------
                 sVal = SamplingTnA_DisplayTargetRevisionLog(sFld, iRow, iActivityType, sTargetRevisionLogString);
                 if (!IsBlank(sVal)) sHTML += "<tr><td nowrap colspan='3'>" + sVal + "</td></tr>";
                // ---------------------------------------------------
                sHTML += "</table>";
                break;

            case 5:         // Actual Date
                bAny = false;
                sHTML = "<table width='100%' cellpadding='0' cellspacing='0' border='0'>";

                // ---- Start Actual Date ----------------------------
                bCan = ('5678'.indexOf(iActivityType) < 1 && SamplingTnA_CanActual > 0 && iMyActivity > 0 && IsBlank(dActualDt));
                bShow = ('23'.indexOf(iActivityType) >= 0); if (!bAny) bAny = bShow;

                sHTML += "<tr style='display:" + (bShow ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>"
		            + "<input type='checkbox' id='chkSamplingTnA_StartActual_" + iRow + "' name='chkSamplingTnA_StartActual_" + iRow + "' "
                        + " " + (IsBlank(dStartActualDt) ? "" : " checked ") + " value='1' "
                        + " " + (bCan ? " onclick=javascript:SamplingTnA_SetActualDate(" + iRow + ",1) " : " disabled ") + " />"
		            + "</td>"
                sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                sHTML += JSGetC1DateTextHTML("txtSamplingTnA_StartActual_" + iRow, "hdSamplingTnA_StartActual_" + iRow, dStartActualDt, 0,
                            bCan, false, 0, true, "SamplingTnA_CheckActualDate(" + iRow + ",1)", "OnMouseOver", "OnMouseOver", "", "");
                sHTML += "</td>";
                sHTML += "</tr>";

                // ---- Resubmit -------------------------------------
                if (bCan && iActivityType == 2 && !IsBlank(dStartActualDt)) {
                    sHTML += "<tr style='display:" + (bShow ? "" : "none") + "' >";
                    sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>&nbsp;</td>"
                    sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                    sHTML += "<input type='checkbox' id='chkSamplingTnA_Resubmit_" + iRow + "' name='chkSamplingTnA_Resubmit_" + iRow + "' "
                            + " " + ((iResubmit > 0) ? " checked " : "") + " value='1' />";
                    sHTML += "<a class='questext' href=javascript:SetCheckBoxByID('chkSamplingTnA_Resubmit_" + iRow + "') >Resubmit</a>";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }
                // ---------------------------------------------------

                // ---------------------------------------------------

                // ---- Actual Date ----------------------------------
                bCan = ('5678'.indexOf(iActivityType) < 1 && SamplingTnA_CanActual > 0 && iMyActivity > 0);
                bShow = ('5678'.indexOf(iActivityType) < 1 || !IsBlank(dActualDt)); if (!bAny) bAny = bShow;

                sHTML += "<tr style='display:" + (bShow ? "" : "none") + "'>";
                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>"
		            + "<input type='checkbox' id='chkSamplingTnA_Actual_" + iRow + "' name='chkSamplingTnA_Actual_" + iRow + "' "
                        + " " + (IsBlank(dActualDt) ? "" : " checked ") + " value='1' "
                        + " " + (bCan ? " onclick=javascript:SamplingTnA_SetActualDate(" + iRow + ",0) " : " disabled ") + " />"
		            + "</td>"
                sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                sHTML += JSGetC1DateTextHTML("txtSamplingTnA_Actual_" + iRow, "txtSamplingTnA_Actual_" + iRow, dActualDt, 0,
                            bCan, false, 0, true, "SamplingTnA_CheckActualDate(" + iRow + ",0)", "OnMouseOver", "OnMouseOver", "", "");
                sHTML += "</td>";
                sHTML += "</tr>";
                // ---------------------------------------------------

                // ---- Next Sub Activity ----------------------------
                if ('5678'.indexOf(iActivityType) >= 0 && !IsBlank(sTnAID) && !IsBlank(sSubActivityActionString) && SamplingTnA_CanActual > 0 && iCanNextSubAct > 0 && IsBlank(dActualDt)) {
                    sHTML += "<tr><td colspan='3'>";
                    sHTML += "<table id='tblSamplingTnA_SubActNext_" + iRow + "' name='tblSamplingTnA_SubActNext_" + iRow + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";

                    sHTML += "<tr><td nowrap colspan='2' class='silver questext2 Bold'>"
                    sHTML += "" + sSubActivityDescr + "</td>";
                    sHTML += "<td nowrap align='right' valign='bottom' class='silver ErrorMessage Bold'>";
                    sHTML += JSGetC1DateTextHTML("txtSamplingTnA_SubActivityEstimatedDt_" + iRow, "hdSamplingTnA_SubActivityEstimatedDt_" + iRow, dSubActEstimatedDt, 0, (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt)), true, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                    sHTML += "</td>";
                    sHTML += "</tr>";

                    arrOpt = sSubActivityActionString.split("|");
                    for (iOpt = 0; iOpt < arrOpt.length; iOpt++) {
                        if (IsBlank(arrOpt[iOpt])) continue;
                        arrOptCol = arrOpt[iOpt].split("~");
                        if (arrOptCol.length < 2) continue;

                        sHTML += "<tr><td nowrap width='1%' align='right' valign='top' class='questext2'>"
                        sHTML += "<input type='hidden' id='hdSamplingTnA_SubActivityActionDs_" + iRow + "_" + iOpt + "' name='hdSamplingTnA_SubActivityActionDs_" + iRow + "' value='" + arrOptCol[0] + "' />";
                        sHTML += "<input type=radio id='rdSamplingTnA_SubActivityNextAction_" + iRow + "_" + iOpt + "' name='rdSamplingTnA_SubActivityNextAction_" + iRow + "' "
                            + " value='" + arrOptCol[1] + "' " + ((allTrim(arrOptCol[1]) == allTrim(sSubActivityNextAction)) ? " checked " : "") + " "
                            + " onclick='SamplingTnA_SetSubActivityAction(" + iRow + "," + iOpt + ")' /></td>";

                        sHTML += "<td nowrap width='98%' align='left' valign='top' class='BorderBottom questext2'>";
                        sHTML += "<a class='questext' href='javascript:SamplingTnA_SetSubActivityAction(" + iRow + "," + iOpt + ")'>" + arrOptCol[0] + "</a>";
                        sHTML += "</td>";

                        if (iOpt == 0) {
                            sHTML += "<td noWrap width='1%' align='right' valign='top' rowspan='" + arrOpt.length + "' class='questext2'>";
                            sHTML += "<span id='spnSamplingTnA_SubActivityActualDt_" + iRow + "' name='spnSamplingTnA_SubActivityActualDt_" + iRow + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                            sHTML += JSGetC1DateTextHTML("txtSamplingTnA_SubActivityActualDt_" + iRow, "hdSamplingTnA_SubActivityActualDt_" + iRow, dSubActActualDt, 0, true, true, 0, true, "", "Always", "OnMouseOver", "", "");
                            sHTML += "</span></td>";
                        }
                        sHTML += "</tr>";
                    }

                    sHTML += "<tr id='trSamplingTnA_SubActivityRemark_" + iRow + "' name='trSamplingTnA_SubActivityRemark_" + iRow + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                    sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2'>&nbsp;";
                    sHTML += "<img alt='' src='" + jRootPath + "/sysImages/clipempty.gif' /></td>";
                    sHTML += "<td nowrap colspan='2' width='99%' align='right' valign='top' class='questext2'>";
                    sHTML += "<input type='text' name='hdSamplingTnA_SubActivityNextActionRemarks_" + iRow + "' id='hdSamplingTnA_SubActivityNextActionRemarks_" + iRow + "' maxlength='100' value='" + sSubActivityNextActionRemarks + "' class='InputBorder questext2' style='width: 100%; background-color: transparent;' />";
                    sHTML += "</td></tr>";
                    sHTML += "</table>";
                    sHTML += "</td></tr>";
                    bAny = true;
                }
                // ---------------------------------------------------

                // ---- Sub Activity Log -----------------------------
                sVal = SamplingTnA_DisplaySubActLog(sFld, iRow, sSubActLogString, iCanLastSubAct, iSubActivityDeleteLastAction);
                if (!IsBlank(sVal))
                { sHTML += "<tr><td colspan='3'>" + sVal + "</td></tr>"; bAny = true; }
                // ---------------------------------------------------

                if (!bAny) sHTML += "<tr><td colspan='3' class='FourPX'>&nbsp;</td></tr>";

                sHTML += "</table>";
                break;

            case 6:             // Responsibility
                iVal = 0; if (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt)) iVal = 1;
                sHTML = jsBuildComboString("cboSamplingTnA_Responsibility_" + iRow + "", SamplingTnA_TeamCombo, sSubTeamID, iVal, "120px", true, "");
                break;

            case 7:             // Joint Responsibility
                iVal = 0; if (SamplingTnA_CanTarget > 0 && IsBlank(dActualDt) && iActivityType < 5) iVal = 1;
                sHTML = jsBuildComboString("cboSamplingTnA_JointResponsibility_" + iRow + "", strTrans(SamplingTnA_AssoCombo, 'Employee', '[None]'), iJointID, iVal, "70px", (iActivityType < 5), "");
                break;

            case 8:            // Remarks 
                sHTML = "<input type='text' id='txtSamplingTnA_ActivityRemarks_" + iRow + "' name='txtSamplingTnA_ActivityRemarks_" + iRow + "' " + ((SamplingTnA_CanTarget + SamplingTnA_CanActual > 0) ? "" : " readOnly ") + " value='" + sRemarks + "' maxlength=500 class='InputNoBorder questext2' style='Width:100%; background-color:transparent' />";
                break;

            case 9:         // Comments
                if (SamplingTnA_CanViewLog == 1 && !IsBlank(sTnAID)) {
                    sVal = jRootPath + "/sysImages/" + ((iCommentCount < 1) ? "clipempty.gif" : ((iUnreadComment > 0) ? "clipred.gif" : "clip.gif"));
                    sVal1 = ((iCommentCount < 1) ? "" : ((iUnreadComment > 0) ? iUnreadComment + " of " : "") + iCommentCount + " ") + "Comments";
                    sVal2 = "javascript:jsCallMasterForm(\"COMMENTS\", \"" + sTnAID + "\", \"63\", \"\", \"" + SamplingTnA_OptionID + "\")";
                    sHTML = "<img style='cursor: pointer' alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                }
                else { sHTML = "&nbsp;" }
                break;

            case 10:         // Enclosures
                if (SamplingTnA_CanViewLog == 1 && !IsBlank(sTnAID)) {
                    sVal = jRootPath + "/sysImages/" + ((iEnclCount < 1) ? "icon_saveallempty.gif" : "icon_saveall.gif");
                    sVal1 = iEnclCount + " Enclosures";
                    sVal2 = "javascript:jsCallMasterForm(\"ENCLOSURES\", \"" + sTnAID + "\", \"63\", \"\", \"" + SamplingTnA_OptionID + "\")";
                    sHTML = "<img style='cursor: pointer'  alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                }
                else { sHTML = "&nbsp;" }
                break;

            default: 		// Any column
                sHTML = i;
                break;
        } // switch



        objCell.innerHTML = sHTML;

        iWidth = ((i == 2 || i == 8) ? "30%" : ((i == 3) ? "10%" : "1%"));
        sAlign = ((i < 2) ? "right" : ((i < 6) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "SamplingTnA_SetIndex(" + iRow + ");");

    sVal = (SamplingTnA_CanTarget > 0 && SamplingTnA_Records > SamplingTnA_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkSamplingTnA_IncludeAll', 'chk', 'visibility', sVal);

}
// --------------------------------------------------------------------------------------
// ================================================================================================

// ===================== Display Target Revision Log ==============================================
function SamplingTnA_DisplayTargetRevisionLog(sActID, iRow, iActType, sSubActLogStr) {
    var iLoop, iLen, sSubHTML = '', sRtnVal = '', sVal = '', aSALog, aSARow;

    if (IsBlank(sSubActLogStr)) return "";
    aSALog = sSubActLogStr.split("|");
    if (IsBlank(aSALog[0])) return "";

    iLen = 0;
    for (iLoop = 0; iLoop < aSALog.length; iLoop++) {
        if (IsBlank(aSALog[iLoop])) continue;

        aSARow = aSALog[iLoop].split("~");

        sVal = "title='header=[Target Revision Log] body=[" + strTrans("By: " + aSARow[5] + "<br />On: " + aSARow[6], "'", "&#039;") + "]'";

        if (iLoop == 0)
            sSubHTML += "<tr id='exHdrSamplingTnA_TargetRevisionLog_" + sActID + "' name='exHdrSamplingTnA_TargetRevisionLog_" + sActID + "' style='display:block'>";
        else sSubHTML += "<tr " + sVal + " id='exRowSamplingTnA_TargetRevisionLog_" + sActID + "_" + (iLoop - 1) + "' name='exRowSamplingTnA_TargetRevisionLog_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

        sSubHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2 BorderTop'>";
        if (iLoop == 0 && aSALog.length > 1) {
            sSubHTML += "<img style='cursor: pointer' onclick=ShowTreeByID('RowSamplingTnA_TargetRevisionLog_" + sActID + "') "
                + " alt='' src='" + jRootPath + "/sysImages/plus.gif' name='exImgRowSamplingTnA_TargetRevisionLog_" + sActID + "' id='exImgRowSamplingTnA_TargetRevisionLog_" + sActID + "' />";
        }
        sSubHTML += "&nbsp;</td>";

        sSubHTML += "<td " + sVal + " width='99%' colspan='3' align='left' valign='top' class='questext2 BorderTop'>";
        if (iLoop == 0 && aSALog.length > 1)
            sSubHTML += "<a class='questext' href=javascript:ShowTreeByID('RowSamplingTnA_TargetRevisionLog_" + sActID + "') >";
        sVal = "";
        if (!IsBlank(aSARow[2])) sVal += "Target of " + aSARow[2];

        if (IsBlank(sVal) && '23'.indexOf(iActType) >= 0 && !IsBlank(aSARow[1]))
            sVal += ((iActType == 3) ? "Start" : "Submission") + " on " + aSARow[1];
        sVal += " was rescheduled";
        if (getNumeric(aSARow[3]) > 0) sVal += " as <span class='ErrorMessage Bold'>Rejected</span>";

        if (!IsBlank(aSARow[4])) sVal += "<br />" + aSARow[4];
        sSubHTML += sVal;
        sSubHTML += "</a></td>";

        sSubHTML += "</tr>";
        iLen++;
    }

    if (IsBlank(sSubHTML)) return "";

    sRtnVal += "<table id='tblSamplingTnA_TargetRevisionLog_" + sActID + "' name='tblSamplingTnA_TargetRevisionLog_" + sActID + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";
    sRtnVal += sSubHTML + "</table>";
    sRtnVal += "<input type='hidden' name='hdRowSamplingTnA_TargetRevisionLog_" + sActID + "_Length' id='hdRowSamplingTnA_TargetRevisionLog_" + sActID + "_Length' value='" + (iLen - 1) + "' />";
    return sRtnVal;
}
// ================================================================================================

// ===================== Sub Activity =========================================================== 
// --- Display Sub-TnA Log --------------------------------------------------------------
function SamplingTnA_DisplaySubActLog(sActID, iRow, sSubActLogStr, iCanUnDoLastSubAct, iSADelLastAction) {
    var iLoop, iLen, sHTML = '', sRtnVal = '', aSALog, aSARow, sToolTip;
    if (IsBlank(sSubActLogStr)) return '';

    aSALog = sSubActLogStr.split("|");
    if (IsBlank(aSALog[0])) return '';

    iLen = 0;
    for (iLoop = 0; iLoop < aSALog.length; iLoop++) {
        if (IsBlank(aSALog[iLoop])) continue;
        aSARow = aSALog[iLoop].split("~");
        sToolTip = "title='header=[Updation Log] body=[" + strTrans("By: " + aSARow[6] + "<br />On: " + aSARow[7], "'", "&#039;") + "]'";

        if (iLoop == 0)
            sHTML += "<tr " + sToolTip + " id='exHdrSamplingTnA_SubActLastLog_" + sActID + "' name='exHdrSamplingTnA_SubActLastLog_" + sActID + "' style='display:block'>";
        else sHTML += "<tr " + sToolTip + " id='exRowSamplingTnA_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' name='exRowSamplingTnA_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

        sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2 " + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "'>";
        if (iLoop == 0 && aSALog.length > 1) {
            sHTML += "<img style='cursor: hand' onclick=ShowTreeByID('RowSamplingTnA_SubActLastLog_" + sActID + "') "
                + " alt='' src='" + jRootPath + "/sysImages/plus.gif' name='exImgRowSamplingTnA_SubActLastLog_" + sActID + "' id='exImgRowSamplingTnA_SubActLastLog_" + sActID + "' />";
        }
        else sHTML += "&nbsp;";
        sHTML += "&nbsp;</td>";
        sHTML += "<td nowrap " + sToolTip + " width='99%' colspan='3' align='left' valign='top' "
                + " id='exTdSamplingTnA_SubActLastLog_" + sActID + "_" + iLoop + "' name='exTdSamplingTnA_SubActLastLog_" + sActID + "_" + iLoop + "' "
                + " class='questext2 " + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "' "
                + " style='" + ((iLoop == 0 && iSADelLastAction > 0) ? "text-Decoration:line-through;" : "") + "'>";
        if (iLoop == 0 && aSALog.length > 1)
            sHTML += "<a class='questext2' href=javascript:ShowTreeByID('RowSamplingTnA_SubActLastLog_" + sActID + "') >";

        sHTML += aSARow[1] + (IsBlank(aSARow[8]) ? "" : " (" + aSARow[8] + ")") + "</a>";
        if (!IsBlank(aSARow[4])) sHTML += " on " + aSARow[4];
        sHTML += "</td>";
        if (SamplingTnA_CanActual > 0 && iCanUnDoLastSubAct > 0) {
            sHTML += "<td nowrap width='1%' " + (!IsBlank(aSARow[5]) ? "rowspan='2'" : "") + " align='right' valign='top' "
                    + " title='header=[Undo] body=[This shall remove the last action, i.e., " + strTrans(aSARow[1], "&#039;") + "]' "
                    + " class='" + ((iLoop == 0) ? "BorderTopSilver" : "BorderTop") + "'>";
            if (iLoop == 0) sHTML += "<img style='cursor:hand' alt='' onclick='SamplingTnA_DeleteSubActivity(\"" + sActID + "\", " + iRow + ")' "
                    + " src='" + jRootPath + "/sysImages/" + (iSADelLastAction > 0 ? "redo.gif" : "undo.gif") + "' "
                    + " name='exImgTrSamplingTnA_SubActLastLog_" + sActID + "' id='exImgTrSamplingTnA_SubActLastLog_" + sActID + "' />";
            else sHTML += "";
            sHTML += "</td>";
        }
        sHTML += "</tr>";
        if (!IsBlank(aSARow[5])) {

            if (iLoop == 0)
                sHTML += "<tr " + sToolTip + " id='exHdrSamplingTnA_SubActLastLog_" + sActID + "' name='exHdrSamplingTnA_SubActLastLog_" + sActID + "' style='display:block'>";
            else sHTML += "<tr " + sToolTip + " id='exRowSamplingTnA_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' name='exRowSamplingTnA_SubActLastLog_" + sActID + "_" + (iLoop - 1) + "' style='display:none;'>";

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

    sRtnVal += "<table id='tblSamplingTnA_SubActLastLog_" + sActID + "' name='tblSamplingTnA_SubActLastLog_" + sActID + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";
    sRtnVal += sHTML + "</table>";
    sRtnVal += "<input type='hidden' name='hdRowSamplingTnA_SubActLastLog_" + sActID + "_Length' id='hdRowSamplingTnA_SubActLastLog_" + sActID + "_Length' value='" + (iLen - 1) + "' />";
    return sRtnVal;
}
// --------------------------------------------------------------------------------------

// --- Delete Sub Activity --------------------------------------------------------------
function SamplingTnA_DeleteSubActivity(sActID, iRowIdx) {
    var sActID, objLogRow0, sVal, objSALastAct;

    objSALastAct = GetObjectByID("hdSamplingTnA_SubActivityDeleteLastAction_" + iRowIdx);
    if (objSALastAct == null) return;

    objSALastAct.value = (objSALastAct.value > 0 ? 0 : 1);
    sVal = (objSALastAct.value > 0 ? "line-through" : "");
    SetAttributeByID('exTdSamplingTnA_SubActLastLog_' + sActID + '_0', '', 'textDecoration', sVal);
    sVal = jRootPath + "/sysImages/" + (objSALastAct.value > 0 ? "redo.gif" : "undo.gif") + "";
    SetParentAttributeByID('exImgTrSamplingTnA_SubActLastLog_' + sActID + '', '', 'src', sVal);
}

function SamplingTnA_SetSubActivityAction(iRow, iOpt) {
    var oRd, sSANextActDs, bShow, sVal;

    oRd = GetObjectByID('rdSamplingTnA_SubActivityNextAction_' + iRow + '_' + iOpt);
    if (oRd == null) return;
    oRd.checked = true;
    SetValueByID("hdSamplingTnA_SubActivityNextAction_" + iRow, '', oRd.value);


    sSANextActDs = GetValueByID('hdSamplingTnA_SubActivityActionDs_' + iRow + '_' + iOpt);
    if (!IsBlank(sSANextActDs)) SetValueByID("hdSamplingTnA_SubActivityNextActionDs_" + iRow, '', sSANextActDs);

    bShow = getNumeric(oRd.value.substr(1)) > 0;
    SetAttributeByID('trSamplingTnA_SubActivityRemark_' + iRow, '', 'display', (bShow ? "" : "none"));
    SetAttributeByID('spnSamplingTnA_SubActivityActualDt_' + iRow, 'html', 'display', (bShow ? "" : "none"));

    if (bShow) {
        sVal = GetSystemDateV5(0);
        SetValueByID("txtSamplingTnA_SubActivityActualDt_ " + iRow, '', sVal);
        SetValueByID("hdSamplingTnA_SubActivityActualDt_ " + iRow, '', sVal);
        SetAttributeByID('txtSamplingTnA_SubActivityActualDt_' + iRow, '', 'focus', '');
    }
}
// ============================================================================================== 

// ===================== Working on Dates =======================================================        
// ------- Check Target & Start Target Date ----------------
function SamplingTnA_CheckTargetDate(iRow, jType)      //jType = 0~Target|1~StartTarget
{
    if (SamplingTnA_CanTarget < 1) return;

    var sDt, sDt2, oDt, oDt2, sDeliveryTargetLimit, bVal = false, bAllOkay = true, sHoliday = '';
    
    // ------- Check if Target Date Changed --------------------
    if (jType > 0) {
        sDt = "SamplingTnA_StartTarget_" + iRow;
        sDt2 = "hdSamplingTnA_StartTarget2_" + iRow;
        sDeliveryTargetLimit = GetValueByID("txtSamplingTnA_Target_" + iRow);
    }
    else {
        sDt = "SamplingTnA_Target_" + iRow;
        sDt2 = "hdSamplingTnA_Target2_" + iRow;
        sDeliveryTargetLimit = SamplingTnA_TnAEndDt;
    }
    // ---------------------------------------------------------

    // ------- Check Target Date is Valid Date ------------------
    oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 1);

    oDt2 = GetObjectByID(sDt2);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;
    // ---------------------------------------------------------

    // ------  Check Target Date Against Cap -------------------
    if (!IsBlank(oDt.value) && !IsBlank(sDeliveryTargetLimit) && compareDateV5(oDt.value, sDeliveryTargetLimit, 0) > 0) {
        alert("Cannot Target" + ((jType > 0) ? " to Start Activity beyond " : " beyond End Date of ") + sDeliveryTargetLimit);
        SetValueByID("txt" + sDt, '', sDeliveryTargetLimit); SetValueByID("hd" + sDt, '', sDeliveryTargetLimit);
        bAllOkay = false;
    }
    // ---------------------------------------------------------

    // ------  Force Reason for change -------------------------
    bVal = SamplingTnA_CheckIfTargetChanged(iRow);
    SetAttributeByID('trSamplingTnA_EstimatedDtRevisionRemarks_' + iRow, '', 'display', (bVal ? "" : "none"));
    // ---------------------------------------------------------

    // ------  Check for Holiday ------------------------------
    if (AjaxObj != null) {
        sHoliday = AjaxObj.CheckIfHoliday(oDt.value, -1).value;
        sDt = "SamplingTnA_" + ((jType > 0) ? "StartTarget" : "Target") + "Holiday_" + iRow;
        SetValueByID("td" + sDt, "html", sHoliday);
        SetAttributeByID("tr" + sDt, "", "display", (IsBlank(sHoliday) ? "none" : ""));
    }
    // ---------------------------------------------------------

    // ------ Calculate Target End Date ------------------------
    if (jType > 0) {
       bAllOkay = SamplingTnA_CalculateTargetEndDate(iRow);
    }
    // ---------------------------------------------------------

    return bAllOkay;
}
// ---------------------------------------------------------

// ------- Check if Target Date Changed --------------------
function SamplingTnA_CheckIfTargetChanged(iRow) {
    if (SamplingTnA_MaintainTargetRevisionLog < 1) return false;

    var sDateVal, sDateVal2, oDate, bVal, iActivityType;
    iActivityType = getNumeric(GetValueByID('hdSamplingTnA_ActivityType_' + iRow, ''));

    // Check if Target is Revised
    sDateVal = GetValueByID('txtSamplingTnA_Target_' + iRow, '');
    sDateVal2 = GetValueByID('hdSamplingTnA_OriginalEstimatedDt_' + iRow, '');
    bVal = !IsBlank(sDateVal2) && allTrim(sDateVal) != allTrim(sDateVal2);

    // Check if Start Target is Revised 
    if (!bVal && '23'.indexOf(iActivityType) >= 0) {
        sDateVal = GetValueByID('txtSamplingTnA_StartTarget_' + iRow, '');
        sDateVal2 = GetValueByID('hdSamplingTnA_OriginalStartEstimatedDt_' + iRow, '');
        bVal = !IsBlank(sDateVal2) && allTrim(sDateVal) != allTrim(sDateVal2);
    }
    return bVal;
}
// ---------------------------------------------------------

// ------ Calculate Target End Date ------------------------
function SamplingTnA_CalculateTargetEndDate(iRow) {
    var sDt, sDtVal, sDeliveryTargetLimit, iVal;

    iVal = getNumeric(GetValueByID('hdSamplingTnA_ActivityType_' + iRow, ''));
    if ('23'.indexOf(iVal) < 0) return true;

    // --- Initialize Variables -------------------------------------------------
    sDtVal = GetValueByID("txtSamplingTnA_StartActual_" + iRow);
    if (IsBlank(sDtVal))
        sDtVal = GetValueByID("txtSamplingTnA_StartTarget_" + iRow);
    if (IsBlank(sDtVal)) return true; 

    sDeliveryTargetLimit = GetValueByID("txtSamplingTnA_Target_" + iRow);
    if (IsBlank(sDeliveryTargetLimit)) return true;
    // ---------------------------------------------------------

    // ------  Check Target Date Against Cap -------------------
    if (compareDateV5(sDtVal, sDeliveryTargetLimit, 0) <= 0) return true;
    // ---------------------------------------------------------

    // ------ Calculate Target Date ----------------------------
    iVal = getNumeric(GetValueByID("hdSamplingTnA_ActivityDays_" + iRow));
    if (iVal < 0) iVal = 0;
    sDtVal = jsDateAdd(sDtVal, iVal, 0, 0);
    // ---------------------------------------------------------

    // ------ Set Target Date ----------------------------------
    sDt = "SamplingTnA_Target_" + iRow;
    SetValueByID("txt" + sDt, '', sDtVal); SetValueByID("hd" + sDt, '', sDtVal);
    return SamplingTnA_CheckTargetDate(iRow, 0);
    // ---------------------------------------------------------
}
// ---------------------------------------------------------

// ------- Check And Set Actual & Start Actual Date --------
function SamplingTnA_CheckActualDate(iRow, jType) {
    var sDt, sDt2, oDt, oDt2, sCompareDt, sSetValue;
    
    // --- Initialize Variables --------------------------------
    if (jType > 0)
    { sDt = "SamplingTnA_StartActual_" + iRow; sDt2 = "hdSamplingTnA_StartActual2_" + iRow; }
    else
    { sDt = "SamplingTnA_Actual_" + iRow; sDt2 = "hdSamplingTnA_Actual2_" + iRow; }
    // ---------------------------------------------------------

    // ------- Check Actual Date is Valid Date ------------------
    oDt = GetObjectByID('txt' + sDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 0);
    SetValueByID("chk" + sDt, 'chk', !IsBlank(oDt.value));
    
    oDt2 = GetObjectByID(sDt2);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;
    // ---------------------------------------------------------


    // ------ Calculate Limit ----------------------------------
    if (!IsBlank(oDt.value) && (SamplingTnA_TnAMinDays > -1 || SamplingTnA_TnAMaxDays > -1)) {
        sSetValue = "";
        // Min Limit
        if (SamplingTnA_TnAMinDays > -1) {
            sCompareDt = jsDateAdd("", 0 - SamplingTnA_TnAMinDays, 0, 0);
            if (compareDateV5(oDt.value, sCompareDt, 0) < 0) { sSetValue = sCompareDt; }
        }
        // Max Limit
        if (IsBlank(sSetValue) && (SamplingTnA_TnAMaxDays > -1)) {
            sCompareDt = jsDateAdd("", SamplingTnA_TnAMaxDays, 0, 0);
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
        return SamplingTnA_CalculateTargetEndDate(iRow, 0);
    }
    // ---------------------------------------------------------
    return true;
}


function SamplingTnA_SetActualDate(iRow, jType) {
    var sDt, sVal = "";

    sDt = "SamplingTnA_" + ((jType > 0) ? "StartActual" : "Actual") + "_" + iRow;
    if (GetValueByID("chk" + sDt, 'chk')) sVal = GetSystemDateV5(0);
    SetValueByID("txt" + sDt, '', sVal);
    SetValueByID("hd" + sDt, '', sVal);
    SetAttributeByID("txt" + sDt, '', 'select', '');
}
// ---------------------------------------------------------
// ==============================================================================================

// ============= Add An Activity Row ==============================================================
function SamplingTnA_OpenActivityHelp() {
    if (SamplingTnA_CanTarget < 1) return;
    jsOpenHelp("235", 'hdSamplingTnA_AddRowDs', 'hdSamplingTnA_AddRowID', 'btnSamplingTnA_AddRow', '', -1, 1);
}

function SamplingTnA_HelpSelected() {
    var i, iColorLoop, iComponentLoop, sVal, sActID, sActDescr, strIDs, arrIDs, sExistingColorComponentID = '', sExistingColorComponentIDs = '';
    var iAddDays = 0, iSubTeamType = 0, iActType = 0, iColorWise = 0, iColorCount = 0, iComponentWise = 0, iComponentCount = 0, sSubTeamID = '', sEstimatedDt = '', sColorDescr = '', sColorID = '', sSRColorRowID = '', sComponentDescr = '', sSRComponentRowID = '';
    sActDescr = GetValueByID('hdSamplingTnA_AddRowDs');
    strIDs = GetValueByID('hdSamplingTnA_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdSamplingTnA_AddRowID', '', ''); SetValueByID('hdSamplingTnA_AddRowDs', '', '');
    arrIDs = strIDs.split("|"); sActID = arrIDs[0];

    if (arrIDs.length > 1) iAddDays = getInteger(arrIDs[1]);
    if (arrIDs.length > 3) iSubTeamType = getInteger(arrIDs[3]);
    if (arrIDs.length > 4) iActType = getInteger(arrIDs[4]);
    if (arrIDs.length > 5) iColorWise = getInteger(arrIDs[5]);
    if (arrIDs.length > 6) iComponentWise = getInteger(arrIDs[6]);

    iColorCount = 0; if (iColorWise > 0 && SamplingTnA_ColorArray != null) iColorCount = SamplingTnA_ColorArray.length;
    iComponentCount = 0; if (iComponentWise > 0 && SamplingTnA_ComponentArray != null) iComponentCount = SamplingTnA_ComponentArray.length;
    // --- Build Existing Activites ---------------------------------------------------------
    for (i = SamplingTnA_Heading_Rows; i < SamplingTnA_Records; i++) {
        if (allTrim(GetValueByID('hdSamplingTnA_ActivityID_' + i)) == allTrim(sActID)) {

            if (iColorCount + iComponentCount > 0) {
                sExistingColorComponentIDs += '|' + ((iColorCount > 0) ? allTrim(GetValueByID('hdSamplingTnA_ColorID_' + i)) : '')
                    + '|' + ((iComponentCount > 0) ? allTrim(GetValueByID('hdSamplingTnA_SRComponentRowID_' + i)) : '')
                    + '|';
            }
            else {
                SamplingTnA_SetIndex(i);
                SetValueByID('chkSamplingTnA_Include_' + i, 'chk', true);
                SetAttributeByID('txtSamplingTnA_Target_' + i, '', 'focus', '');
                return false;
            }
        }
    } //For
    // --------------------------------------------------------------------------------------

    // --- Calculate Target Date ------------------------------------------------------------
    iAddDays = (iAddDays * SamplingTnA_SamplingDays) / SamplingTnA_TnADays;
    iAddDays = Math.round(iAddDays);

    sEstimatedDt = jsDateAdd(SamplingTnA_RqstDT, iAddDays, 0, 0);
    // --------------------------------------------------------------------------------------

    // --- Identify Responsibility ----------------------------------------------------------
    if (iSubTeamType < 2 || iSubTeamType > 4) iSubTeamType = 1;
    if (SamplingTnA_SubTeamTypeArray != null && SamplingTnA_SubTeamTypeArray.length > iSubTeamType - 1) {
        sSubTeamID = SamplingTnA_SubTeamTypeArray[iSubTeamType - 1];
    }
    // --------------------------------------------------------------------------------------

    // --- Loop for Colors and/or Components ------------------------------------------------
    for (iComponentLoop = 0; iComponentLoop < ((iComponentCount > 0) ? iComponentCount : 1); iComponentLoop++) {
        for (iColorLoop = 0; iColorLoop < ((iColorCount > 0) ? iColorCount : 1); iColorLoop++) {
            if (iColorCount > 0) {
                sColorDescr = allTrim(SamplingTnA_ColorArray[iColorLoop].ColorDescr);
                sColorID = allTrim(SamplingTnA_ColorArray[iColorLoop].ColorID);
                sSRColorRowID = allTrim(SamplingTnA_ColorArray[iColorLoop].SCRowID);
            }

            if (iComponentCount > 0) {
                sComponentDescr = allTrim(SamplingTnA_ComponentArray[iComponentLoop].ComponentDescr);
                sSRComponentRowID = allTrim(SamplingTnA_ComponentArray[iComponentLoop].ComponentID);
            }

            sExistingColorComponentID = sColorID + '|' + sSRComponentRowID + '|';
            if (!IsBlank(sColorID + sSRComponentRowID) && sExistingColorComponentIDs.indexOf(sExistingColorComponentID) > 0) continue;  // Skip Duplicate
            if (iColorLoop > 0 && IsBlank(sColorID)) continue;      // Skip Subsequent Colors if Blank
            if (iComponentLoop > 0 && IsBlank(sSRComponentRowID)) continue;      // Skip Subsequent Components if Blank

            SamplingTnA_addItem('', strTrans(sActDescr, "'", "&#39;"), sActID, iActType, 0, sEstimatedDt, sEstimatedDt, '', '', 0,
                sSubTeamID, SamplingTnA_UserType, '', 1, 0, 0, 0, '', '', '', '', 0, '',
                sColorDescr, sColorID, sSRColorRowID, iColorWise, sComponentDescr, sSRComponentRowID, iComponentWise,
                '', '', '', '', '', '', '', 0, '', '', '', 0, 0, 0);
            SetValueByID('hdSamplingTnA_Target2_' + (getInteger(SamplingTnA_Records) - 1), '', '');
            SetValueByID('hdSamplingTnA_StartTarget2_' + (getInteger(SamplingTnA_Records) - 1), '', '');
        } //for Component
    } //for Color
    // --------------------------------------------------------------------------------------

    // --- Focus on New Row -----------------------------------------------------------------
    SamplingTnA_SetIndex(SamplingTnA_Records - 1);
    SetAttributeByID('txtSamplingTnA_Target_' + (getInteger(SamplingTnA_Records) - 1), '', 'select', '');
    // --------------------------------------------------------------------------------------
}
// ================================================================================================

// ===================== Validate & Save Calendar ===============================================
function SamplingTnA_SaveTnA() {
    var str = '', strVal = '', iActivityType, iActivityCount = 0, bVal = false, bIsInclude;

    for (i = SamplingTnA_Heading_Rows; i < SamplingTnA_Records; i++) {
        bIsInclude = GetValueByID('chkSamplingTnA_Include_' + i, 'chk');
        iActivityType = getNumeric(GetValueByID('hdSamplingTnA_ActivityType_' + i, ''));

        bVal = false;
        if (bIsInclude) {
            iActivityCount++;
            if (!SamplingTnA_CheckTargetDate(i, 0)) { SamplingTnA_SetIndex(i); return false; }
            if ('23'.indexOf(iActivityType) >= 0) {
                if (!SamplingTnA_CheckTargetDate(i, 1)) { SamplingTnA_SetIndex(i); return false; }
            }
            bVal = SamplingTnA_CheckIfTargetChanged(i);
            if (bVal && !GetValueByID('chkSamplingTnA_EstimatedDtRevisionReason_' + i, 'chk') && IsBlank(GetValueByID('txtSamplingTnA_EstimatedDtRevisionRemarks_' + i, '')))       // Target Revised
            {
                alert('Activity Target has been revised.\n\nPlease specify the reason for the change.');
                SetAttributeByID('txtSamplingTnA_EstimatedDtRevisionRemarks_' + i, '', 'focus', '');
                SamplingTnA_SetIndex(i); return false;
            }
        }       // Chk Include

        str += (IsBlank(str) ? "" : "|~!");

        //TnaID & Include (2)
        str += GetValueByID('hdSamplingTnA_RowID_' + i, '');
        str += '|' + ((bIsInclude) ? 1 : 0);

        // Activity(3)
        str += '|' + GetValueByID('hdSamplingTnA_ActivityDescr_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_ActivityID_' + i, '');
        str += '|' + iActivityType;

        // Dates(4)
        str += '|' + GetValueByID('txtSamplingTnA_Target_' + i, '');
        str += '|' + GetValueByID('txtSamplingTnA_StartTarget_' + i, '');
        str += '|' + GetValueByID('txtSamplingTnA_Actual_' + i, '');
        str += '|' + GetValueByID('txtSamplingTnA_StartActual_' + i, '');

        // Responsibility(2)
        str += '|' + GetValueByID('cboSamplingTnA_Responsibility_' + i, '')
        str += '|' + GetValueByID('cboSamplingTnA_JointResponsibility_' + i, '');

        //Remarks & Holiday(3)
        str += '|' + GetValueByID('txtSamplingTnA_ActivityRemarks_' + i, '');
        str += '|' + GetValueByID('tdSamplingTnA_TargetHoliday_' + i, 'html');
        str += '|' + GetValueByID('tdSamplingTnA_StartTargetHoliday_' + i, 'html');

        //Revision(2)
        str += '|' + GetValueByID('chkSamplingTnA_EstimatedDtRevisionReason_' + i, 'nchk');
        str += '|' + GetValueByID('txtSamplingTnA_EstimatedDtRevisionRemarks_' + i, '');

        // Color(4)
        str += '|' + GetValueByID('hdSamplingTnA_ColorDescr_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_ColorID_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SRColorRowID_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_IsColor_' + i, '');

        // Component(3)
        str += '|' + GetValueByID('hdSamplingTnA_ComponentDescr_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SRComponentRowID_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_IsComponent_' + i, '');

        // Sub Activity(7)
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityID_' + i, '');
        str += '|' + GetValueByID('txtSamplingTnA_SubActivityEstimatedDt_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityActualDt_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityNextAction_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityNextActionRemarks_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityNextActionDs_' + i, '');
        str += '|' + GetValueByID('hdSamplingTnA_SubActivityDeleteLastAction_' + i, '');

        // Re-Submit
        str += '|' + GetValueByID('chkSamplingTnA_Resubmit_' + i, 'nchk');
    }

    if (iActivityCount < 1) {
        if (!confirm("This shall delete all Activities and shall re-generate TnA.\n\nPlease confirm?"))
            return false;
    }

    SetValueByID('hdSamplingTnA_Save', '', str);
    return true;
}
// ============================================================================================== /
