// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntryWorkManShipDefectPoints = null;
var InspectionReportEntryWorkManShipDefectPoints_Cols = 0;
var InspectionReportEntryWorkManShipDefectPoints_Heading_Rows = 0;
var InspectionReportEntryWorkManShipDefectPoints_Records = 0;

var InspectionReportEntryWorkManShipDefectPoints_ListIndex = -1;
var InspectionReportEntryWorkManShipDefectPoints_Mode = 0;
var InspectionReportEntryWorkManShipDefectPoints_QRPOItemHdrID = '';
var InspectionReportEntryWorkManShipDefectPoints_DefectListType = 0;
var InspectionReportEntryWorkManShipDefectPoints_CheckList = 0;
var InspectionReportEntryWorkManShipDefectPoints_LinkDigital = 0;
var InspectionReportEntryWorkManShipDefectPoints_LinkDigitalMode = 0;
var InspectionReportEntryWorkManShipDefectPoints_ActivityID = '';
var InspectionReportEntryWorkManShipDefectPoints_ProdCatgID = '';
var InspectionReportEntryWorkManShipDefectPoints_ProdSubCatgID = '';
var InspectionReportEntryWorkManShipDefectPoints_ProductID = '';
var InspectionReportEntryWorkManShipDefectPoints_POItemID = '';
var InspectionReportEntryWorkManShipDefectPoints_PrintCode = 1;
var InspectionReportEntryWorkManShipDefectPoints_PrintViaHtml = 0;

function InspectionReportEntryWorkManShipDefectPoints_setVars(iMode, sQRPOItemHdrID, iDefectListType, iCheckList, iLinkDigital, sActivityID, sProdCatgID, sProdSubCatgID, sProductID, sPOItemID, iScreenType, iContactType, iPrintCode, iPrintViaHtml, iDigitalLinkMode) {

    var sVal;
    InspectionReportEntryWorkManShipDefectPoints_Mode = iMode;
    InspectionReportEntryWorkManShipDefectPoints_QRPOItemHdrID = sQRPOItemHdrID;
    InspectionReportEntryWorkManShipDefectPoints_DefectListType = iDefectListType;
    InspectionReportEntryWorkManShipDefectPoints_CheckList = iCheckList;
    InspectionReportEntryWorkManShipDefectPoints_LinkDigital = iLinkDigital;
    InspectionReportEntryWorkManShipDefectPoints_ActivityID = sActivityID;
    InspectionReportEntryWorkManShipDefectPoints_ProdCatgID = sProdCatgID;
    InspectionReportEntryWorkManShipDefectPoints_ProdSubCatgID = sProdSubCatgID;
    InspectionReportEntryWorkManShipDefectPoints_ProductID = sProductID;
    InspectionReportEntryWorkManShipDefectPoints_POItemID = sPOItemID;
    InspectionReportEntryWorkManShipDefectPoints_PrintCode = iPrintCode;
    InspectionReportEntryWorkManShipDefectPoints_PrintViaHtml = iPrintViaHtml;
    InspectionReportEntryWorkManShipDefectPoints_LinkDigitalMode = iDigitalLinkMode;

    tblInspectionReportEntryWorkManShipDefectPoints = GetObjectByID('InspectionReportEntryWorkManShipDefectPoints_Table');
    
    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;";
    if(InspectionReportEntryWorkManShipDefectPoints_PrintCode > 0) {
      sVal += "|&nbsp;<span class='questext2'>" + sCap_51_275 + "</span>&nbsp;";
    }
    // Defect Description, Add New, Select
    if (InspectionReportEntryWorkManShipDefectPoints_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>" + sCap_00_53 + "</span>&nbsp;|&nbsp;|&nbsp;"; }
    else {
        sVal += "|&nbsp;<a class='questions' href=javascript:CallForm('DEFMAST') >" + sCap_00_53 + "</span>&nbsp;";
        if (getNumeric(InspectionReportEntryWorkManShipDefectPoints_DefectListType) < 3) {
            sHelpAnchor = "javascript:InspectionReportEntryWorkManShipDefectPoints_AddNewRow()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_01 + "</a>&nbsp;"
                    + "<img id='img_InspectionReportEntryWorkManShipDefectPoints_AddHelpIcon' name='img_InspectionReportEntryWorkManShipDefectPoints_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/add.gif' alt='" + sCap_51_276 + "' onclick=" + sHelpAnchor + " />";
        }
        else { sVal += "|&nbsp;"; }

        if (getNumeric(InspectionReportEntryWorkManShipDefectPoints_DefectListType) < 2) {
            sHelpAnchor = "javascript:InspectionReportEntryWorkManShipDefectPoints_OpenHelp()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_33 + "</a>&nbsp;"
                + "<img id='img_InspectionReportEntryWorkManShipDefectPoints_SelectHelpIcon' name='img_InspectionReportEntryWorkManShipDefectPoints_SelectHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/help.gif' alt='" + sCap_51_277 + "' onclick=" + sHelpAnchor + " />";
        }
        else { sVal += "|&nbsp;"; }
    }

    // Group   .replace(/ /g,"");
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_278.replace(/ /g, "\n\n"); +"</span>&nbsp;";

    // Defect Count
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_133 + "</span>&nbsp;";
       // + "<br /><input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount0' id='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount0' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_134 + "</span>&nbsp;";
       // + "</span>&nbsp;<br /><input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount1' id='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount1' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_135 + "</span>&nbsp;";
      //  + "</span>&nbsp;<br /><input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount2' id='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount2' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_137 + "</span>&nbsp;";
       // + "</span>&nbsp;<br /><input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCountT' id='txtInspectionReportEntryWorkManShipDefectPoints_TDefectCountT' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    if (InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0) {
        sVal += "|&nbsp;<span class='questext2'>" + sCap_51_261 + "</span>&nbsp;";
    }
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_11 + "</span>&nbsp;";
    if (InspectionReportEntryWorkManShipDefectPoints_Mode > 0) sVal += "|&nbsp;<span class='questext2'>" + sCap_00_19 + "</span>&nbsp;";

    InspectionReportEntryWorkManShipDefectPoints_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntryWorkManShipDefectPoints_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntryWorkManShipDefectPoints_ListIndex) return;
    InspectionReportEntryWorkManShipDefectPoints_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntryWorkManShipDefectPoints, iNewIndex, InspectionReportEntryWorkManShipDefectPoints_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntryWorkManShipDefectPoints_putHeading(sHeading) {
    if (tblInspectionReportEntryWorkManShipDefectPoints == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblInspectionReportEntryWorkManShipDefectPoints.rows[0];
	if (objRow == undefined) {
	    objRow = tblInspectionReportEntryWorkManShipDefectPoints.insertRow(InspectionReportEntryWorkManShipDefectPoints_Records);
	    InspectionReportEntryWorkManShipDefectPoints_Records++;
	}
	InspectionReportEntryWorkManShipDefectPoints_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	InspectionReportEntryWorkManShipDefectPoints_Cols = aCells.length;

	for (i = 0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(i);
	    objCell.innerHTML = aCells[i];
		if (InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0 && i == aCells.length - ((InspectionReportEntryWorkManShipDefectPoints_Mode > 0) ? 3 : 2)) objCell.colSpan = "2";
		if (i == (3 - ((InspectionReportEntryWorkManShipDefectPoints_PrintCode > 0) ? 0 : 1))) objCell.noWrap = "nowrap";
		iWidth = (((i == (2 - ((InspectionReportEntryWorkManShipDefectPoints_PrintCode > 0) ? 0 : 1))) || i == aCells.length - 2) ? "40%" : ((i == 3) ? "10%" : "2%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 2 || (i == (3 - ((InspectionReportEntryWorkManShipDefectPoints_PrintCode > 0) ? 0 : 2)))) ? 0 : 1), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntryWorkManShipDefectPoints_addItem(sRowID, sDefectID, sDefectCode, sDefectName, sDefectMessage, sDCLTypeID, sDCLTypeDs, sDefectComments, sSampleRqstCriticalRowID, sPOItemHdrCriticalRowID, sRemoveFlag, sDefectCount, sIsDefect, sTotalDefects, sDigitalIDs, sDigitalDs) {

    if (tblInspectionReportEntryWorkManShipDefectPoints == null) return;

    var i, j, iCol, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;
    var aDefectCount, aIsDefect;
    
    aDefectCount = sDefectCount.split("|");
    aIsDefect = sIsDefect.split("|");

    iRow = InspectionReportEntryWorkManShipDefectPoints_Records;
    objRow = tblInspectionReportEntryWorkManShipDefectPoints.insertRow(iRow);
    InspectionReportEntryWorkManShipDefectPoints_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New_' + iRow;
    if (IsBlank(sDefectID) && !IsBlank(sSampleRqstCriticalRowID)) sDefectID = "#" + sSampleRqstCriticalRowID;
    else if (IsBlank(sDefectID) && !IsBlank(sPOItemHdrCriticalRowID)) sDefectID = "~" + sPOItemHdrCriticalRowID;

    if (IsBlank(sDefectID)) sDefectID = "null";
    if (IsBlank(sDefectMessage) && IsBlank(sDefectName))
        sDefectMessage = sCap_51_315;

    for (i = 0, iCol = 0; i < 12; i++) {
        if (i == 1 && InspectionReportEntryWorkManShipDefectPoints_PrintCode < 1) continue;
        if ((i == 8 || i == 9) && InspectionReportEntryWorkManShipDefectPoints_LinkDigital < 1) continue;
        if (i == 11 && InspectionReportEntryWorkManShipDefectPoints_Mode < 1) continue;
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntryWorkManShipDefectPoints_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DefectID_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DefectID_" + iRow + "' value='" + sDefectID + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DefectCode2_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DefectCode2_" + iRow + "' value='" + sDefectCode + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DefectName2_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DefectName2_" + iRow + "' value='" + sDefectName + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_" + iRow + "' value='" + sDefectMessage + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_" + iRow + "' value='" + sDigitalIDs + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_RowID_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1: 			// Defect Code
                sVal = ((IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "New" : "");
                sHTML = "<input type=text name='txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_" + iRow + "' id='txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_" + iRow + "' "
                    + " " + ((InspectionReportEntryWorkManShipDefectPoints_Mode > 0 && IsBlank(sVal) && (sDefectID.indexOf("#") < 0)) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectCode, "'", "&#39;") + "' onblur='InspectionReportEntryWorkManShipDefectPoints_DefectCodeChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:70px;display:" + (IsBlank(sVal) ? "" : "none") + ";' />";

                sHTML += "<span name='divInspectionReportEntryWorkManShipDefectPoints_DefectCodeMessage_" + iRow + "' id='divInspectionReportEntryWorkManShipDefectPoints_DefectCodeMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='display:" + (!IsBlank(sVal) ? "" : "none") + ";'>" + (InspectionReportEntryWorkManShipDefectPoints_PrintViaHtml > 0 ? "" : sVal) + "</span>";
                break;

            case 2:             // Defect Name
                objCell.colSpan = "3";
                // sHTML = "<span name='divInspectionReportEntryWorkManShipDefectPoints_DefectName_" + iRow + "' id='divInspectionReportEntryWorkManShipDefectPoints_DefectName_" + iRow + "' "
                //            + " class='questext2'>" + sDefectName + "</span>&nbsp;"
                sHTML = "<input type=text name='txtInspectionReportEntryWorkManShipDefectPoints_DefectName_" + iRow + "' id='txtInspectionReportEntryWorkManShipDefectPoints_DefectName_" + iRow + "' "
                    + " " + (InspectionReportEntryWorkManShipDefectPoints_Mode > 0 && IsBlank(sDefectCode) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectName, "'", "&#39;") + "' onblur='InspectionReportEntryWorkManShipDefectPoints_DefectNameChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%;' />";
                sHTML += "<span name='divInspectionReportEntryWorkManShipDefectPoints_DefectMessage_" + iRow + "' id='divInspectionReportEntryWorkManShipDefectPoints_DefectMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='visibility:" + (!IsBlank(sDefectMessage) ? "" : "hidden") + "'>" + sDefectMessage + "</span>";
                break;

            case 3:             // Defect Group
                sHTML = "";
                sHTML += "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_" + iRow + "' value='" + sDCLTypeID + "' />"
                    + "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs_" + iRow + "' value='" + sDCLTypeDs + "' />";

                sHTML += "<span name='divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs1_" + iRow + "' id='divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs1_" + iRow + "' class='questext2' "
                    + " style='display:" + ((InspectionReportEntryWorkManShipDefectPoints_Mode < 1 || !IsBlank(sDefectCode) || IsBlank(sDefectName)) ? "" : "none") + "'>" + sDCLTypeDs + "&nbsp;</span>";
                // Combo
                sHTML += "<span name='divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs2_" + iRow + "' id='divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs2_" + iRow + "' "
                    + " style='display:" + ((InspectionReportEntryWorkManShipDefectPoints_Mode > 0 && IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "" : "none") + "'>";
                sVal = "onchange=javascript:SetComboBoxByID('cboInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_" + iRow + "','hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_" + iRow + "','hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs_" + iRow + "')";
                sHTML += BuildComboString("cboInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_" + iRow + "", InspectionReportEntryWorkManShipDefectPoints_DCLTypeArray, sDCLTypeID, InspectionReportEntryWorkManShipDefectPoints_Mode, "100px", true, sVal, "", "", "");
                sHTML += "</span>";
                break;

            case 4:             // Critical
            case 5:             // Major
            case 6:             // Minor
                j = i - 4;
                sHTML = "";
                sHTML += "<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect" + j + "_" + iRow + "' name='hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect" + j + "_" + iRow + "' value='" + ((aIsDefect != null && aIsDefect.length > j) ? aIsDefect[j] : "") + "' />";

                sHTML += "<span id='spnInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' name='spnInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' "
                    + " style='visibility:" + ((getInteger(aIsDefect[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? "" : "hidden") + "'>";
                sHTML += "<input type='checkbox' id='chkInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' name='chkInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='1' " + ((InspectionReportEntryWorkManShipDefectPoints_Mode > 0) ? " onclick='InspectionReportEntryWorkManShipDefectPoints_DefectCountChecked(" + (iRow) + ", " + j + ")' " : " disabled ") + " "
			        + " " + ((getInteger(aIsDefect[j]) > 0 && getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? " checked " : "") + " />";
                sHTML += "<input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' id='txtInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='" + ((getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(aDefectCount[j]) : "") + "' "
			        + " " + ((InspectionReportEntryWorkManShipDefectPoints_Mode > 0) ? " onblur='InspectionReportEntryWorkManShipDefectPoints_CalcDefectCount(" + (iRow) + ", " + j + ")' " : " readOnly ") + " "
			        + " class='InputNoBorder questext2' "
			        + " style='width:30px; background-color: transparent; border-bottom: solid 1px silver; Text-align:center; visibility:" + ((getInteger(aDefectCount[j]) > 0) ? "" : "hidden") + "' />";
                sHTML += "<input type='hidden' name='hdInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' id='hdInspectionReportEntryWorkManShipDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='" + ((getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(aDefectCount[j]) : "") + "' />";
                sHTML += "</span>";
                break;

            case 7:             // Total
                sHTML = "<input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_DefectT_" + iRow + "' id='txtInspectionReportEntryWorkManShipDefectPoints_DefectT_" + iRow + "' "
			        + " value='" + ((getInteger(sTotalDefects) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(sTotalDefects) : "-") + "' "
			        + " readOnly class='InputNoBorder questext2 Bold' style='width:50px; background-color: transparent; Text-align:center' />";
                break;

            case 8:             // Digital
                sHTML = "&nbsp;"
                if (InspectionReportEntryWorkManShipDefectPoints_LinkDigitalMode == 0) {
                    sHTML = "<span nowrap name='spnInspectionReportEntryWorkManShipDefectPoints_DigitalDs_" + iRow + "' id='spnInspectionReportEntryWorkManShipDefectPoints_DigitalDs_" + iRow + "' "
                    + " class='questext2' style='visibility:" + ((InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0) ? "visible" : "hidden") + "'>" + sDigitalDs + "</span>";
                }
                break;

            case 9:             // Add Digital
                sHTML = "&nbsp;";

                if (InspectionReportEntryWorkManShipDefectPoints_LinkDigitalMode == 1) {
                    if (!IsBlank(sRowID) && sRowID.length == 10) {
                        var DigitalsCount = sDigitalIDs.split(',');
                        if (DigitalsCount.length > 0 && !IsBlank(DigitalsCount[0]))
                            sHTML += "<a title='Show Images' class='AncHomePage' href=javascript:OpenImageBox('WorkManShip','" + sRowID + "')>" + DigitalsCount.length + "</a>&nbsp;";
                    }
                }
                if (InspectionReportEntryWorkManShipDefectPoints_Mode > 0) {
                    if (InspectionReportEntryWorkManShipDefectPoints_LinkDigitalMode == 0) {
                        sHTML += "<img name='imgInspectionReportEntryWorkManShipDefectPoints_Digital_" + iRow + "' id='imgInspectionReportEntryWorkManShipDefectPoints_Digital_" + iRow + "' "
                        + " src='" + jRootPath + "/sysImages/wlink.gif' onclick='javascript:InspectionReportEntryWorkManShipDefectPoints_OpenDigitalHelp(" + iRow + ");' "
                        + " style='cursor: pointer; visibility:" + ((InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0) ? "visible" : "hidden") + "' />";
                    }
                    else {
                        sHTML += "<input type=button class='InputButtonBorder XXSmall' name='btnInspectionReportEntry_WorkManShip_Digitals_" + iRow + "' id='btnInspectionReportEntry_WorkManShip_Digitals_" + iRow + "' "
                            + " value='Upload' onclick=javascript:Upload_DigitalImages('WorkManShip','" + sRowID + "','" + sDefectName + "') />";
                    }
                }
                break;
                
            case 10:             // Comments
                sHTML = "<input type='text' name='txtInspectionReportEntryWorkManShipDefectPoints_DefectComments_" + iRow + "' id='txtInspectionReportEntryWorkManShipDefectPoints_DefectComments_" + iRow + "' "
                    + " " + (InspectionReportEntryWorkManShipDefectPoints_Mode > 0 ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectComments, "'", "&#39;") + "'"
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%; visibility:" + ((getNumeric(sRemoveFlag) < 1 && !IsBlank(sDefectID) && allTrim(sDefectMessage) != "null") ? "visible" : "hidden") + "' />";
                break;


            case 11: 			// Remove
                sHTML = "<input type='checkbox' id='chkInspectionReportEntryWorkManShipDefectPoints_Remove_" + iRow + "'  name='chkInspectionReportEntryWorkManShipDefectPoints_Remove_" + iRow + "' "
                    + " " + ((InspectionReportEntryWorkManShipDefectPoints_Mode == 0) ? " disabled " : "") + " "
                    + " onclick='InspectionReportEntryWorkManShipDefectPoints_SetDefectRowVisibility(" + iRow + ")' "
                    + " " + (getNumeric(sRemoveFlag) > 0 ? " checked " : "") + " value='" + sRowID + "' />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.noWrap = "nowrap";
        objCell.innerHTML = sHTML;
        iWidth = ((i == 2 || i == 10) ? "40%" : ((i == 3) ? "10%" : "2%"));
        sAlign = ((i == 0) ? "right" : ((i == 1 || i == 2 || i == 3 || i == 8 || i == 10) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i==8) ? 0 : 1), 1, 0);

    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntryWorkManShipDefectPoints_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    InspectionReportEntryWorkManShipDefectPoints_SetIndex(iRow);
}

function InspectionReportEntryWorkManShipDefectPoints_Footer(sFooterName, sFieldName, sDefectCount, iRowID, iMode) {
    if (tblInspectionReportEntryWorkManShipDefectPoints == null) return;
    var i, j, iRow, sHTML, objRow, objCell, aDefectCount, iVal;

    aDefectCount = sDefectCount.split("|");
    iRow = getNumeric(InspectionReportEntryWorkManShipDefectPoints_Records) + iRowID;
    objRow = tblInspectionReportEntryWorkManShipDefectPoints.insertRow(iRow);
    //InspectionReportEntryWorkManShipDefectPoints_Records++;

    //objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_FOOTER_COLOR;
    objRow.style.color = TABLE_FOOTER_FORECOLOR;

    for (i = 0; i < 6; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		 // Name
                objCell.colSpan = ((InspectionReportEntryWorkManShipDefectPoints_PrintCode < 1) ? "5": "6");
                sHTML = "<span name='div" + sFieldName + "' id='div" + sFieldName + "' class='questext2 bold'>&nbsp;" + sFooterName + "&nbsp;</span>";
                break;

            case 1:           // Critical
            case 2:           // Major
            case 3:           // Minor
                j = i - 1;
                sHTML = "<input type='text' name='txt" + sFieldName + j + "' id='txt" + sFieldName + j + "' "
                    + " " + ((iMode > 0) ? " onblur='InspectionReportEntryWorkManShipDefectPoints_CalcPeicesCountAll()'" : " readOnly ") + " "
                    + " value='" + ((aDefectCount.length > j && getInteger(aDefectCount[j]) > 0) ? getInteger(aDefectCount[j]) : ((iMode > 0) ? "0" : "-")) + "' "
                    + " class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
                break;

            case 4:          // Total
                sHTML = "&nbsp;";
                if (sFieldName.indexOf('Permissible') < 1) {
                    iVal = getInteger(aDefectCount[0]);
                    if (aDefectCount.length > 1) iVal += getInteger(aDefectCount[1]);
                    if (aDefectCount.length > 2) iVal += getInteger(aDefectCount[2]);
                    sHTML = "<input type='text' name='txt" + sFieldName + "T' id='txt" + sFieldName + "T' readonly "
                    + " value='" + ((iVal > 0) ? iVal : "-") + "' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
                }
                break;

            case 5:          // Space for Comments & Remove
                objCell.colSpan = 2 + ((InspectionReportEntryWorkManShipDefectPoints_LinkDigital > 0) ? 2 : 0);
                sHTML = "&nbsp;";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        jsTableSetCellFormat(objCell, "lighter", "xx-small", ((i < 1) ? "left" : "center"), "middle", ((i < 1) ? "60%" : "1%"));
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);
    }   // for
}

// ================================================================================================

// ============= Save =============================================================================
function InspectionReportEntryWorkManShipDefectPoints_Save() {
    var i, str = '', sVal, sMsg = '', iDefectCount, strFldSep = "!~|", sKey = '', sAllKeys = 'blank', sValue2 = '';

    for (i = InspectionReportEntryWorkManShipDefectPoints_Heading_Rows; i < InspectionReportEntryWorkManShipDefectPoints_Records; i++) {
        
        // Validate Duplicacy
        if (!GetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Remove_' + i, 'chk')) {
            
            // If Defect Code or Description is missing or Defect Point is not applicable
            sVal = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + i);
            if (!IsBlank(sVal)) {
                sMsg = sCap_51_283_base;
                sValue2 = sCap_51_283_second;
            }

            // Check Duplicacy
            if (IsBlank(sMsg)) {
                sVal = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + i);
                sKey = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + i);
                if (sKey == '' || sKey == 'null') sKey = allTrim(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i));
                sKey = '|' + sKey.toLowerCase() + '|';
                if (sAllKeys.indexOf(sKey) >= 0) {
                    sMsg = GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i) + " " + sCap_51_281_base;
                    sValue2 = GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i) + " " + sCap_51_281_second;
                }
                sAllKeys += sKey;
            }
            // If Not a Check-List and No Data is entered
            if(IsBlank(sMsg) && getNumeric(InspectionReportEntryWorkManShipDefectPoints_CheckList) < 1) {
                if(IsBlank(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectComments_' + i)) && getNumeric(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect0_' + i)) + getNumeric(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect1_' + i)) + getNumeric(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect2_' + i)) < 1) {
                    sMsg = GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i) + " " + sCap_51_298_base;
                    sValue2 = GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i) + " " + sCap_51_298_second;
                }
            }
            if(!IsBlank(sMsg)) {
                InspectionReportEntryWorkManShipDefectPoints_SetIndex(i);
                sMsg = sMsg + '\n\n' + sCap_51_279_base + '\n\n' + sCap_51_280_base;
                sValue2 = sValue2 + '\n\n' + sCap_51_279_second + '\n\n' + sCap_51_280_second;
                alert(sMsg + (sMsg != sValue2 ? sValue2 : ''));
                return false;
            }
        } // End Validation

        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_RowID_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect0_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect1_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect2_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect0_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect1_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect2_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectT_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_' + i)
		    + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs_' + i)
		    + strFldSep + GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectComments_' + i)
            + strFldSep + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_' + i)
		    + strFldSep + GetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Remove_' + i, 'nchk');
    }
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Add Defect =======================================================================
function InspectionReportEntryWorkManShipDefectPoints_AddNewRow() {
    InspectionReportEntryWorkManShipDefectPoints_addItem('', '', '', '', '', '', '', '', '', '', 0, '', '', 0, '', '');

    // --- Focus on New Row ----------------
    InspectionReportEntryWorkManShipDefectPoints_SetIndex(InspectionReportEntryWorkManShipDefectPoints_Records);
    var oTxt = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + (getInteger(InspectionReportEntryWorkManShipDefectPoints_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

function InspectionReportEntryWorkManShipDefectPoints_OpenHelp() {
    var iPos, sSearchOn = '';

    iPos = getInteger(InspectionReportEntryWorkManShipDefectPoints_ActivityID.substring(5, 10));
    sSearchOn += "  (1 > CONVERT(BIGINT,Substring(DefectMaster.InspectionStage,1,12))  OR CONVERT(BIGINT,Substring(DefectMaster.InspectionStage," + iPos + ",1)) > 0) "

    sSearchOn += " And DefectMaster.pRowID in "
        + " (Select DAM.DefectID From DefectApplicableMatrix DAM "
        + "         Where DAM.DefectID = DefectMaster.pRowID And DAM.recEnable = 1 "
        + "             And DAM.CategoryID = '" + InspectionReportEntryWorkManShipDefectPoints_ProdCatgID + "'  "
        + "	            And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" + InspectionReportEntryWorkManShipDefectPoints_ProdSubCatgID + "')  "
        + "	            And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" + InspectionReportEntryWorkManShipDefectPoints_ProductID + "')  "
        + " ) ";
    jsOpenHelp("66", "hdInspectionReportEntryWorkManShipDefectPoints_AddRowDs", "hdInspectionReportEntryWorkManShipDefectPoints_AddRowID", "btnInspectionReportEntryWorkManShipDefectPoints_AddRow", sSearchOn, -1, 6);
}

function InspectionReportEntryWorkManShipDefectPoints_HelpSelected() {
    var i, oTxt, aVal, sVal, jIdx, sDefectID, sDefectName;

    sDefectName = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_AddRowDs');
    sDefectID = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_AddRowID');
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_AddRowID', '', ''); SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_AddRowDs', '', '');
    if (IsBlank(sDefectID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionReportEntryWorkManShipDefectPoints_Heading_Rows; i < InspectionReportEntryWorkManShipDefectPoints_Records; i++) {
        // Validate Duplicacy
        if (GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + i) == allTrim(sDefectID)) {
            InspectionReportEntryWorkManShipDefectPoints_SetIndex(i);
            SetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Remove_' + i, 'chk', false);
            return;
        }
    }

    // --- Check If No Rows Or Last Row is Used  -------------------------
    jIdx = (getInteger(InspectionReportEntryWorkManShipDefectPoints_Records) - 1);
    oTxt = GetObjectByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx);
    if (oTxt == null || !IsBlank(oTxt.value)) {
        InspectionReportEntryWorkManShipDefectPoints_addItem('', sDefectID, '', sDefectName, '', '', '', '', '', '', 0, '', '', 0, '', '');
        jIdx = (getInteger(InspectionReportEntryWorkManShipDefectPoints_Records) - 1);
    }
    else {
        SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx, '', sDefectID);
        SetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Remove_' + jIdx, 'chk', false);
    }
    // --- Fill Defect Details -------------------------------------------
    sRef = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx);

    if (AjaxObj == null) return;
    sVal = AjaxObj.GetDefectMasterDetails(sRef, InspectionReportEntryWorkManShipDefectPoints_POItemID, InspectionReportEntryWorkManShipDefectPoints_ActivityID, 
        InspectionReportEntryWorkManShipDefectPoints_ProdCatgID, InspectionReportEntryWorkManShipDefectPoints_ProdSubCatgID, InspectionReportEntryWorkManShipDefectPoints_ProductID, 0).value;

    InspectionReportEntryWorkManShipDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionReportEntryWorkManShipDefectPoints_SetDefectRowVisibility(jIdx);

    // --- Focus on New Row -----------------------------------------------
    InspectionReportEntryWorkManShipDefectPoints_SetIndex(InspectionReportEntryWorkManShipDefectPoints_Records);
    //    oTxt = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + (getInteger(InspectionReportEntryWorkManShipDefectPoints_Records) - 1));
    //    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ============= Defect Help ======================================================================
function InspectionReportEntryWorkManShipDefectPoints_OpenDigitalHelp(iRow) {
    var sUrl = jRootPath + "/QR/WorkManShipDigitalHelp.aspx?QRPOItemHdrID=" + InspectionReportEntryWorkManShipDefectPoints_QRPOItemHdrID + "&RowIndex=" + iRow + "&SelectedID=" + GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DigitalIDs_' + iRow);
    jsC1Window_Show(sUrl, 'Select Images', 1, false, true, 500, 400);
}
// ================================================================================================

// ============= Defect Details ===================================================================
function InspectionReportEntryWorkManShipDefectPoints_DefectNameChanged(jIdx) {
    var sVal, sRef, oVal;

    if (InspectionReportEntryWorkManShipDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectName2_' + jIdx))) return;

    if (!IsBlank(sRef)) sVal = "null||" + sRef + "||1|1|1|||";
    else sVal = "|||" + sCap_51_315 + "|0|0|0|||";

    InspectionReportEntryWorkManShipDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionReportEntryWorkManShipDefectPoints_SetDefectRowVisibility(jIdx);
}

function InspectionReportEntryWorkManShipDefectPoints_DefectCodeChanged(jIdx) {
    var sVal, sRef, oVal;

    if (InspectionReportEntryWorkManShipDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectCode2_' + jIdx))) return;

    if (AjaxObj == null) return;
    if (!IsBlank(sRef)) {
        sVal = AjaxObj.GetDefectMasterDetails(sRef, InspectionReportEntryWorkManShipDefectPoints_POItemID, InspectionReportEntryWorkManShipDefectPoints_ActivityID,
            InspectionReportEntryWorkManShipDefectPoints_ProdCatgID, InspectionReportEntryWorkManShipDefectPoints_ProdSubCatgID, InspectionReportEntryWorkManShipDefectPoints_ProductID, 2).value;
    }
    else
    { sVal = "|||" + sCap_51_315 + "|0|0|0|||"; }

    InspectionReportEntryWorkManShipDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionReportEntryWorkManShipDefectPoints_SetDefectRowVisibility(jIdx);
}

function InspectionReportEntryWorkManShipDefectPoints_PutDefectData2Row(jIdx, sString) {
    var sVal, aCells = sString.split("|");

    // Defect ID
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx, '', allTrim(aCells[0]));

    // Defect Code
    sVal = ((aCells.length > 1) ? allTrim(aCells[1]) : '');
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + jIdx, '', sVal);
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectCode2_' + jIdx, '', sVal);

    // Defect Name
    sVal = ((aCells.length > 2) ? allTrim(aCells[2]) : '');
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + jIdx, '', sVal);
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectName2_' + jIdx, '', sVal);
    // SetValueByID('divInspectionReportEntryWorkManShipDefectPoints_DefectName_' + jIdx, 'html', sVal);

    // Defect Message
    sVal = ((aCells.length > 3) ? allTrim(aCells[3]) : '');
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + jIdx, '', sVal);
    SetValueByID('divInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + jIdx, 'html', (IsBlank(sVal) ? '' : '<br />' + sVal));

    // Defect Applicability
    sVal = ((aCells.length > 4) ? getInteger(aCells[4]) : 0);
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect0_' + jIdx, '', sVal);

    sVal = ((aCells.length > 5) ? getInteger(aCells[5]) : 0);
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect1_' + jIdx, '', sVal);

    sVal = ((aCells.length > 6) ? getInteger(aCells[6]) : 0);
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect2_' + jIdx, '', sVal);

    // Defect Group
    sVal = ((aCells.length > 7) ? allTrim(aCells[7]) : '');
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_' + jIdx, '', sVal);
    SetValueByID('cboInspectionReportEntryWorkManShipDefectPoints_DCLTypeID_' + jIdx, 'cbo', sVal);

    sVal = ((aCells.length > 8) ? allTrim(aCells[8]) : '');
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs_' + jIdx, '', sVal);
    SetValueByID('divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs1_' + jIdx, 'html', sVal + "&nbsp;");
}

function InspectionReportEntryWorkManShipDefectPoints_SetDefectRowVisibility(jIdx) {
    var j, sVal, sMsg, iVal, oCode, oName, IsNewDP, IsRemoved, bReset, bShow;
    IsRemoved = GetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Remove_' + jIdx, 'chk');

    oCode = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectCode_' + jIdx); oName = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectName_' + jIdx);
    oName.readOnly = !IsBlank(oCode.value);

    IsNewDP = IsBlank(oCode.value) && !IsBlank(oName.value);
    oCode.readOnly = IsNewDP;
    oCode.style.display = (!IsNewDP ? '' : 'none');

    SetValueByID('divInspectionReportEntryWorkManShipDefectPoints_DefectCodeMessage_' + jIdx, 'html', (IsNewDP ? 'New' : ''));
    SetAttributeByID('divInspectionReportEntryWorkManShipDefectPoints_DefectCodeMessage_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Defect Message
    sMsg = GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + jIdx);
    SetAttributeByID('divInspectionReportEntryWorkManShipDefectPoints_DefectMessage_' + jIdx, 'html', 'visibility', (!IsBlank(sMsg) ? 'visible' : 'hidden'));

    // Defect Group
   // bShow = !IsBlank(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx)) && !IsBlank(oCode.value);
    SetAttributeByID('divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs1_' + jIdx, 'html', 'display', (!IsNewDP ? '' : 'none'));
    SetAttributeByID('divInspectionReportEntryWorkManShipDefectPoints_DCLTypeDs2_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Comments
    bShow = !IsRemoved && IsBlank(sMsg) && !IsBlank(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_DefectID_' + jIdx));
    SetAttributeByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectComments_' + jIdx, '', 'visibility', (bShow ? 'visible' : 'hidden'));

    // Defect Counts
    for (j = 0; j <= 2; j++) {
        iVal = getInteger(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_ChkDefect' + j + '_' + jIdx));
        bReset = IsRemoved || !IsBlank(sMsg) || iVal < 1;

        if (bReset) {
            SetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Defect' + j + '_' + jIdx, 'chk', false);
            SetAttributeByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + j + '_' + jIdx, '', 'visibility', 'hidden');
            SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + j + '_' + jIdx, '', '');
            InspectionReportEntryWorkManShipDefectPoints_CalcDefectCount(jIdx, j);
        }
        SetAttributeByID('spnInspectionReportEntryWorkManShipDefectPoints_Defect' + j + '_' + jIdx, 'html', 'visibility', (bReset ? 'hidden' : 'visible'));
    }
}

// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionReportEntryWorkManShipDefectPoints_DefectCountChecked(jIdx, jCol) {
    var oTxt, IsChecked;
    IsChecked = GetValueByID('chkInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx, 'chk');
    oTxt = GetObjectByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx);
    if (oTxt == null) return;

    oTxt.style.visibility = (IsChecked ? "" : "hidden");
    oTxt.value = (IsChecked ? "1" : "");
    if (IsChecked) oTxt.focus();
    InspectionReportEntryWorkManShipDefectPoints_CalcDefectCount(jIdx, jCol);    
}

function InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints() {
    var iVal, sVal, arr;

    SetComboBoxByID('cboWorkmanShip_SampleSizeID', 'hdWorkmanShip_SampleSizeID','');
    SetComboBoxByID('cboWorkmanShip_QLMajor', 'hdWorkmanShip_QLMajor','');
    SetComboBoxByID('cboWorkmanShip_QLMinor', 'hdWorkmanShip_QLMinor','');

    if (AjaxObj == null) return;
    sVal = AjaxObj.GetPermissibleDefects(GetValueByID('hdWorkmanShip_SampleSizeID', ''), GetValueByID('hdWorkmanShip_QLMajor', ''), GetValueByID('hdWorkmanShip_QLMinor', '')).value;
    if (sVal == null || IsBlank(sVal)) return;
    arr = sVal.split('|');
    iVal = getNumeric(arr[0]);
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects1', '', iVal);

    iVal = 0; if (arr.length > 1) iVal = getNumeric(arr[1]);
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects2', '', iVal);
}


function InspectionReportEntryWorkManShipDefectPoints_CalcDefectCount(jIdx, jCol) {
    var iVal = 0, iVal2=0;

    // ---------- Check If Count Value Not Changed -------------------------------
    iVal = getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx));
    iVal2 = getInteger(GetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx));
    if (iVal == iVal2) return;
    // ---------------------------------------------------------------------------

    // ---------- Check Numeric --------------------------------------------------
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx, '', ((iVal == 0) ? '' : iVal));
    SetValueByID('hdInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol + '_' + jIdx, '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Horizontal Total ---------------------------------------
    iVal = getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect0_' + jIdx));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect1_' + jIdx));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect2_' + jIdx));
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectT_' + jIdx, '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Total -----------------------------------------
    iVal = CalcArrayTotalByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol, InspectionReportEntryWorkManShipDefectPoints_Records);
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount' + jCol, '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Grand Total -----------------------------------
    iVal = getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount0'));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount1'));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount2'));
    //  iVal = CalcArrayTotalByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectT', InspectionReportEntryWorkManShipDefectPoints_Records);
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCountT', '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------
}

function InspectionReportEntryWorkManShipDefectPoints_CalcDefectCountAll() {
    var jCol, iVal = 0;

    // ---------- Compute Vertical Total -----------------------------------------
    for (jCol = 0; jCol <= 2; jCol++) {
        iVal = CalcArrayTotalByID('txtInspectionReportEntryWorkManShipDefectPoints_Defect' + jCol, InspectionReportEntryWorkManShipDefectPoints_Records);
        SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount' + jCol, '', iVal);
    }
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Grand Total -----------------------------------
    iVal = getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount0'));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount1'));
    iVal += getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCount2'));
   // iVal = CalcArrayTotalByID('txtInspectionReportEntryWorkManShipDefectPoints_DefectT', InspectionReportEntryWorkManShipDefectPoints_Records);
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_TDefectCountT', '', iVal);
    // ---------------------------------------------------------------------------
}

function InspectionReportEntryWorkManShipDefectPoints_CalcPeicesCountAll() {
    var jCol, iVal = 0, iTotal = 0;

    // ----------Check Numeric ---------------------------------------------------
    for (jCol = 0; jCol <= 2; jCol++) {
        iVal = getInteger(GetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_PieceCount' + jCol));
        SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_PieceCount' + jCol, '', iVal);
        iTotal += iVal;
    }
    // ---------------------------------------------------------------------------
    SetValueByID('txtInspectionReportEntryWorkManShipDefectPoints_PieceCountT', '', iTotal);
}
// ================================================================================================

