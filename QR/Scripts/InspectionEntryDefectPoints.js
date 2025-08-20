// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionEntryDefectPoints = null;
var InspectionEntryDefectPoints_Cols = 0;
var InspectionEntryDefectPoints_Heading_Rows = 0;
var InspectionEntryDefectPoints_Records = 0;

var InspectionEntryDefectPoints_ListIndex = -1;
var InspectionEntryDefectPoints_Mode = 0;
var InspectionEntryDefectPoints_DefectListType = 0;
var InspectionEntryDefectPoints_CheckList = 0;
var InspectionEntryDefectPoints_ActivityID = '';
var InspectionEntryDefectPoints_ProdCatgID = '';
var InspectionEntryDefectPoints_ProdSubCatgID = '';
var InspectionEntryDefectPoints_ProductID = '';
var InspectionEntryDefectPoints_POItemID = '';

function InspectionEntryDefectPoints_setVars(iMode, iDefectListType, iCheckList, sActivityID, sProdCatgID, sProdSubCatgID, sProductID, sPOItemID, iScreenType, iContactType) {
    var sVal;

    InspectionEntryDefectPoints_Mode = iMode;
    InspectionEntryDefectPoints_DefectListType = iDefectListType;
    InspectionEntryDefectPoints_CheckList = iCheckList;
    InspectionEntryDefectPoints_ActivityID = sActivityID;
    InspectionEntryDefectPoints_ProdCatgID = sProdCatgID;
    InspectionEntryDefectPoints_ProdSubCatgID = sProdSubCatgID;
    InspectionEntryDefectPoints_ProductID = sProductID;
    InspectionEntryDefectPoints_POItemID = sPOItemID;

    tblInspectionEntryDefectPoints = GetObjectByID('InspectionEntryDefectPoints_Table');
    
    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|&nbsp;<span class='questext2'>Code</span>&nbsp;";

    // Defect Description, Add New, Select
    if (InspectionEntryDefectPoints_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>Description</span>&nbsp;|&nbsp;|&nbsp;"; }
    else {
        sVal += "|&nbsp;<a class='questions' href=javascript:CallForm('DEFMAST') >Description</span>&nbsp;";
        if (getNumeric(InspectionEntryDefectPoints_DefectListType) < 3) {
            sHelpAnchor = "javascript:InspectionEntryDefectPoints_AddNewRow()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">Add</a>&nbsp;"
                    + "<img id='img_InspectionEntryDefectPoints_AddHelpIcon' name='img_InspectionEntryDefectPoints_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/add.gif' alt='Add a Defect Point...' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;";
        }
        else { sVal += "|&nbsp;"; }

        if (getNumeric(InspectionEntryDefectPoints_DefectListType) < 2) {
            sHelpAnchor = "javascript:InspectionEntryDefectPoints_OpenHelp()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">Select</a>&nbsp;"
                + "<img id='img_InspectionEntryDefectPoints_SelectHelpIcon' name='img_InspectionEntryDefectPoints_SelectHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a Defect Point...' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;";
        }
        else { sVal += "|&nbsp;"; }
    }

    // Group
    sVal += "|&nbsp;<span class='questext2'>Group</span>&nbsp;";

    // Defect Count
    sVal += "|&nbsp;<span class='questext2'>Critical</span>&nbsp;"
        + "<br /><input type='text' name='txtInspectionEntryDefectPoints_TDefectCount0' id='txtInspectionEntryDefectPoints_TDefectCount0' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>Major</span>&nbsp;"
        + "</span>&nbsp;<br /><input type='text' name='txtInspectionEntryDefectPoints_TDefectCount1' id='txtInspectionEntryDefectPoints_TDefectCount1' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>Minor</span>&nbsp;"
        + "</span>&nbsp;<br /><input type='text' name='txtInspectionEntryDefectPoints_TDefectCount2' id='txtInspectionEntryDefectPoints_TDefectCount2' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>Total</span>&nbsp;"
        + "</span>&nbsp;<br /><input type='text' name='txtInspectionEntryDefectPoints_TDefectCountT' id='txtInspectionEntryDefectPoints_TDefectCountT' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";

    sVal += "|&nbsp;<span class='questext2'>Comments</span>&nbsp;";
    if (InspectionEntryDefectPoints_Mode > 0) sVal += "|&nbsp;<span class='questext2'>Remove</span>&nbsp;";

    InspectionEntryDefectPoints_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionEntryDefectPoints_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionEntryDefectPoints_ListIndex) return;
    InspectionEntryDefectPoints_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionEntryDefectPoints, iNewIndex, InspectionEntryDefectPoints_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionEntryDefectPoints_putHeading(sHeading) {
    if (tblInspectionEntryDefectPoints == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblInspectionEntryDefectPoints.rows[0];
	if (objRow == undefined) {
	    objRow = tblInspectionEntryDefectPoints.insertRow(InspectionEntryDefectPoints_Records);
	    InspectionEntryDefectPoints_Records++;
	}
	InspectionEntryDefectPoints_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	InspectionEntryDefectPoints_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i == 3 || i == 10) ? "45%" : ((i == 2) ? "25%" : "1%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 2 || i == 3) ? 0 : 1), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionEntryDefectPoints_addItem(sRowID, sDefectID, sDefectCode, sDefectName, sDefectMessage, sDCLTypeID, sDCLTypeDs, sDefectComments, sSampleRqstCriticalRowID, sPOItemHdrCriticalRowID, sRemoveFlag, sDefectCount, sIsDefect, sTotalDefects) {

    if (tblInspectionEntryDefectPoints == null) return;

    var i, j, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;
    var aDefectCount, aIsDefect;
    // InspectionEntryDefectPoints_Cols = 2 + ((InspectionEntryDefectPoints_Mode > 0) ? 1 : 0);

    aDefectCount = sDefectCount.split("|");
    aIsDefect = sIsDefect.split("|");

    iRow = InspectionEntryDefectPoints_Records;
    objRow = tblInspectionEntryDefectPoints.insertRow(iRow);
    InspectionEntryDefectPoints_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New_' + iRow;
    if (IsBlank(sDefectID) && !IsBlank(sSampleRqstCriticalRowID)) sDefectID = "#" + sSampleRqstCriticalRowID;
    else if (IsBlank(sDefectID) && !IsBlank(sPOItemHdrCriticalRowID)) sDefectID = "~" + sPOItemHdrCriticalRowID;
    if (IsBlank(sDefectID)) sDefectID = "null";
    if (IsBlank(sDefectMessage) && IsBlank(sDefectName))
        sDefectMessage = "Please specify Defect Code or Defect Description";

    for (i = 0; i < InspectionEntryDefectPoints_Cols - 2; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionEntryDefectPoints_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_DefectID_" + iRow + "' name='hdInspectionEntryDefectPoints_DefectID_" + iRow + "' value='" + sDefectID + "' />"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_DefectCode2_" + iRow + "' name='hdInspectionEntryDefectPoints_DefectCode2_" + iRow + "' value='" + sDefectCode + "' />"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_DefectName2_" + iRow + "' name='hdInspectionEntryDefectPoints_DefectName2_" + iRow + "' value='" + sDefectName + "' />"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_DefectMessage_" + iRow + "' name='hdInspectionEntryDefectPoints_DefectMessage_" + iRow + "' value='" + sDefectMessage + "' />"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_RowID_" + iRow + "' name='hdInspectionEntryDefectPoints_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1: 			// Defect Code																																																																																							hdRowIDItem
                sVal = ((IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "New" : "");
                sHTML = "<input type=text name='txtInspectionEntryDefectPoints_DefectCode_" + iRow + "' id='txtInspectionEntryDefectPoints_DefectCode_" + iRow + "' "
                    + " " + ((InspectionEntryDefectPoints_Mode > 0 && IsBlank(sVal) && (sDefectID.indexOf("#") < 0 && sDefectID.indexOf("~") < 0)) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectCode, "'", "&#39;") + "' onblur='InspectionEntryDefectPoints_DefectCodeChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' "
                    + " style='background-color: transparent; width:70px;display:" + (IsBlank(sVal) ? "" : "none") + ";' />";
                sHTML += "<span name='divInspectionEntryDefectPoints_DefectCodeMessage_" + iRow + "' id='divInspectionEntryDefectPoints_DefectCodeMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='display:" + (!IsBlank(sVal) ? "" : "none") + ";'>" + sVal + "</span>";
                break;

            case 2:             // Defect Name
                objCell.colSpan = "3";
                // sHTML = "<span name='divInspectionEntryDefectPoints_DefectName_" + iRow + "' id='divInspectionEntryDefectPoints_DefectName_" + iRow + "' "
                //            + " class='questext2'>" + sDefectName + "</span>&nbsp;"
                sHTML = "<input type=text name='txtInspectionEntryDefectPoints_DefectName_" + iRow + "' id='txtInspectionEntryDefectPoints_DefectName_" + iRow + "' "
                    + " " + (InspectionEntryDefectPoints_Mode > 0 && IsBlank(sDefectCode) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectName, "'", "&#39;") + "' onblur='InspectionEntryDefectPoints_DefectNameChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%;' />";
                sHTML += "<span name='divInspectionEntryDefectPoints_DefectMessage_" + iRow + "' id='divInspectionEntryDefectPoints_DefectMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='visibility:" + (!IsBlank(sDefectMessage) ? "" : "hidden") + "'>" + sDefectMessage + "</span>";
                break;

            case 3:             // Defect Group
                sHTML = "";
                sHTML += "<input type='hidden' id='hdInspectionEntryDefectPoints_DCLTypeID_" + iRow + "' name='hdInspectionEntryDefectPoints_DCLTypeID_" + iRow + "' value='" + sDCLTypeID + "' />"
                    + "<input type='hidden' id='hdInspectionEntryDefectPoints_DCLTypeDs_" + iRow + "' name='hdInspectionEntryDefectPoints_DCLTypeDs_" + iRow + "' value='" + sDCLTypeDs + "' />";

                sHTML += "<span name='divInspectionEntryDefectPoints_DCLTypeDs1_" + iRow + "' id='divInspectionEntryDefectPoints_DCLTypeDs1_" + iRow + "' class='questext2' "
                    + " style='display:" + ((InspectionEntryDefectPoints_Mode < 1 || !IsBlank(sDefectCode) || IsBlank(sDefectName)) ? "" : "none") + "'>" + sDCLTypeDs + "&nbsp;</span>";
                // Combo
                sHTML += "<span name='divInspectionEntryDefectPoints_DCLTypeDs2_" + iRow + "' id='divInspectionEntryDefectPoints_DCLTypeDs2_" + iRow + "' "
                    + " style='display:" + ((InspectionEntryDefectPoints_Mode > 0 && IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "" : "none") + "'>";
                sVal = "onchange=javascript:SetComboBoxByID('cboInspectionEntryDefectPoints_DCLTypeID_" + iRow + "','hdInspectionEntryDefectPoints_DCLTypeID_" + iRow + "','hdInspectionEntryDefectPoints_DCLTypeDs_" + iRow + "')";
                sHTML += BuildComboString("cboInspectionEntryDefectPoints_DCLTypeID_" + iRow + "", InspectionEntryDefectPoints_DCLTypeArray, sDCLTypeID, InspectionEntryDefectPoints_Mode, "100px", true, sVal, "", "", "");
                sHTML += "</span>";
                break;

            case 4:             // Critical
            case 5:             // Major
            case 6:             // Minor
                j = i - 4;
                sHTML = "";
                sHTML += "<input type='hidden' id='hdInspectionEntryDefectPoints_ChkDefect" + j + "_" + iRow + "' name='hdInspectionEntryDefectPoints_ChkDefect" + j + "_" + iRow + "' value='" + ((aIsDefect != null && aIsDefect.length > j) ? aIsDefect[j] : "") + "' />";

                sHTML += "<span id='spnInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' name='spnInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' "
                    + " style='visibility:" + ((getInteger(aIsDefect[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? "" : "hidden") + "'>";
                sHTML += "<input type='checkbox' id='chkInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' name='chkInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='1' " + ((InspectionEntryDefectPoints_Mode > 0) ? " onclick='InspectionEntryDefectPoints_DefectCountChecked(" + (iRow) + ", " + j + ")' " : " disabled ") + " "
			        + " " + ((getInteger(aIsDefect[j]) > 0 && getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? " checked " : "") + " />";
                sHTML += "<input type='text' name='txtInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' id='txtInspectionEntryDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='" + ((getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(aDefectCount[j]) : "") + "' "
			        + " " + ((InspectionEntryDefectPoints_Mode > 0) ? " onblur='InspectionEntryDefectPoints_CalcDefectCount(" + (iRow) + ", " + j + ")' " : " readOnly ") + " "
			        + " class='InputNoBorder questext2' "
			        + " style='width:30px; background-color: transparent; border-bottom: solid 1px silver; Text-align:center; visibility:" + ((getInteger(aDefectCount[j]) > 0) ? "" : "hidden") + "' />";
                sHTML += "</span>";
                break;

            case 7:             // Total
                sHTML = "<input type='text' name='txtInspectionEntryDefectPoints_DefectT_" + iRow + "' id='txtInspectionEntryDefectPoints_DefectT_" + iRow + "' "
			        + " value='" + ((getInteger(sTotalDefects) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(sTotalDefects) : "0") + "' "
			        + " readOnly class='InputNoBorder questext2 Bold' style='width:50px; background-color: transparent; Text-align:center' />";
                break;

            case 8:             // Comments
                sHTML = "<input type=text name='txtInspectionEntryDefectPoints_DefectComments_" + iRow + "' id='txtInspectionEntryDefectPoints_DefectComments_" + iRow + "' "
                    + " " + (InspectionEntryDefectPoints_Mode > 0 ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectComments, "'", "&#39;") + "'"
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:180px; visibility:" + ((getNumeric(sRemoveFlag) < 1 && !IsBlank(sDefectID) && allTrim(sDefectMessage) != "null") ? "visible" : "hidden") + "' />";
                break;

            case 9: 			// Remove
                sHTML = "<input type='checkbox' id='chkInspectionEntryDefectPoints_Remove_" + iRow + "'  name='chkInspectionEntryDefectPoints_Remove_" + iRow + "' "
                    + " " + ((InspectionEntryDefectPoints_Mode == 0) ? " disabled " : "") + " "
                    + " onclick='InspectionEntryDefectPoints_SetDefectRowVisibility(" + iRow + ")' "
                    + " " + (getNumeric(sRemoveFlag) > 0 ? " checked " : "") + " value='" + sRowID + "' />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 3 || i == 10) ? "45%" : ((i == 2) ? "25%" : "1%"));
        sAlign = ((i == 0) ? "right" : ((i == 1 || i == 2 || i == 3 || i == 8) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "InspectionEntryDefectPoints_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    InspectionEntryDefectPoints_SetIndex(iRow);
}
// ================================================================================================

// ============= Save =============================================================================
function InspectionEntryDefectPoints_Save() {
    var i, str = '', sVal, sMsg = '', iDefectCount, strFldSep = "!~|", sKey = '', sAllKeys = 'blank';

    for (i = InspectionEntryDefectPoints_Heading_Rows; i < InspectionEntryDefectPoints_Records; i++) {
        
        // Validate Duplicacy
        if (!GetValueByID('chkInspectionEntryDefectPoints_Remove_' + i, 'chk')) {
            
            // If Defect Code or Description is missing or Defect Point is not applicable
            sVal = GetValueByID('hdInspectionEntryDefectPoints_DefectMessage_' + i);
            if (!IsBlank(sVal)) {
                sMsg = 'Defect Point has an error. Please review and fix.';
            }

            // Check Duplicacy
            if (IsBlank(sMsg)) {
                sVal = GetObjectByID('txtInspectionEntryDefectPoints_DefectCode_' + i);
                sKey = GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + i);
                if (sKey == '' || sKey == 'null') sKey = allTrim(GetValueByID('txtInspectionEntryDefectPoints_DefectName_' + i));
                sKey = '|' + sKey.toLowerCase() + '|';
                if (sAllKeys.indexOf(sKey) >= 0) {
                    sMsg = GetValueByID('txtInspectionEntryDefectPoints_DefectName_' + i) + ' is duplicate.';
                }
                sAllKeys += sKey;
            }
            // If Not a Check-List and No Data is entered
            if(IsBlank(sMsg) && getNumeric(InspectionEntryDefectPoints_CheckList) < 1) {
                if(IsBlank(GetValueByID('txtInspectionEntryDefectPoints_DefectComments_' + i)) && getNumeric(GetValueByID('txtInspectionEntryDefectPoints_Defect0_' + i)) + getNumeric(GetValueByID('txtInspectionEntryDefectPoints_Defect1_' + i)) + getNumeric(GetValueByID('txtInspectionEntryDefectPoints_Defect2_' + i)) < 1) {
                    sMsg = GetValueByID('txtInspectionEntryDefectPoints_DefectName_' + i) + ' has no data - neither defect count(s) nor any comments!';
                }
            }

            if(!IsBlank(sMsg)) {
                InspectionEntryDefectPoints_SetIndex(i);
                alert(sMsg + '\n\nDefect Point shall not be saved.\nYou may also mark it to remove.');
                return false;
            }
        } // End Validation

        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_RowID_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_DefectCode_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_DefectName_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_DefectMessage_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_ChkDefect0_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_ChkDefect1_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_ChkDefect2_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_Defect0_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_Defect1_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_Defect2_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_DefectT_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_DCLTypeID_' + i)
		    + strFldSep + GetValueByID('hdInspectionEntryDefectPoints_DCLTypeDs_' + i)
		    + strFldSep + GetValueByID('txtInspectionEntryDefectPoints_DefectComments_' + i)
		    + strFldSep + GetValueByID('chkInspectionEntryDefectPoints_Remove_' + i, 'nchk');
    }
    SetValueByID('hdInspectionEntryDefectPoints_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Add Defect =======================================================================
function InspectionEntryDefectPoints_AddNewRow() {
    InspectionEntryDefectPoints_addItem('', '', '', '', '', '', '', '', '', '', 0, '', '', 0);

    // --- Focus on New Row ----------------
    InspectionEntryDefectPoints_SetIndex(InspectionEntryDefectPoints_Records);
    oTxt = GetObjectByID('txtInspectionEntryDefectPoints_DefectCode_' + (getInteger(InspectionEntryDefectPoints_Records) - 1));
    if (oTxt != null) oTxt.focus();
}
function InspectionEntryDefectPoints_OpenHelp() {
    var iPos, sSearchOn = '';

    iPos = getInteger(InspectionEntryDefectPoints_ActivityID.substring(5, 10));
    sSearchOn += " (CONVERT(BIGINT,Substring(DefectMaster.InspectionStage,1,12)) < 1 OR CONVERT(BIGINT,Substring(DefectMaster.InspectionStage," + iPos + ",1)) > 0) "

    sSearchOn += " And DefectMaster.pRowID in "
        + " (Select DAM.DefectID From DefectApplicableMatrix DAM "
        + "         Where DAM.DefectID = DefectMaster.pRowID And DAM.recEnable = 1 "
        + "             And DAM.CategoryID = '" + InspectionEntryDefectPoints_ProdCatgID + "'  "
        + "	            And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" + InspectionEntryDefectPoints_ProdSubCatgID + "')  "
        + "	            And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" + InspectionEntryDefectPoints_ProductID + "')  "
        + " ) ";
    jsOpenHelp("66", "hdInspectionEntryDefectPoints_AddRowDs", "hdInspectionEntryDefectPoints_AddRowID", "btnInspectionEntryDefectPoints_AddRow", sSearchOn, -1, 6);
}

function InspectionEntryDefectPoints_HelpSelected() {
    var i, oTxt, aVal, sVal, jIdx, sDefectID, sDefectName;

    sDefectName = GetValueByID('hdInspectionEntryDefectPoints_AddRowDs');
    sDefectID = GetValueByID('hdInspectionEntryDefectPoints_AddRowID');
    SetValueByID('hdInspectionEntryDefectPoints_AddRowID', '', ''); SetValueByID('hdInspectionEntryDefectPoints_AddRowDs', '', '');
    if (IsBlank(sDefectID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = InspectionEntryDefectPoints_Heading_Rows; i < InspectionEntryDefectPoints_Records; i++) {
        // Validate Duplicacy
        if (GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + i) == allTrim(sDefectID)) {
            InspectionEntryDefectPoints_SetIndex(i);
            SetValueByID('chkInspectionEntryDefectPoints_Remove_' + i, 'chk', false);
            return;
        }
    }

    // --- Check If No Rows Or Last Row is Used  -------------------------
    jIdx = (getInteger(InspectionEntryDefectPoints_Records) - 1);
    oTxt = GetObjectByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx);
    if (oTxt == null || !IsBlank(oTxt.value)) {
        InspectionEntryDefectPoints_addItem('', sDefectID, '', sDefectName, '', '', '', '', '', '', 0, '', '', 0);
        jIdx = (getInteger(InspectionEntryDefectPoints_Records) - 1);
    }
    else {
        SetValueByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx, '', sDefectID);
        SetValueByID('chkInspectionEntryDefectPoints_Remove_' + jIdx, 'chk', false);
    }
    // --- Fill Defect Details -------------------------------------------
    sRef = GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx);

    if (AjaxObj == null) return;
    sVal = AjaxObj.GetDefectMasterDetails(sRef, InspectionEntryDefectPoints_POItemID, InspectionEntryDefectPoints_ActivityID, 
        InspectionEntryDefectPoints_ProdCatgID, InspectionEntryDefectPoints_ProdSubCatgID, InspectionEntryDefectPoints_ProductID, 0).value;

    InspectionEntryDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionEntryDefectPoints_SetDefectRowVisibility(jIdx);

    // --- Focus on New Row -----------------------------------------------
    InspectionEntryDefectPoints_SetIndex(InspectionEntryDefectPoints_Records);
    //    oTxt = GetObjectByID('txtInspectionEntryDefectPoints_DefectCode_' + (getInteger(InspectionEntryDefectPoints_Records) - 1));
    //    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ============= Defect Details ===================================================================
function InspectionEntryDefectPoints_DefectNameChanged(jIdx) {
    var sVal, sRef, oVal;

    if (InspectionEntryDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtInspectionEntryDefectPoints_DefectName_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdInspectionEntryDefectPoints_DefectName2_' + jIdx))) return;

    if (!IsBlank(sRef)) sVal = "null||" + sRef + "||1|1|1|||";
    else sVal = "|||Please specify Defect Code or Defect Description|0|0|0|||";

    InspectionEntryDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionEntryDefectPoints_SetDefectRowVisibility(jIdx);
}
function InspectionEntryDefectPoints_DefectCodeChanged(jIdx) {
    var sVal, sRef, oVal;

    if (InspectionEntryDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtInspectionEntryDefectPoints_DefectCode_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdInspectionEntryDefectPoints_DefectCode2_' + jIdx))) return;

    if (AjaxObj == null) return;
    if (!IsBlank(sRef)) {
        sVal = AjaxObj.GetDefectMasterDetails(sRef, InspectionEntryDefectPoints_POItemID, InspectionEntryDefectPoints_ActivityID,
            InspectionEntryDefectPoints_ProdCatgID, InspectionEntryDefectPoints_ProdSubCatgID, InspectionEntryDefectPoints_ProductID, 2).value;
    }
    else
    { sVal = "|||Please specify Defect Code or Defect Description|0|0|0|||"; }

    InspectionEntryDefectPoints_PutDefectData2Row(jIdx, sVal);
    InspectionEntryDefectPoints_SetDefectRowVisibility(jIdx);
}

function InspectionEntryDefectPoints_PutDefectData2Row(jIdx, sString) {
    var sVal, aCells = sString.split("|");

    // Defect ID
    SetValueByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx, '', allTrim(aCells[0]));

    // Defect Code
    sVal = ((aCells.length > 1) ? allTrim(aCells[1]) : '');
    SetValueByID('txtInspectionEntryDefectPoints_DefectCode_' + jIdx, '', sVal);
    SetValueByID('hdInspectionEntryDefectPoints_DefectCode2_' + jIdx, '', sVal);

    // Defect Name
    sVal = ((aCells.length > 2) ? allTrim(aCells[2]) : '');
    SetValueByID('txtInspectionEntryDefectPoints_DefectName_' + jIdx, '', sVal);
    SetValueByID('hdInspectionEntryDefectPoints_DefectName2_' + jIdx, '', sVal);
    // SetValueByID('divInspectionEntryDefectPoints_DefectName_' + jIdx, 'html', sVal);

    // Defect Message
    sVal = ((aCells.length > 3) ? allTrim(aCells[3]) : '');
    SetValueByID('hdInspectionEntryDefectPoints_DefectMessage_' + jIdx, '', sVal);
    SetValueByID('divInspectionEntryDefectPoints_DefectMessage_' + jIdx, 'html', (IsBlank(sVal) ? '' : '<br />' + sVal));

    // Defect Applicability
    sVal = ((aCells.length > 4) ? getInteger(aCells[4]) : 0);
    SetValueByID('hdInspectionEntryDefectPoints_ChkDefect0_' + jIdx, '', sVal);

    sVal = ((aCells.length > 5) ? getInteger(aCells[5]) : 0);
    SetValueByID('hdInspectionEntryDefectPoints_ChkDefect1_' + jIdx, '', sVal);

    sVal = ((aCells.length > 6) ? getInteger(aCells[6]) : 0);
    SetValueByID('hdInspectionEntryDefectPoints_ChkDefect2_' + jIdx, '', sVal);

    // Defect Group
    sVal = ((aCells.length > 7) ? allTrim(aCells[7]) : '');
    SetValueByID('hdInspectionEntryDefectPoints_DCLTypeID_' + jIdx, '', sVal);
    SetValueByID('cboInspectionEntryDefectPoints_DCLTypeID_' + jIdx, 'cbo', sVal);

    sVal = ((aCells.length > 8) ? allTrim(aCells[8]) : '');
    SetValueByID('hdInspectionEntryDefectPoints_DCLTypeDs_' + jIdx, '', sVal);
    SetValueByID('divInspectionEntryDefectPoints_DCLTypeDs1_' + jIdx, 'html', sVal + "&nbsp;");
}

function InspectionEntryDefectPoints_SetDefectRowVisibility(jIdx) {
    var j, sVal, sMsg, iVal, oCode, oName, IsNewDP, IsRemoved, bReset, bShow;
    IsRemoved = GetValueByID('chkInspectionEntryDefectPoints_Remove_' + jIdx, 'chk');

    oCode = GetObjectByID('txtInspectionEntryDefectPoints_DefectCode_' + jIdx); oName = GetObjectByID('txtInspectionEntryDefectPoints_DefectName_' + jIdx);
    oName.readOnly = !IsBlank(oCode.value);

    IsNewDP = IsBlank(oCode.value) && !IsBlank(oName.value);
    oCode.readOnly = IsNewDP;
    oCode.style.display = (!IsNewDP ? '' : 'none');

    SetValueByID('divInspectionEntryDefectPoints_DefectCodeMessage_' + jIdx, 'html', (IsNewDP ? 'New' : ''));
    SetAttributeByID('divInspectionEntryDefectPoints_DefectCodeMessage_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Defect Message
    sMsg = GetValueByID('hdInspectionEntryDefectPoints_DefectMessage_' + jIdx);
    SetAttributeByID('divInspectionEntryDefectPoints_DefectMessage_' + jIdx, 'html', 'visibility', (!IsBlank(sMsg) ? 'visible' : 'hidden'));

    // Defect Group
   // bShow = !IsBlank(GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx)) && !IsBlank(oCode.value);
    SetAttributeByID('divInspectionEntryDefectPoints_DCLTypeDs1_' + jIdx, 'html', 'display', (!IsNewDP ? '' : 'none'));
    SetAttributeByID('divInspectionEntryDefectPoints_DCLTypeDs2_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Comments
    bShow = !IsRemoved && IsBlank(sMsg) && !IsBlank(GetValueByID('hdInspectionEntryDefectPoints_DefectID_' + jIdx));
    SetAttributeByID('txtInspectionEntryDefectPoints_DefectComments_' + jIdx, '', 'visibility', (bShow ? 'visible' : 'hidden'));

    // Defect Counts
    for (j = 0; j <= 2; j++) {
        iVal = getInteger(GetValueByID('hdInspectionEntryDefectPoints_ChkDefect' + j + '_' + jIdx));
        bReset = IsRemoved || !IsBlank(sMsg) || iVal < 1;

        if (bReset) {
            SetValueByID('chkInspectionEntryDefectPoints_Defect' + j + '_' + jIdx, 'chk', false);
            SetAttributeByID('txtInspectionEntryDefectPoints_Defect' + j + '_' + jIdx, '', 'visibility', 'hidden');
            SetValueByID('txtInspectionEntryDefectPoints_Defect' + j + '_' + jIdx, '', '');
            InspectionEntryDefectPoints_CalcDefectCount(jIdx, j);
        }
        SetAttributeByID('spnInspectionEntryDefectPoints_Defect' + j + '_' + jIdx, 'html', 'visibility', (bReset ? 'hidden' : 'visible'));
    }

    
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionEntryDefectPoints_DefectCountChecked(jIdx, jCol) {
    var oTxt, IsChecked;
    IsChecked = GetValueByID('chkInspectionEntryDefectPoints_Defect' + jCol + '_' + jIdx, 'chk');
    oTxt = GetObjectByID('txtInspectionEntryDefectPoints_Defect' + jCol + '_' + jIdx);
    if (oTxt == null) return;

    oTxt.style.visibility = (IsChecked ? "" : "hidden");
    oTxt.value = (IsChecked ? "1" : "");
    if (IsChecked) oTxt.focus();

    InspectionEntryDefectPoints_CalcDefectCount(jIdx, jCol);
}
function InspectionEntryDefectPoints_CalcDefectCount(jIdx, jCol) {
    var iVal = 0;

    // ---------- Check Numeric --------------------------------------------------
    iVal = getInteger(GetValueByID('txtInspectionEntryDefectPoints_Defect' + jCol + '_' + jIdx));
    SetValueByID('txtInspectionEntryDefectPoints_Defect' + jCol + '_' + jIdx, '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Horizontal Total ---------------------------------------
    iVal = getInteger(GetValueByID('txtInspectionEntryDefectPoints_Defect0_' + jIdx));
    iVal += getInteger(GetValueByID('txtInspectionEntryDefectPoints_Defect1_' + jIdx));
    iVal += getInteger(GetValueByID('txtInspectionEntryDefectPoints_Defect2_' + jIdx));
    SetValueByID('txtInspectionEntryDefectPoints_DefectT_' + jIdx, '', iVal);
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Total -----------------------------------------
    iVal = CalcArrayTotalByID('txtInspectionEntryDefectPoints_Defect' + jCol, InspectionEntryDefectPoints_Records);
    SetValueByID('txtInspectionEntryDefectPoints_TDefectCount' + jCol, '', iVal);
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Total -----------------------------------------
    iVal = CalcArrayTotalByID('txtInspectionEntryDefectPoints_DefectT', InspectionEntryDefectPoints_Records);
    SetValueByID('txtInspectionEntryDefectPoints_TDefectCountT', '', iVal);
    // ---------------------------------------------------------------------------
}
function InspectionEntryDefectPoints_CalcDefectCountAll() {
    var jCol, iVal = 0;

    // ---------- Compute Vertical Total -----------------------------------------
    for (jCol = 0; jCol <= 2; jCol++) {
        iVal = CalcArrayTotalByID('txtInspectionEntryDefectPoints_Defect' + jCol, InspectionEntryDefectPoints_Records);
        SetValueByID('txtInspectionEntryDefectPoints_TDefectCount' + jCol, '', iVal);
    }
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Total -----------------------------------------
    iVal = CalcArrayTotalByID('txtInspectionEntryDefectPoints_DefectT', InspectionEntryDefectPoints_Records);
    SetValueByID('txtInspectionEntryDefectPoints_TDefectCountT', '', iVal);
    // ---------------------------------------------------------------------------
}
// ================================================================================================

