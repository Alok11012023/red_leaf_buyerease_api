// ============= Constants ========================================================================
//------ Constants ------//
var tblClaimsItemDefectPoints = null;
var ClaimsItemDefectPoints_Cols = 0;
var ClaimsItemDefectPoints_Heading_Rows = 0;
var ClaimsItemDefectPoints_Records = 0;

var ClaimsItemDefectPoints_ListIndex = -1;
var ClaimsItemDefectPoints_Mode = 0;
var ClaimsItemDefectPoints_QRPOItemHdrID = '';
var ClaimsItemDefectPoints_DefectListType = 0;
var ClaimsItemDefectPoints_CheckList = 0;
var ClaimsItemDefectPoints_LinkDigital = 0;
var ClaimsItemDefectPoints_ActivityID = '';
var ClaimsItemDefectPoints_ProdCatgID = '';
var ClaimsItemDefectPoints_ProdSubCatgID = '';
var ClaimsItemDefectPoints_ProductID = '';
var ClaimsItemDefectPoints_POItemID = '';

function ClaimsItemDefectPoints_setVars(iMode, sQRPOItemHdrID, iDefectListType, iCheckList, iLinkDigital, sActivityID, sProdCatgID, sProdSubCatgID, sProductID, sPOItemID, iScreenType, iContactType) {

    var sVal;
    ClaimsItemDefectPoints_Mode = iMode;
    ClaimsItemDefectPoints_QRPOItemHdrID = sQRPOItemHdrID;
    ClaimsItemDefectPoints_DefectListType = iDefectListType;
    ClaimsItemDefectPoints_CheckList = iCheckList;
    ClaimsItemDefectPoints_LinkDigital = iLinkDigital;
    ClaimsItemDefectPoints_ActivityID = sActivityID;
    ClaimsItemDefectPoints_ProdCatgID = sProdCatgID;
    ClaimsItemDefectPoints_ProdSubCatgID = sProdSubCatgID;
    ClaimsItemDefectPoints_ProductID = sProductID;
    ClaimsItemDefectPoints_POItemID = sPOItemID;

    tblClaimsItemDefectPoints = GetObjectByID('ClaimsItemDefectPoints_Table');
    
    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;|&nbsp;<span class='questext2'>" + sCap_51_275 + "</span>&nbsp;";

    // Defect Description, Add New, Select
    if (ClaimsItemDefectPoints_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>" + sCap_00_53 + "</span>&nbsp;|&nbsp;|&nbsp;"; }
    else {
        sVal += "|&nbsp;<a class='questions' href=javascript:CallForm('DEFMAST') >" + sCap_00_53 + "</span>&nbsp;";
        if (getNumeric(ClaimsItemDefectPoints_DefectListType) < 3) {
            sHelpAnchor = "javascript:ClaimsItemDefectPoints_AddNewRow()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_01 + "</a>&nbsp;"
                    + "<img id='img_ClaimsItemDefectPoints_AddHelpIcon' name='img_ClaimsItemDefectPoints_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/add.gif' alt='" + sCap_51_276 + "' onclick=" + sHelpAnchor + " />";
        }
        else { sVal += "|&nbsp;"; }

        if (getNumeric(ClaimsItemDefectPoints_DefectListType) < 2) {
            sHelpAnchor = "javascript:ClaimsItemDefectPoints_OpenHelp()"
            sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_33 + "</a>&nbsp;"
                + "<img id='img_ClaimsItemDefectPoints_SelectHelpIcon' name='img_ClaimsItemDefectPoints_SelectHelpIcon' "
                + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                + " src='" + jRootPath + "/sysImages/help.gif' alt='" + sCap_51_277 + "' onclick=" + sHelpAnchor + " />";
        }
        else { sVal += "|&nbsp;"; }
    }

    // Group   .replace(/ /g,"");
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_278.replace(/ /g, "\n\n"); +"</span>&nbsp;";

    // Defect Count
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_133 + "</span>&nbsp;";
       // + "<br /><input type='text' name='txtClaimsItemDefectPoints_TDefectCount0' id='txtClaimsItemDefectPoints_TDefectCount0' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_134 + "</span>&nbsp;";
       // + "</span>&nbsp;<br /><input type='text' name='txtClaimsItemDefectPoints_TDefectCount1' id='txtClaimsItemDefectPoints_TDefectCount1' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_135 + "</span>&nbsp;";
      //  + "</span>&nbsp;<br /><input type='text' name='txtClaimsItemDefectPoints_TDefectCount2' id='txtClaimsItemDefectPoints_TDefectCount2' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_137 + "</span>&nbsp;";
       // + "</span>&nbsp;<br /><input type='text' name='txtClaimsItemDefectPoints_TDefectCountT' id='txtClaimsItemDefectPoints_TDefectCountT' readonly value='0' class='InputNoBorder questext2 Bold' style='background-color: transparent; text-align: center; width:100%;' />";

    if (ClaimsItemDefectPoints_LinkDigital > 0) {
        sVal += "|&nbsp;<span class='questext2'>" + sCap_51_261 + "</span>&nbsp;";
    }
   
    sVal += "|&nbsp;<span class='questext2'>" + sCap_51_11 + "</span>&nbsp;|&nbsp;";
    if (ClaimsItemDefectPoints_Mode > 0) sVal += "<span class='questext2'>" + sCap_00_19 + "</span>&nbsp;";

    ClaimsItemDefectPoints_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function ClaimsItemDefectPoints_SetIndex(iNewIndex) {
    if (iNewIndex == ClaimsItemDefectPoints_ListIndex) return;
    ClaimsItemDefectPoints_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaimsItemDefectPoints, iNewIndex, ClaimsItemDefectPoints_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function ClaimsItemDefectPoints_putHeading(sHeading) {
    if (tblClaimsItemDefectPoints == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblClaimsItemDefectPoints.rows[0];
	if (objRow == undefined) {
	    objRow = tblClaimsItemDefectPoints.insertRow(ClaimsItemDefectPoints_Records);
	    ClaimsItemDefectPoints_Records++;
	}
	ClaimsItemDefectPoints_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	ClaimsItemDefectPoints_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(i);
	    objCell = objRow.insertCell(i);
	    
		objCell.innerHTML = aCells[i];
		if (ClaimsItemDefectPoints_LinkDigital > 0 && i == aCells.length - 3) objCell.colSpan = "2";
		if (i == 3) objCell.noWrap = "nowrap";
		iWidth = ((i == 2 || i == aCells.length - 2) ? "40%" : ((i == 3) ? "10%" : "2%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 2 || i == 3) ? 0 : 1), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function ClaimsItemDefectPoints_addItem(sRowID, sDefectID, sDefectCode, sDefectName, sDefectMessage, sDCLTypeID, sDCLTypeDs, sDefectComments, sSampleRqstCriticalRowID, sPOItemHdrCriticalRowID, sRemoveFlag, sDefectCount, sIsDefect, sTotalDefects, sDigitalIDs, sDigitalDs) {

    if (tblClaimsItemDefectPoints == null) return;

    var i, j, iCol, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;
    var aDefectCount, aIsDefect;
    
    aDefectCount = sDefectCount.split("|");
    aIsDefect = sIsDefect.split("|");

    iRow = ClaimsItemDefectPoints_Records;
    objRow = tblClaimsItemDefectPoints.insertRow(iRow);
    ClaimsItemDefectPoints_Records++;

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
        if ((i == 8 || i == 9) && ClaimsItemDefectPoints_LinkDigital < 1) continue;
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - ClaimsItemDefectPoints_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DefectID_" + iRow + "' name='hdClaimsItemDefectPoints_DefectID_" + iRow + "' value='" + sDefectID + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DefectCode2_" + iRow + "' name='hdClaimsItemDefectPoints_DefectCode2_" + iRow + "' value='" + sDefectCode + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DefectName2_" + iRow + "' name='hdClaimsItemDefectPoints_DefectName2_" + iRow + "' value='" + sDefectName + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DefectMessage_" + iRow + "' name='hdClaimsItemDefectPoints_DefectMessage_" + iRow + "' value='" + sDefectMessage + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DigitalIDs_" + iRow + "' name='hdClaimsItemDefectPoints_DigitalIDs_" + iRow + "' value='" + sDigitalIDs + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_RowID_" + iRow + "' name='hdClaimsItemDefectPoints_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1: 			// Defect Code																																																																																							hdRowIDItem
                sVal = ((IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "New" : "");
                sHTML = "<input type=text name='txtClaimsItemDefectPoints_DefectCode_" + iRow + "' id='txtClaimsItemDefectPoints_DefectCode_" + iRow + "' "
                    + " " + ((ClaimsItemDefectPoints_Mode > 0 && IsBlank(sVal) && (sDefectID.indexOf("#") < 0)) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectCode, "'", "&#39;") + "' onblur='ClaimsItemDefectPoints_DefectCodeChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' "
                    + " style='background-color: transparent; width:70px;display:" + (IsBlank(sVal) ? "" : "none") + ";' />";
                sHTML += "<span name='divClaimsItemDefectPoints_DefectCodeMessage_" + iRow + "' id='divClaimsItemDefectPoints_DefectCodeMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='display:" + (!IsBlank(sVal) ? "" : "none") + ";'>" + sVal + "</span>";
                break;

            case 2:             // Defect Name
                objCell.colSpan = "3";
                // sHTML = "<span name='divClaimsItemDefectPoints_DefectName_" + iRow + "' id='divClaimsItemDefectPoints_DefectName_" + iRow + "' "
                //            + " class='questext2'>" + sDefectName + "</span>&nbsp;"
                sHTML = "<input type=text name='txtClaimsItemDefectPoints_DefectName_" + iRow + "' id='txtClaimsItemDefectPoints_DefectName_" + iRow + "' "
                    + " " + (ClaimsItemDefectPoints_Mode > 0 && IsBlank(sDefectCode) ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectName, "'", "&#39;") + "' onblur='ClaimsItemDefectPoints_DefectNameChanged(" + iRow + ")' "
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%;' />";
                sHTML += "<span name='divClaimsItemDefectPoints_DefectMessage_" + iRow + "' id='divClaimsItemDefectPoints_DefectMessage_" + iRow + "' "
                    + " class='ErrorMessage' style='visibility:" + (!IsBlank(sDefectMessage) ? "" : "hidden") + "'>" + sDefectMessage + "</span>";
                break;

            case 3:             // Defect Group
                sHTML = "";
                sHTML += "<input type='hidden' id='hdClaimsItemDefectPoints_DCLTypeID_" + iRow + "' name='hdClaimsItemDefectPoints_DCLTypeID_" + iRow + "' value='" + sDCLTypeID + "' />"
                    + "<input type='hidden' id='hdClaimsItemDefectPoints_DCLTypeDs_" + iRow + "' name='hdClaimsItemDefectPoints_DCLTypeDs_" + iRow + "' value='" + sDCLTypeDs + "' />";

                sHTML += "<span name='divClaimsItemDefectPoints_DCLTypeDs1_" + iRow + "' id='divClaimsItemDefectPoints_DCLTypeDs1_" + iRow + "' class='questext2' "
                    + " style='display:" + ((ClaimsItemDefectPoints_Mode < 1 || !IsBlank(sDefectCode) || IsBlank(sDefectName)) ? "" : "none") + "'>" + sDCLTypeDs + "&nbsp;</span>";
                // Combo
                sHTML += "<span name='divClaimsItemDefectPoints_DCLTypeDs2_" + iRow + "' id='divClaimsItemDefectPoints_DCLTypeDs2_" + iRow + "' "
                    + " style='display:" + ((ClaimsItemDefectPoints_Mode > 0 && IsBlank(sDefectCode) && !IsBlank(sDefectName)) ? "" : "none") + "'>";
                sVal = "onchange=javascript:SetComboBoxByID('cboClaimsItemDefectPoints_DCLTypeID_" + iRow + "','hdClaimsItemDefectPoints_DCLTypeID_" + iRow + "','hdClaimsItemDefectPoints_DCLTypeDs_" + iRow + "')";
                sHTML += BuildComboString("cboClaimsItemDefectPoints_DCLTypeID_" + iRow + "", ClaimsItemDefectPoints_DCLTypeArray, sDCLTypeID, ClaimsItemDefectPoints_Mode, "100px", true, sVal, "", "", "");
                sHTML += "</span>";
                break;

            case 4:             // Critical
            case 5:             // Major
            case 6:             // Minor
                j = i - 4;
                sHTML = "";
                sHTML += "<input type='hidden' id='hdClaimsItemDefectPoints_ChkDefect" + j + "_" + iRow + "' name='hdClaimsItemDefectPoints_ChkDefect" + j + "_" + iRow + "' value='" + ((aIsDefect != null && aIsDefect.length > j) ? aIsDefect[j] : "") + "' />";

                sHTML += "<span id='spnClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' name='spnClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' "
                    + " style='visibility:" + ((getInteger(aIsDefect[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? "" : "hidden") + "'>";
                sHTML += "<input type='checkbox' id='chkClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' name='chkClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='1' " + ((ClaimsItemDefectPoints_Mode > 0) ? " onclick='ClaimsItemDefectPoints_DefectCountChecked(" + (iRow) + ", " + j + ")' " : " disabled ") + " "
			        + " " + ((getInteger(aIsDefect[j]) > 0 && getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? " checked " : "") + " />";
                sHTML += "<input type='text' name='txtClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' id='txtClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='" + ((getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(aDefectCount[j]) : "") + "' "
			        + " " + ((ClaimsItemDefectPoints_Mode > 0) ? " onblur='ClaimsItemDefectPoints_CalcDefectCount(" + (iRow) + ", " + j + ")' " : " readOnly ") + " "
			        + " class='InputNoBorder questext2' "
			        + " style='width:30px; background-color: transparent; border-bottom: solid 1px silver; Text-align:center; visibility:" + ((getInteger(aDefectCount[j]) > 0) ? "" : "hidden") + "' />";
                sHTML += "<input type='hidden' name='hdClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' id='hdClaimsItemDefectPoints_Defect" + j + "_" + iRow + "' "
			        + " value='" + ((getInteger(aDefectCount[j]) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(aDefectCount[j]) : "") + "' />";
                sHTML += "</span>";
                break;

            case 7:             // Total
                sHTML = "<input type='text' name='txtClaimsItemDefectPoints_DefectT_" + iRow + "' id='txtClaimsItemDefectPoints_DefectT_" + iRow + "' "
			        + " value='" + ((getInteger(sTotalDefects) > 0 && getNumeric(sRemoveFlag) < 1) ? getInteger(sTotalDefects) : "-") + "' "
			        + " readOnly class='InputNoBorder questext2 Bold' style='width:50px; background-color: transparent; Text-align:center' />";
                break;
                       
            case 8:             // Digital
                sHTML = "<span nowrap name='spnClaimsItemDefectPoints_DigitalDs_" + iRow + "' id='spnClaimsItemDefectPoints_DigitalDs_" + iRow + "' "
                    + " class='questext2' style='visibility:" + ((ClaimsItemDefectPoints_LinkDigital > 0) ? "visible" : "hidden") + "'>" + sDigitalDs + "</span>";
                break;

            case 9:             // Add Digital
                sHTML = "&nbsp;";
                if (ClaimsItemDefectPoints_Mode > 0) {
                    sHTML += "<img name='imgClaimsItemDefectPoints_Digital_" + iRow + "' id='imgClaimsItemDefectPoints_Digital_" + iRow + "' "
                    + " src='" + jRootPath + "/sysImages/wlink.gif' onclick='javascript:ClaimsItemDefectPoints_OpenDigitalHelp(" + iRow + ");' "
                    + " style='cursor: pointer; visibility:" + ((ClaimsItemDefectPoints_LinkDigital > 0) ? "visible" : "hidden") + "' />";
                }

                break;
                
            case 10:             // Comments
                sHTML = "<input type='text' name='txtClaimsItemDefectPoints_DefectComments_" + iRow + "' id='txtClaimsItemDefectPoints_DefectComments_" + iRow + "' "
                    + " " + (ClaimsItemDefectPoints_Mode > 0 ? " " : " readonly ") + " "
                    + " value='" + strTrans(sDefectComments, "'", "&#39;") + "'"
                    + " class='InputNoBorder questext2' style='background-color: transparent; width:100%; visibility:" + ((getNumeric(sRemoveFlag) < 1 && !IsBlank(sDefectID) && allTrim(sDefectMessage) != "null") ? "visible" : "hidden") + "' />";
                break;


            case 11: 			// Remove
                sHTML = "<input type='checkbox' id='chkClaimsItemDefectPoints_Remove_" + iRow + "'  name='chkClaimsItemDefectPoints_Remove_" + iRow + "' "
                    + " " + ((ClaimsItemDefectPoints_Mode == 0) ? " disabled " : "") + " "
                    + " onclick='ClaimsItemDefectPoints_SetDefectRowVisibility(" + iRow + ")' "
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
    objRow.setAttribute("onclick", "ClaimsItemDefectPoints_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    ClaimsItemDefectPoints_SetIndex(iRow);
}

function ClaimsItemDefectPoints_Footer(sFooterName, sFieldName, sDefectCount, iRowID, iMode) {
    if (tblClaimsItemDefectPoints == null) return;
    var i, j, iRow, sHTML, objRow, objCell, aDefectCount, iVal;

    aDefectCount = sDefectCount.split("|");
    iRow = getNumeric(ClaimsItemDefectPoints_Records) + iRowID;
    objRow = tblClaimsItemDefectPoints.insertRow(iRow);
    //ClaimsItemDefectPoints_Records++;

    //objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_FOOTER_COLOR;
    objRow.style.color = TABLE_FOOTER_FORECOLOR;

    for (i = 0; i < 6; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 		 // Name
                objCell.colSpan = "6";
                sHTML = "<span name='div" + sFieldName + "' id='div" + sFieldName + "' class='questext2 bold'>&nbsp;" + sFooterName + "&nbsp;</span>";
                break;

            case 1:           // Critical
            case 2:           // Major
            case 3:           // Minor
                j = i - 1;
                sHTML = "<input type='text' name='txt" + sFieldName + j + "' id='txt" + sFieldName + j + "' "
                    + " " + ((iMode > 0) ? " onblur='ClaimsItemDefectPoints_CalcPeicesCountAll()'" : " readOnly ") + " "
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
                objCell.colSpan = 2 + ((ClaimsItemDefectPoints_LinkDigital > 0) ? 2 : 0);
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
function ClaimsItemDefectPoints_Save() {
    var i, str = '', sVal, sMsg = '', iDefectCount, strFldSep = "!~|", sKey = '', sAllKeys = 'blank', sValue2 = '';

    for (i = ClaimsItemDefectPoints_Heading_Rows; i < ClaimsItemDefectPoints_Records; i++) {
        
        // Validate Duplicacy
        if (!GetValueByID('chkClaimsItemDefectPoints_Remove_' + i, 'chk')) {
            
            // If Defect Code or Description is missing or Defect Point is not applicable
            sVal = GetValueByID('hdClaimsItemDefectPoints_DefectMessage_' + i);
            if (!IsBlank(sVal)) {
                sMsg = sCap_51_283_base;
                sValue2 = sCap_51_283_second;
            }

            // Check Duplicacy
            if (IsBlank(sMsg)) {
                sVal = GetObjectByID('txtClaimsItemDefectPoints_DefectCode_' + i);
                sKey = GetValueByID('hdClaimsItemDefectPoints_DefectID_' + i);
                if (sKey == '' || sKey == 'null') sKey = allTrim(GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i));
                sKey = '|' + sKey.toLowerCase() + '|';
                if (sAllKeys.indexOf(sKey) >= 0) {
                    sMsg = GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i) + " " + sCap_51_281_base;
                    sValue2 = GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i) + " " + sCap_51_281_second;
                }
                sAllKeys += sKey;
            }
            // If Not a Check-List and No Data is entered
            if(IsBlank(sMsg) && getNumeric(ClaimsItemDefectPoints_CheckList) < 1) {
                if(IsBlank(GetValueByID('txtClaimsItemDefectPoints_DefectComments_' + i)) && getNumeric(GetValueByID('txtClaimsItemDefectPoints_Defect0_' + i)) + getNumeric(GetValueByID('txtClaimsItemDefectPoints_Defect1_' + i)) + getNumeric(GetValueByID('txtClaimsItemDefectPoints_Defect2_' + i)) < 1) {
                    sMsg = GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i) + " " + sCap_51_298_base;
                    sValue2 = GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i) + " " + sCap_51_298_second;
                }
            }
            if(!IsBlank(sMsg)) {
                ClaimsItemDefectPoints_SetIndex(i);
                sMsg = sMsg + '\n\n' + sCap_51_279_base + '\n\n' + sCap_51_280_base;
                sValue2 = sValue2 + '\n\n' + sCap_51_279_second + '\n\n' + sCap_51_280_second;
                alert(sMsg + (sMsg != sValue2 ? sValue2 : ''));
                return false;
            }
        } // End Validation

        str += ((str == '') ? "" : "|~!")
		    + GetValueByID('hdClaimsItemDefectPoints_DefectID_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_RowID_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_DefectCode_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_DefectName_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_DefectMessage_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_ChkDefect0_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_ChkDefect1_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_ChkDefect2_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_Defect0_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_Defect1_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_Defect2_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_DefectT_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_DCLTypeID_' + i)
		    + strFldSep + GetValueByID('hdClaimsItemDefectPoints_DCLTypeDs_' + i)
		    + strFldSep + GetValueByID('txtClaimsItemDefectPoints_DefectComments_' + i)
            + strFldSep + GetValueByID('hdClaimsItemDefectPoints_DigitalIDs_' + i)
		    + strFldSep + GetValueByID('chkClaimsItemDefectPoints_Remove_' + i, 'nchk');
    }
    SetValueByID('hdClaimsItemDefectPoints_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Add Defect =======================================================================
function ClaimsItemDefectPoints_AddNewRow() {
    ClaimsItemDefectPoints_addItem('', '', '', '', '', '', '', '', '', '', 0, '', '', 0, '', '');

    // --- Focus on New Row ----------------
    ClaimsItemDefectPoints_SetIndex(ClaimsItemDefectPoints_Records);
    var oTxt = GetObjectByID('txtClaimsItemDefectPoints_DefectCode_' + (getInteger(ClaimsItemDefectPoints_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

function ClaimsItemDefectPoints_OpenHelp() {
    var iPos, sSearchOn = '';

//    iPos = getInteger(ClaimsItemDefectPoints_ActivityID.substring(5, 10));
//    sSearchOn += " (CONVERT(BIGINT,Substring(DefectMaster.InspectionStage,1,12)) < 1 OR CONVERT(BIGINT,Substring(DefectMaster.InspectionStage," + iPos + ",1)) > 0) "

    sSearchOn += " DefectMaster.pRowID in "
        + " (Select DAM.DefectID From DefectApplicableMatrix DAM "
        + "         Where DAM.DefectID = DefectMaster.pRowID And DAM.recEnable = 1 "
        + "             And DAM.CategoryID = '" + ClaimsItemDefectPoints_ProdCatgID + "'  "
        + "	            And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" + ClaimsItemDefectPoints_ProdSubCatgID + "')  "
        + "	            And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" + ClaimsItemDefectPoints_ProductID + "')  "
        + " ) ";
    jsOpenHelp("66", "hdClaimsItemDefectPoints_AddRowDs", "hdClaimsItemDefectPoints_AddRowID", "btnClaimsItemDefectPoints_AddRow", sSearchOn, -1, 6);
}

function ClaimsItemDefectPoints_HelpSelected() {
    var i, oTxt, aVal, sVal, jIdx, sDefectID, sDefectName;

    sDefectName = GetValueByID('hdClaimsItemDefectPoints_AddRowDs');
    sDefectID = GetValueByID('hdClaimsItemDefectPoints_AddRowID');
    SetValueByID('hdClaimsItemDefectPoints_AddRowID', '', ''); SetValueByID('hdClaimsItemDefectPoints_AddRowDs', '', '');
    if (IsBlank(sDefectID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = ClaimsItemDefectPoints_Heading_Rows; i < ClaimsItemDefectPoints_Records; i++) {
        // Validate Duplicacy
        if (GetValueByID('hdClaimsItemDefectPoints_DefectID_' + i) == allTrim(sDefectID)) {
            ClaimsItemDefectPoints_SetIndex(i);
            SetValueByID('chkClaimsItemDefectPoints_Remove_' + i, 'chk', false);
            return;
        }
    }

    // --- Check If No Rows Or Last Row is Used  -------------------------
    jIdx = (getInteger(ClaimsItemDefectPoints_Records) - 1);
    oTxt = GetObjectByID('hdClaimsItemDefectPoints_DefectID_' + jIdx);
    if (oTxt == null || !IsBlank(oTxt.value)) {
        ClaimsItemDefectPoints_addItem('', sDefectID, '', sDefectName, '', '', '', '', '', '', 0, '', '', 0, '', '');
        jIdx = (getInteger(ClaimsItemDefectPoints_Records) - 1);
    }
    else {
        SetValueByID('hdClaimsItemDefectPoints_DefectID_' + jIdx, '', sDefectID);
        SetValueByID('chkClaimsItemDefectPoints_Remove_' + jIdx, 'chk', false);
    }
    // --- Fill Defect Details -------------------------------------------
    sRef = GetValueByID('hdClaimsItemDefectPoints_DefectID_' + jIdx);

    if (AjaxObj == null) return;
    sVal = AjaxObj.GetDefectMasterDetails(sRef, ClaimsItemDefectPoints_POItemID, ClaimsItemDefectPoints_ActivityID, 
        ClaimsItemDefectPoints_ProdCatgID, ClaimsItemDefectPoints_ProdSubCatgID, ClaimsItemDefectPoints_ProductID, 0).value;

    ClaimsItemDefectPoints_PutDefectData2Row(jIdx, sVal);
    ClaimsItemDefectPoints_SetDefectRowVisibility(jIdx);

    // --- Focus on New Row -----------------------------------------------
    ClaimsItemDefectPoints_SetIndex(ClaimsItemDefectPoints_Records);
    //    oTxt = GetObjectByID('txtClaimsItemDefectPoints_DefectCode_' + (getInteger(ClaimsItemDefectPoints_Records) - 1));
    //    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ============= Defect Help ======================================================================
function ClaimsItemDefectPoints_OpenDigitalHelp(iRow) {
    var sUrl = jRootPath + "/Claims/ClaimsItemDigitalHelp.aspx?QRPOItemHdrID=" + ClaimsItemDefectPoints_QRPOItemHdrID + "&RowIndex=" + iRow + "&SelectedID=" + GetValueByID('hdClaimsItemDefectPoints_DigitalIDs_' + iRow);
    jsC1Window_Show(sUrl, 'Select Images', 1, false, true, 500, 400);
}
// ================================================================================================

// ============= Defect Details ===================================================================
function ClaimsItemDefectPoints_DefectNameChanged(jIdx) {
    var sVal, sRef, oVal;

    if (ClaimsItemDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtClaimsItemDefectPoints_DefectName_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdClaimsItemDefectPoints_DefectName2_' + jIdx))) return;

    if (!IsBlank(sRef)) sVal = "null||" + sRef + "||1|1|1|||";
    else sVal = "|||" + sCap_51_315 + "|0|0|0|||";

    ClaimsItemDefectPoints_PutDefectData2Row(jIdx, sVal);
    ClaimsItemDefectPoints_SetDefectRowVisibility(jIdx);
}

function ClaimsItemDefectPoints_DefectCodeChanged(jIdx) {
    var sVal, sRef, oVal;

    if (ClaimsItemDefectPoints_Mode < 1) return;
    oVal = GetObjectByID('txtClaimsItemDefectPoints_DefectCode_' + jIdx);
    if (oVal == null || oVal.readOnly) return;

    sRef = oVal.value;
    if (allTrim(sRef) == allTrim(GetValueByID('hdClaimsItemDefectPoints_DefectCode2_' + jIdx))) return;

    if (AjaxObj == null) return;
    if (!IsBlank(sRef)) {
        sVal = AjaxObj.GetDefectMasterDetails(sRef, ClaimsItemDefectPoints_POItemID, ClaimsItemDefectPoints_ActivityID,
            ClaimsItemDefectPoints_ProdCatgID, ClaimsItemDefectPoints_ProdSubCatgID, ClaimsItemDefectPoints_ProductID, 2).value;
    }
    else
    { sVal = "|||" + sCap_51_315 + "|0|0|0|||"; }

    ClaimsItemDefectPoints_PutDefectData2Row(jIdx, sVal);
    ClaimsItemDefectPoints_SetDefectRowVisibility(jIdx);
}

function ClaimsItemDefectPoints_PutDefectData2Row(jIdx, sString) {
    var sVal, aCells = sString.split("|");

    // Defect ID
    SetValueByID('hdClaimsItemDefectPoints_DefectID_' + jIdx, '', allTrim(aCells[0]));

    // Defect Code
    sVal = ((aCells.length > 1) ? allTrim(aCells[1]) : '');
    SetValueByID('txtClaimsItemDefectPoints_DefectCode_' + jIdx, '', sVal);
    SetValueByID('hdClaimsItemDefectPoints_DefectCode2_' + jIdx, '', sVal);

    // Defect Name
    sVal = ((aCells.length > 2) ? allTrim(aCells[2]) : '');
    SetValueByID('txtClaimsItemDefectPoints_DefectName_' + jIdx, '', sVal);
    SetValueByID('hdClaimsItemDefectPoints_DefectName2_' + jIdx, '', sVal);
    // SetValueByID('divClaimsItemDefectPoints_DefectName_' + jIdx, 'html', sVal);

    // Defect Message
    sVal = ((aCells.length > 3) ? allTrim(aCells[3]) : '');
    SetValueByID('hdClaimsItemDefectPoints_DefectMessage_' + jIdx, '', sVal);
    SetValueByID('divClaimsItemDefectPoints_DefectMessage_' + jIdx, 'html', (IsBlank(sVal) ? '' : '<br />' + sVal));

    // Defect Applicability
    sVal = ((aCells.length > 4) ? getInteger(aCells[4]) : 0);
    SetValueByID('hdClaimsItemDefectPoints_ChkDefect0_' + jIdx, '', sVal);

    sVal = ((aCells.length > 5) ? getInteger(aCells[5]) : 0);
    SetValueByID('hdClaimsItemDefectPoints_ChkDefect1_' + jIdx, '', sVal);

    sVal = ((aCells.length > 6) ? getInteger(aCells[6]) : 0);
    SetValueByID('hdClaimsItemDefectPoints_ChkDefect2_' + jIdx, '', sVal);

    // Defect Group
    sVal = ((aCells.length > 7) ? allTrim(aCells[7]) : '');
    SetValueByID('hdClaimsItemDefectPoints_DCLTypeID_' + jIdx, '', sVal);
    SetValueByID('cboClaimsItemDefectPoints_DCLTypeID_' + jIdx, 'cbo', sVal);

    sVal = ((aCells.length > 8) ? allTrim(aCells[8]) : '');
    SetValueByID('hdClaimsItemDefectPoints_DCLTypeDs_' + jIdx, '', sVal);
    SetValueByID('divClaimsItemDefectPoints_DCLTypeDs1_' + jIdx, 'html', sVal + "&nbsp;");
}

function ClaimsItemDefectPoints_SetDefectRowVisibility(jIdx) {
    var j, sVal, sMsg, iVal, oCode, oName, IsNewDP, IsRemoved, bReset, bShow;
    IsRemoved = GetValueByID('chkClaimsItemDefectPoints_Remove_' + jIdx, 'chk');

    oCode = GetObjectByID('txtClaimsItemDefectPoints_DefectCode_' + jIdx); oName = GetObjectByID('txtClaimsItemDefectPoints_DefectName_' + jIdx);
    oName.readOnly = !IsBlank(oCode.value);

    IsNewDP = IsBlank(oCode.value) && !IsBlank(oName.value);
    oCode.readOnly = IsNewDP;
    oCode.style.display = (!IsNewDP ? '' : 'none');

    SetValueByID('divClaimsItemDefectPoints_DefectCodeMessage_' + jIdx, 'html', (IsNewDP ? 'New' : ''));
    SetAttributeByID('divClaimsItemDefectPoints_DefectCodeMessage_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Defect Message
    sMsg = GetValueByID('hdClaimsItemDefectPoints_DefectMessage_' + jIdx);
    SetAttributeByID('divClaimsItemDefectPoints_DefectMessage_' + jIdx, 'html', 'visibility', (!IsBlank(sMsg) ? 'visible' : 'hidden'));

    // Defect Group
   // bShow = !IsBlank(GetValueByID('hdClaimsItemDefectPoints_DefectID_' + jIdx)) && !IsBlank(oCode.value);
    SetAttributeByID('divClaimsItemDefectPoints_DCLTypeDs1_' + jIdx, 'html', 'display', (!IsNewDP ? '' : 'none'));
    SetAttributeByID('divClaimsItemDefectPoints_DCLTypeDs2_' + jIdx, 'html', 'display', (IsNewDP ? '' : 'none'));

    // Comments
    bShow = !IsRemoved && IsBlank(sMsg) && !IsBlank(GetValueByID('hdClaimsItemDefectPoints_DefectID_' + jIdx));
    SetAttributeByID('txtClaimsItemDefectPoints_DefectComments_' + jIdx, '', 'visibility', (bShow ? 'visible' : 'hidden'));

    // Defect Counts
    for (j = 0; j <= 2; j++) {
        iVal = getInteger(GetValueByID('hdClaimsItemDefectPoints_ChkDefect' + j + '_' + jIdx));
        bReset = IsRemoved || !IsBlank(sMsg) || iVal < 1;

        if (bReset) {
            SetValueByID('chkClaimsItemDefectPoints_Defect' + j + '_' + jIdx, 'chk', false);
            SetAttributeByID('txtClaimsItemDefectPoints_Defect' + j + '_' + jIdx, '', 'visibility', 'hidden');
            SetValueByID('txtClaimsItemDefectPoints_Defect' + j + '_' + jIdx, '', '');
            ClaimsItemDefectPoints_CalcDefectCount(jIdx, j);
        }
        SetAttributeByID('spnClaimsItemDefectPoints_Defect' + j + '_' + jIdx, 'html', 'visibility', (bReset ? 'hidden' : 'visible'));
    }
}

// ================================================================================================

// ============= Form Functionality ===============================================================
function ClaimsItemDefectPoints_DefectCountChecked(jIdx, jCol) {
    var oTxt, IsChecked;
    IsChecked = GetValueByID('chkClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx, 'chk');
    oTxt = GetObjectByID('txtClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx);
    if (oTxt == null) return;

    oTxt.style.visibility = (IsChecked ? "" : "hidden");
    oTxt.value = (IsChecked ? "1" : "");
    if (IsChecked) oTxt.focus();
    ClaimsItemDefectPoints_CalcDefectCount(jIdx, jCol);    
}

function ClaimsItemDefectPoints_CalcPermissibleDefectPoints() {
    var iVal, sVal, arr;

    SetComboBoxByID('cboWorkmanShip_SampleSizeID', 'hdWorkmanShip_SampleSizeID','');
    SetComboBoxByID('cboWorkmanShip_QLMajor', 'hdWorkmanShip_QLMajor','');
    SetComboBoxByID('cboWorkmanShip_QLMinor', 'hdWorkmanShip_QLMinor','');

    if (AjaxObj == null) return;
    sVal = AjaxObj.GetPermissibleDefects(GetValueByID('hdWorkmanShip_SampleSizeID', ''), GetValueByID('hdWorkmanShip_QLMajor', ''), GetValueByID('hdWorkmanShip_QLMinor', '')).value;
    if (sVal == null || IsBlank(sVal)) return;
    arr = sVal.split('|');
    iVal = getNumeric(arr[0]);
    SetValueByID('txtClaimsItemDefectPoints_TPermissibleDefects1', '', iVal);

    iVal = 0; if (arr.length > 1) iVal = getNumeric(arr[1]);
    SetValueByID('txtClaimsItemDefectPoints_TPermissibleDefects2', '', iVal);
}


function ClaimsItemDefectPoints_CalcDefectCount(jIdx, jCol) {
    var iVal = 0, iVal2=0;

    // ---------- Check If Count Value Not Changed -------------------------------
    iVal = getInteger(GetValueByID('txtClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx));
    iVal2 = getInteger(GetValueByID('hdClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx));
    if (iVal == iVal2) return;
    // ---------------------------------------------------------------------------

    // ---------- Check Numeric --------------------------------------------------
    SetValueByID('txtClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx, '', ((iVal == 0) ? '' : iVal));
    SetValueByID('hdClaimsItemDefectPoints_Defect' + jCol + '_' + jIdx, '', ((iVal == 0) ? '' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Horizontal Total ---------------------------------------
    iVal = getInteger(GetValueByID('txtClaimsItemDefectPoints_Defect0_' + jIdx));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_Defect1_' + jIdx));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_Defect2_' + jIdx));
    SetValueByID('txtClaimsItemDefectPoints_DefectT_' + jIdx, '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Total -----------------------------------------
    iVal = CalcArrayTotalByID('txtClaimsItemDefectPoints_Defect' + jCol, ClaimsItemDefectPoints_Records);
    SetValueByID('txtClaimsItemDefectPoints_TDefectCount' + jCol, '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Grand Total -----------------------------------
    iVal = getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount0'));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount1'));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount2'));
    //  iVal = CalcArrayTotalByID('txtClaimsItemDefectPoints_DefectT', ClaimsItemDefectPoints_Records);
    SetValueByID('txtClaimsItemDefectPoints_TDefectCountT', '', ((iVal == 0) ? '-' : iVal));
    // ---------------------------------------------------------------------------
}

function ClaimsItemDefectPoints_CalcDefectCountAll() {
    var jCol, iVal = 0;

    // ---------- Compute Vertical Total -----------------------------------------
    for (jCol = 0; jCol <= 2; jCol++) {
        iVal = CalcArrayTotalByID('txtClaimsItemDefectPoints_Defect' + jCol, ClaimsItemDefectPoints_Records);
        SetValueByID('txtClaimsItemDefectPoints_TDefectCount' + jCol, '', iVal);
    }
    // ---------------------------------------------------------------------------

    // ---------- Compute Vertical Grand Total -----------------------------------
    iVal = getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount0'));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount1'));
    iVal += getInteger(GetValueByID('txtClaimsItemDefectPoints_TDefectCount2'));
   // iVal = CalcArrayTotalByID('txtClaimsItemDefectPoints_DefectT', ClaimsItemDefectPoints_Records);
    SetValueByID('txtClaimsItemDefectPoints_TDefectCountT', '', iVal);
    // ---------------------------------------------------------------------------
}

function ClaimsItemDefectPoints_CalcPeicesCountAll() {
    var jCol, iVal = 0, iTotal = 0;

    // ----------Check Numeric ---------------------------------------------------
    for (jCol = 0; jCol <= 2; jCol++) {
        iVal = getInteger(GetValueByID('txtClaimsItemDefectPoints_PieceCount' + jCol));
        SetValueByID('txtClaimsItemDefectPoints_PieceCount' + jCol, '', iVal);
        iTotal += iVal;
    }
    // ---------------------------------------------------------------------------
    SetValueByID('txtClaimsItemDefectPoints_PieceCountT', '', iTotal);
}
// ================================================================================================

