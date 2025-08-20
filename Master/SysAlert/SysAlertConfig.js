// ============= Constants ========================================================================
//------ Constants ------//
var tblSysAlertConfig = null;
var SysAlertConfig_Cols = 0;
var SysAlertConfig_Heading_Rows = 0;
var SysAlertConfig_Records = 0;

var SysAlertConfig_ListIndex = -1;
var SysAlertConfig_Mode = 0;
var SysAlertConfig_AlertGenID = "";
var SysAlertConfig_ItemData = new Array();

function SysAlertConfig_setVars(iMode, iScreenType, sAlertGenID) {
    var sVal, sVal2;

    SysAlertConfig_Mode = iMode;
    SysAlertConfig_AlertGenID = sAlertGenID;
    tblSysAlertConfig = GetObjectByID('SysAlertConfig_Table');

    // ------- Put Heading ---------------------------------------------
    SysAlertConfig_Cols = 3 + 12 + 10;
    sVal = "&nbsp;|<a class='AncHomePage SmallCaps' href=javascript:jsCallMasterForm('" + SysAlertConfig_AlertGenID + "') >Activity</a>"
        +"|Exception|Intimation";
    
    sVal2 = "Alert|Team|Coordinator|Management|Customer|Vendor"
        + "|Team|Coordinator|Management|Customer|Vendor";

    SysAlertConfig_putHeading(sVal, sVal2);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
    function SysAlertConfig_SetIndex(iNewIndex) {
        if (iNewIndex >= SysAlertConfig_Records) return;
        if (iNewIndex == SysAlertConfig_ListIndex) return;
        SysAlertConfig_ListIndex = iNewIndex;
        jsTableSelectRow(tblSysAlertConfig, iNewIndex, SysAlertConfig_Heading_Rows);
        SysAlertConfig_SetShuffleButtons();
    }
// ================================================================================================

// ============= Heading & Add ====================================================================
    function SysAlertConfig_putHeading(sHeading, sHeading2) {
    if (tblSysAlertConfig == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    // ------- Row 1 ---------------------------------------------------
    objRow = tblSysAlertConfig.rows[SysAlertConfig_Heading_Rows];
	if (objRow == undefined) {
	    objRow = tblSysAlertConfig.insertRow(SysAlertConfig_Records);
	    SysAlertConfig_Records++;
	}
	SysAlertConfig_Heading_Rows++;

	aCells = sHeading.split("|");
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = "<span class='questext2 Bold SmallCaps'>&nbsp;" + aCells[i] + "&nbsp;</span>";
		if (i == 1) { objCell.colSpan = "2"; objCell.rowSpan = "2"; }
		else if (i == 2) objCell.colSpan = "12";
		else if (i == 3) objCell.colSpan = "10";
		else objCell.rowSpan = "2";
		iWidth = ((i == 0) ? "1%" : ((i == 1) ? "50%" : "15%"));
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------
    
    // ------- Row 2 ---------------------------------------------------
    objRow = tblSysAlertConfig.rows[SysAlertConfig_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblSysAlertConfig.insertRow(SysAlertConfig_Records);
        SysAlertConfig_Records++;
    }
    SysAlertConfig_Heading_Rows++;

    aCells = sHeading2.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = "2%"; objCell.colSpan = "2";
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------

}

function SysAlertConfig_addItem(sCheckString, sDayString, sActivityDescr, sActivityID, sActivitySubID, iSelected) {
    if (tblSysAlertConfig == null) return;

    var i, j, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aChk, aDay;

    iRow = SysAlertConfig_Records;
    objRow = tblSysAlertConfig.insertRow(iRow);
    SysAlertConfig_Records++;

    objRow.setAttribute("id", "trSysAlertConfig_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    aChk = sCheckString.split('|'); aDay = sDayString.split('|');
    for (i = 0, j = 0; i < SysAlertConfig_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	// Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - SysAlertConfig_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdSysAlertConfig_ActivityDescr_" + (iRow) + "' id='hdSysAlertConfig_ActivityDescr_" + (iRow) + "' value='" + sActivityDescr + "' />";
                sHTML += "<input type='hidden' name='hdSysAlertConfig_ActivityID_" + (iRow) + "' id='hdSysAlertConfig_ActivityID_" + (iRow) + "' value='" + sActivityID + "' />";
                sHTML += "<input type='hidden' name='hdSysAlertConfig_ActivitySubID_" + (iRow) + "' id='hdSysAlertConfig_ActivitySubID_" + (iRow) + "' value='" + sActivitySubID + "'/>";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkSysAlertConfig_Include_" + iRow + "' name='chkSysAlertConfig_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (SysAlertConfig_Mode > 0 ? "" : " disabled ") + " />";
                break;
            case 2:             // Activity Descr
                sHTML = "<a id='ancSysAlertConfig_ActivityDescr_" + iRow + "' name='ancSysAlertConfig_ActivityDescr_" + iRow + "' "
                    + " class='questext2' " + (SysAlertConfig_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkSysAlertConfig_Include_" + iRow + "') >" + sActivityDescr + "</a>&nbsp;";
                break;

            default:
                sHTML = "&nbsp;";
                if (i % 2 == 1) {
                    sHTML = "<input type='checkbox' id='chkSysAlertConfig_Day_" + j + "_" + iRow + "' name='chkSysAlertConfig_Day_" + j + "_" + iRow + "' "
                        + " value='1' " + ((getNumeric(aChk[j]) > 0) ? " checked " : "") + " "
                        + " " + (SysAlertConfig_Mode > 0 ? " onclick='SysAlertConfig_OnChecked(" + iRow + "," + j + ")' " : " disabled ") + " />";
                }
                else {
                    sHTML += "<input type='text' name='txtSysAlertConfig_Day_" + j + "_" + iRow + "' id='txtSysAlertConfig_Day_" + j + "_" + iRow + "' "
                        + " value='" + getInteger(aDay[j]) + "'  maxlength='4' " + (SysAlertConfig_Mode > 0 ? " checkInteger(this,0) " : " readonly ") + " "
                        + " class='InputTextBottom questext2' style='width:30px;text-align:center;" + ((getNumeric(aChk[j]) > 0) ? "" : "visibility:hidden") + "; background-Color: transparent;' />";
                    j++;
                }
                break;
        } // switch

        objCell.innerHTML = sHTML;
        if (i != 2)  objCell.noWrap = "nowrap";
        iWidth = ((i == 2) ? "50%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 2) ? "left" : "center"));
        
        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i % 2 == 0) ? 1 : 0), 0, 1);

    }   // for

    // SysAlertConfig_SetShowNoShow(sShowNoShow,iRow);
    objRow.setAttribute("onclick", "SysAlertConfig_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    //SysAlertConfig_SetIndex(iRow);
 
}
function SysAlertConfig_SwapRow(i, j) {
    var iCol;
    SwapValueByID('ancSysAlertConfig_ActivityDescr', 'html', i, j);
    SwapValueByID('hdSysAlertConfig_ActivityDescr', '', i, j);
    SwapValueByID('hdSysAlertConfig_ActivityID', '', i, j);
    SwapValueByID('hdSysAlertConfig_ActivitySubID', '', i, j);
    SwapValueByID('chkSysAlertConfig_Include', 'chk', i, j);

    for (iCol = 0; iCol < 11; iCol++) {
        SwapValueByID('chkSysAlertConfig_Day_' + iCol, 'chk', i, j);
        SwapValueByID('txtSysAlertConfig_Day_' + iCol, '', i, j);
        SwapAttributeByID('txtSysAlertConfig_Day_' + iCol, '', 'visibility', i, j);
    }
}
// ================================================================================================

// ============= Save Data ========================================================================
function SysAlertConfig_Save() {
    var i, iCol, str = '', strFldSep = "!~|", IsChecked = 0;

    for (i = SysAlertConfig_Heading_Rows; i < SysAlertConfig_Records; i++) {

        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdSysAlertConfig_ActivityID_' + i)
		    + strFldSep + GetValueByID('hdSysAlertConfig_ActivitySubID_' + i)
		    + strFldSep + GetValueByID('hdSysAlertConfig_ActivityDescr_' + i)
		    + strFldSep + GetValueByID('chkSysAlertConfig_Include_' + i, 'nchk');

        for (iCol = 0; iCol < 11; iCol++) {
            str += strFldSep + GetValueByID('chkSysAlertConfig_Day_' + iCol + '_' + i, 'nchk')
                + strFldSep + GetValueByID('txtSysAlertConfig_Day_' + iCol + '_' + i);
        }
    }

    SetValueByID('hdSysAlertConfig_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function SysAlertConfig_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnSysAlertConfig_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = SysAlertConfig_ListIndex <= SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records;
    }

    oObj = GetObjectByID('btnSysAlertConfig_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = SysAlertConfig_ListIndex <= SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records;
    }

    oObj = GetObjectByID('btnSysAlertConfig_Shuffle_Dn');
    if (oObj != null) {
       oObj.disabled = SysAlertConfig_ListIndex < SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records - 1;
    }

    oObj = GetObjectByID('btnSysAlertConfig_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = SysAlertConfig_ListIndex < SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records - 1;
    }

    oObj = GetObjectByID('btnSysAlertConfig_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = SysAlertConfig_ListIndex < SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records;
    }
}
function SysAlertConfig_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt, sVal;
    // ------- Validate ListIndex --------------------------------------
    if (SysAlertConfig_ListIndex < SysAlertConfig_Heading_Rows) SysAlertConfig_ListIndex = SysAlertConfig_Heading_Rows;
    if (SysAlertConfig_ListIndex >= SysAlertConfig_Records) SysAlertConfig_ListIndex = SysAlertConfig_Records - 1;
    if (SysAlertConfig_ListIndex < SysAlertConfig_Heading_Rows || SysAlertConfig_ListIndex >= SysAlertConfig_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(SysAlertConfig_ListIndex - SysAlertConfig_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + SysAlertConfig_Heading_Rows - 1;
        if (sNewIndex < SysAlertConfig_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(SysAlertConfig_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(SysAlertConfig_Records - 1); }
    else // Up or Down
    { sNewIndex = SysAlertConfig_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < SysAlertConfig_Heading_Rows) sNewIndex = SysAlertConfig_Heading_Rows;
    if (sNewIndex >= SysAlertConfig_Records) sNewIndex = SysAlertConfig_Records - 1;
    if (sNewIndex < SysAlertConfig_Heading_Rows || sNewIndex >= SysAlertConfig_Records || sNewIndex == SysAlertConfig_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < SysAlertConfig_ListIndex) {            // Moving Up
        for (i = SysAlertConfig_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            SysAlertConfig_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = SysAlertConfig_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            SysAlertConfig_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    SysAlertConfig_SetIndex(sNewIndex);
    oTxt = GetObjectByID('chkSysAlertConfig_Day_0_' + sNewIndex);
    if (oTxt != null) oTxt.focus();
    // -----------------------------------------------------------------

}
//-----------------------------------------------------------------------	
// ================================================================================================

// ============= Add An Activity Row ==============================================================
function SysAlertConfig_OpenActivityHelp() {
	var sHelpNo = '', sSearchOn = '';
    if(SysAlertConfig_Mode < 1) return;

    switch (SysAlertConfig_AlertGenID) {
        case '045':             // PO TnA
            sHelpNo = '128';
            sSearchOn = "t.POType in ('','C','D')";
            break;
        case '047':             // Sample TnA
            sHelpNo = '129';
            sSearchOn = "t.POType in('','C','D')";
            break;
        case '048':             // Invoice TnA
            sHelpNo = '261';
            break;
        case '049':             // Invoice TnA
            sHelpNo = '128';
            sSearchOn = "t.numVal3 =3";
        case '050':             // Stock-FG
            sHelpNo = '1013';
            sSearchOn = "GenId ='050'";
            break;
        case '051':             // Stock-RM
            sHelpNo = '1013';
            sSearchOn = "GenId ='051'";
            break;
        case '052':             // Enquiry
            sHelpNo = '1058';
            sSearchOn = "GenId ='052'";
            break;
        default: return;  break;
    }
	jsOpenHelp(sHelpNo, 'hdSysAlertConfig_AddRowDs', 'hdSysAlertConfig_AddRowID', 'btnSysAlertConfig_AddRow', sSearchOn, -1, 6);
}

function SysAlertConfig_HelpSelected() {
    var i, oTxt, sActID, sSubID = '', sActDescr, strIDs, arrIDs, aIDs;

    sActDescr = GetValueByID('hdSysAlertConfig_AddRowDs');
    strIDs = GetValueByID('hdSysAlertConfig_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdSysAlertConfig_AddRowID', '', ''); SetValueByID('hdSysAlertConfig_AddRowDs', '', '');

    arrIDs = strIDs.split("|");
    aIDs = arrIDs[0].split("~");
    sActID = aIDs[0]; if(aIDs.length > 1) sSubID = aIDs[1];

    // --- Check If Duplicate --------------
    for (i = SysAlertConfig_Heading_Rows; i < SysAlertConfig_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdSysAlertConfig_ActivityID_' + i) == sActID && GetValueByID('hdSysAlertConfig_ActivitySubID_' + i) == sSubID) {
            SysAlertConfig_SetIndex(i);
            SetValueByID('chkSysAlertConfig_Include_' + i, 'chk', true);
            return;
        }        
    }

    // --- Insert Row ----------------------
    SysAlertConfig_addItem('', '', sActDescr, sActID, sSubID, 1);

    // --- Focus on New Row ----------------
    SysAlertConfig_SetIndex(SysAlertConfig_Records - 1);
//    oTxt = GetObjectByID('txtSysAlertConfig_UserName_' + (getInteger(SysAlertConfig_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function SysAlertConfig_OnChecked(iRow, iCol) {
    var IsChecked;
    IsChecked = GetValueByID("chkSysAlertConfig_Day_" + iCol + "_" + iRow + "", 'chk');

    SetAttributeByID("txtSysAlertConfig_Day_" + iCol + "_" + iRow + "", '', 'visibility', (IsChecked ? "visible" : "hidden"));
    if (IsChecked) SetAttributeByID("txtSysAlertConfig_Day_" + iCol + "_" + iRow + "", '', 'focus', '');
}
// ================================================================================================
