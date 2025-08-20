// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionReportEntry_ItemMeasurement = null;
var InspectionReportEntry_ItemMeasurement_Cols = 0;
var InspectionReportEntry_ItemMeasurement_Heading_Rows = 0;
var InspectionReportEntry_ItemMeasurement_Records = 0;

var InspectionReportEntry_ItemMeasurement_ListIndex = -1;
var InspectionReportEntry_ItemMeasurement_Mode = 0;
var InspectionReportEntry_ItemMeasurement_DefaultSampleSizeID = '';
var InspectionReportEntry_ItemMeasurement_FeedSize = 0;
var InspectionReportEntry_ItemMeasurement_ArrSmplSize = '';
var InspectionReportEntry_ItemMeasurement_ArrInspResult = '';

function InspectionReportEntry_ItemMeasurement_setVars(iMode, iScreenType, sDefaultSampleSizeID, iFeedSize, ArrSmplSize, ArrInspResult) {
    var sVal, sHelpAnchor;

    InspectionReportEntry_ItemMeasurement_Mode = iMode;
    InspectionReportEntry_ItemMeasurement_DefaultSampleSizeID = sDefaultSampleSizeID;
    InspectionReportEntry_ItemMeasurement_FeedSize = iFeedSize;
    InspectionReportEntry_ItemMeasurement_ArrSmplSize = ArrSmplSize;
    InspectionReportEntry_ItemMeasurement_ArrInspResult = ArrInspResult;

    tblInspectionReportEntry_ItemMeasurement = GetObjectByID('InspectionReportEntry_ItemMeasurement_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "&nbsp;&nbsp;&nbsp;|&nbsp;<span class='questext2'>" + sCap_00_53 + "</span>&nbsp;";
    if (InspectionReportEntry_ItemMeasurement_Mode < 1)
    { sVal += "|&nbsp;|" + sCap_51_231 + "|" + sCap_51_233 + "|" + sCap_51_136 + "|&nbsp;"; }
    else {
        sHelpAnchor = "javascript:InspectionReportEntry_ItemMeasurement_AddNewRow(2)"
        sVal += "|&nbsp;<a class='AncHomePage' href=" + sHelpAnchor + ">" + sCap_00_01 + "</a>&nbsp;"
                + "<img id='img_InspectionReportEntry_ItemMeasurement_AddHelpIcon' name='img_InspectionReportEntry_ItemMeasurement_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/add.gif' alt='" + sCap_51_258 + "' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;";
        // Sample Size
        sVal += "|<a class=AncHomePage href=javascript:jsCallMasterForm('320','') >" + sCap_51_231 + "</a>";

        // Finding
        sVal += "|" + sCap_51_233;
        
        // Result
        sVal += "|<a class=AncHomePage href=javascript:jsCallMasterForm('GEN025','530') >" + sCap_51_136 + "</a>";

        // Remove
        sVal += "|&nbsp;" + sCap_00_19 + "&nbsp;";
    }
    InspectionReportEntry_ItemMeasurement_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionReportEntry_ItemMeasurement_SetIndex(iNewIndex) {
    if (iNewIndex == InspectionReportEntry_ItemMeasurement_ListIndex) return;
    InspectionReportEntry_ItemMeasurement_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionReportEntry_ItemMeasurement, iNewIndex, InspectionReportEntry_ItemMeasurement_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionReportEntry_ItemMeasurement_putHeading(sHeading) {
    if (tblInspectionReportEntry_ItemMeasurement == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblInspectionReportEntry_ItemMeasurement.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionReportEntry_ItemMeasurement.insertRow(InspectionReportEntry_ItemMeasurement_Records);
        InspectionReportEntry_ItemMeasurement_Records++;
    }
    InspectionReportEntry_ItemMeasurement_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    InspectionReportEntry_ItemMeasurement_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        if (i == 2 || i == 3) objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "60%" : ((i == 4) ? "30%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i == 1) ? 0 : 1), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionReportEntry_ItemMeasurement_addItem(sText, sItemData) {
    if (tblInspectionReportEntry_ItemMeasurement == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    aCells = sText.split("|"); 	//-- split multiple columns --//

    InspectionReportEntry_ItemMeasurement_Cols = 6;
    iRow = InspectionReportEntry_ItemMeasurement_Records;
    objRow = tblInspectionReportEntry_ItemMeasurement.insertRow(iRow);
    InspectionReportEntry_ItemMeasurement_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < InspectionReportEntry_ItemMeasurement_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionReportEntry_ItemMeasurement_Heading_Rows + 1) + ".&nbsp;</span>"
                        + "<input type='hidden' id='hdInspectionReportEntry_ItemMeasurement_ID_" + iRow + "' name='hdInspectionReportEntry_ItemMeasurement_ID_" + iRow + "' value='" + sItemData + "' />";
                break;

            case 1:  // Description
                objCell.colSpan = "2";
                sHTML = "<input type=text name='txtInspectionReportEntry_ItemMeasurement_Descr_" + iRow + "' id='txtInspectionReportEntry_ItemMeasurement_Descr_" + iRow + "' "
                    + ((InspectionReportEntry_ItemMeasurement_Mode > 0) ? "" : " readonly ") + " value='" + aCells[0] + "' class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:100%;' />";
                break;

            case 2:  // Sample Size
                sVal = ((InspectionReportEntry_ItemMeasurement_FeedSize > 0) ? "onchange=jInspectionReportEntry_ItemMeasurement_ChangeSampleSize(" + iRow + ");" : "");
                sHTML = BuildComboString("cboInspectionReportEntry_ItemMeasurement_SampleSize_" + iRow + "", InspectionReportEntry_ItemMeasurement_ArrSmplSize, aCells[1], InspectionReportEntry_ItemMeasurement_Mode, '120px', true, sVal, "txtInspectionReportEntry_ItemMeasurement_SampleSize_" + iRow + "", aCells[2], (InspectionReportEntry_ItemMeasurement_FeedSize > 0));
                break;

            case 3:  // Finding
                sHTML = "<input type=text name='txtInspectionReportEntry_ItemMeasurement_Finding_" + iRow + "' id='txtInspectionReportEntry_ItemMeasurement_Finding_" + iRow + "'  "
                    + ((InspectionReportEntry_ItemMeasurement_Mode > 0) ? "" : " readonly ") + "  value='" + aCells[3] + "' class='InputNoBorder XXSmall' style='BACKGROUND-COLOR: transparent; TEXT-ALIGN: left; Width:100%; ' />"
                break;

            case 4:  // Result
                sHTML = BuildComboString("cboInspectionReportEntry_ItemMeasurement_Result_" + iRow + "", InspectionReportEntry_ItemMeasurement_ArrInspResult, aCells[4], InspectionReportEntry_ItemMeasurement_Mode, '120px', true);
                break;
                
            case 5: // Remove
                sHTML = "<input type='checkbox' id='chkInspectionReportEntry_ItemMeasurement_Remove_" + iRow + "' name='chkInspectionReportEntry_ItemMeasurement_Remove_" + iRow + "' value='1' "
			            + " " + ((InspectionReportEntry_ItemMeasurement_Mode > 0) ? "" : " disabled ") + " " + ((getInteger(aCells[5]) > 0) ? "checked" : "") + " />";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1) ? "60%" : ((i == 3) ? "30%" : "1%"));
        sAlign = ((i == 0) ? "right" : ((i == 1) || (i == 3) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "InspectionReportEntry_ItemMeasurement_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    InspectionReportEntry_ItemMeasurement_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionReportEntry_ItemMeasurement_AddNewRow(iCalledFrom) {
    var oTxt, iRow, objCbo, objCbo1;
    // --- Insert Row ----------------------
    InspectionReportEntry_ItemMeasurement_addItem('|' + InspectionReportEntry_ItemMeasurement_DefaultSampleSizeID + '|0|||0', 'New' + InspectionReportEntry_ItemMeasurement_Records);
    iRow = (getInteger(InspectionReportEntry_ItemMeasurement_Records) - 1);
    if (iRow > 1) {
        SetValueByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + iRow + '', '', GetValueByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + (iRow - 1) + '', ''));
        SetValueByID('txtInspectionReportEntry_ItemMeasurement_SampleSize_' + iRow + '', '', GetValueByID('txtInspectionReportEntry_ItemMeasurement_SampleSize_' + (iRow - 1) + '', ''));
        SetValueByID('txtInspectionReportEntry_ItemMeasurement_Finding_' + iRow + '', '', GetValueByID('txtInspectionReportEntry_ItemMeasurement_Finding_' + (iRow - 1) + '', ''));
        SetValueByID('cboInspectionReportEntry_ItemMeasurement_Result_' + iRow + '', '', GetValueByID('cboInspectionReportEntry_ItemMeasurement_Result_' + (iRow - 1) + '', ''));

        objCbo = GetObjectByID('cboInspectionReportEntry_ItemMeasurement_SampleSize_' + iRow + '');
        objCbo1 = GetObjectByID('cboInspectionReportEntry_ItemMeasurement_SampleSize_' + (iRow - 1) + '');
        if (objCbo != null && objCbo1 != null) {
            objCbo.selectedIndex = objCbo1.selectedIndex;
            jInspectionReportEntry_ItemMeasurement_ChangeSampleSize(iRow);
        }
    }
    else if (sInspectionReportEntry_DefaultInspResultID != null && sInspectionReportEntry_DefaultInspResultID != undefined) {
        SetValueByID('cboInspectionReportEntry_ItemMeasurement_Result_' + iRow + '', '', sInspectionReportEntry_DefaultInspResultID);
    }

    // --- Focus on New Row ----------------
    InspectionReportEntry_ItemMeasurement_SetIndex(InspectionReportEntry_ItemMeasurement_Records);
    if(iCalledFrom > 0)
        SetAttributeByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + (getInteger(InspectionReportEntry_ItemMeasurement_Records) - 1), '', 'focus','');
}

 function jInspectionReportEntry_ItemMeasurement_ChangeSampleSize(jIdx) { 
        var objCboSampleSize, objTextSampleSize;
        objCboSampleSize = GetObjectByID('cboInspectionReportEntry_ItemMeasurement_SampleSize_' + jIdx);
        objTextSampleSize = GetObjectByID('txtInspectionReportEntry_ItemMeasurement_SampleSize_' + jIdx); 
        if(objCboSampleSize == null) return; 
      
        if(objTextSampleSize != null) { 
            if (objCboSampleSize.options[objCboSampleSize.selectedIndex].text == 'Other') { 
                objTextSampleSize.style.display = ''; 
            } 
            else { objTextSampleSize.style.display = 'none'; }
        }
   // SetComboBoxByID('cboInspectionReportEntry_ItemMeasurement_SampleSize_' + jIdx, 'hdInspectionReportEntry_ItemMeasurement_SampleSize_' + jIdx, '');
}

function InspectionReportEntry_ItemMeasurement_Save() {
    var i, sSaveStr = '', sAllKeys = '', sKey = '';

    for (i = InspectionReportEntry_ItemMeasurement_Heading_Rows; i < InspectionReportEntry_ItemMeasurement_Records; i++) {
        
        // Check Duplicacy
        if (!GetValueByID('chkInspectionReportEntry_ItemMeasurement_Remove_' + i, 'chk')) {
            sKey = '|' + GetValueByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + i).toLowerCase() + '|';
            if (sAllKeys.indexOf(sKey) >= 0) {
                InspectionReportEntry_ItemMeasurement_SetIndex(i);
                alert(GetValueByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + i) + " " + sCap_51_281);
                return false;
            }
            sAllKeys += sKey;
        }

        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdInspectionReportEntry_ItemMeasurement_ID_' + i)
            + '|' + GetValueByID('txtInspectionReportEntry_ItemMeasurement_Descr_' + i)
            + '|' + GetValueByID('cboInspectionReportEntry_ItemMeasurement_SampleSize_' + i)
            + '|' + GetValueByID('txtInspectionReportEntry_ItemMeasurement_SampleSize_' + i)
            + '|' + GetValueByID('txtInspectionReportEntry_ItemMeasurement_Finding_' + i)
            + '|' + GetValueByID('cboInspectionReportEntry_ItemMeasurement_Result_' + i)
            + '|' + (GetValueByID('chkInspectionReportEntry_ItemMeasurement_Remove_' + i, 'chk') ? 0 : 1);
    }

    SetValueByID('hdInspectionReportEntry_ItemMeasurement_Save', '', sSaveStr);
    return true;
}
// ================================================================================================
