// ============= Constants ========================================================================
//------ Constants ------//
var tblInspectionLevel = null;
var InspectionLevel_Cols = 0;
var InspectionLevel_Heading_Rows = 0;
var InspectionLevel_Records = 0;
var InspectionLevel_ComboList = 0;

var InspectionLevel_ListIndex = -1;
var InspectionLevel_Mode = 0;

function InspectionLevel_setVars(iMode, iScreenType, sComboList) {
    var sVal, sHelpAnchor = '';

    InspectionLevel_Mode = iMode;
    InspectionLevel_ComboList = sComboList;

    tblInspectionLevel = GetObjectByID('InspectionLevel_Table');

    // ------- Put Heading ---------------------------------------------
   
    sVal = "Sr.<br />No."
           + ((iMode > 0) ? "|<a class='AncHomePage' href=javascript:InspectionLevel_AddCriteria()>Add<br />Batch</a>" : "|Batch<br />Size")
           + "|<a class='AncHomePage' href=javascript:jsCallMasterForm('320') >Sample<br />Size Code</a>"
           + "|Remove";

    InspectionLevel_putHeading(sVal);
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function InspectionLevel_SetIndex(iNewIndex) {
    if (iNewIndex >= InspectionLevel_Records) return;
    if (iNewIndex == InspectionLevel_ListIndex) return;
    InspectionLevel_ListIndex = iNewIndex;
    jsTableSelectRow(tblInspectionLevel, iNewIndex, InspectionLevel_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function InspectionLevel_putHeading(sHeading) {
if (tblInspectionLevel == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblInspectionLevel.rows[0];
    if (objRow == undefined) {
        objRow = tblInspectionLevel.insertRow(InspectionLevel_Records);
        InspectionLevel_Records++;
    }
    InspectionLevel_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    InspectionLevel_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 1 || i== 2) ? "49%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small","center", "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function InspectionLevel_addItem(sPRowID,sBatchSize,sSampleCode,sSignDescr,iRemoveFlag) {
    if (tblInspectionLevel == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sHelpAnchor;

    iRow = InspectionLevel_Records;
    objRow = tblInspectionLevel.insertRow(iRow);
    InspectionLevel_Records++;
    InspectionLevel_Cols = 4;
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID))
        sPRowID = "New " + (iRow - InspectionLevel_Heading_Rows);

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < InspectionLevel_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - InspectionLevel_Heading_Rows + 1) + ".&nbsp;</span>"
                 + "<input type='hidden' id='hdInspectionLevel_CpRowID_" + iRow + "' name='hdInspectionLevel_CpRowID_" + iRow + "' value='" + sPRowID + "' />";
                break;
            case 1:
                sHTML = "<input type='text' id='txtInspectionLevel_Sign_" + iRow + "' name='txtInspectionLevel_Sign_" + iRow + "' readonly class='InputNoBorder questext2' style='width:20px; text-align:right; background-color: transparent;' value='" + sSignDescr + "' />"
                      + "<input type='text' id='txtInspectionLevel_Marks_" + iRow + "' name='txtInspectionLevel_Marks_" + iRow + "' maxlength='10'  value='" + sBatchSize + "' " + ((InspectionLevel_Mode == 0) ? " readOnly " : "") + " class='InputNoBorder questext2' style='width:60px; text-align:right; background-color: transparent;' onchange='InspectionLevel_checkMarks(" + (iRow) + ")' />";
                break;
            case 2:
                sHTML = jsBuildComboString('cboInspectionLevel_Inspection_' + (iRow) , InspectionLevel_ComboList, sSampleCode, InspectionLevel_Mode, "80%", true, '');
                break;
            case 3:
                sHTML = "<input type='checkbox' id='ChkInspectionLevel_CriteriaRem_" + iRow + "' name='ChkInspectionLevel_CriteriaRem_"+ iRow +"' style='width: 10px;'" + ((InspectionLevel_Mode == 0) ? " disabled " : "") + " " + ((iRemoveFlag == "1") ? " checked " : "") + " value='" + sPRowID + "') />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 1 || i == 2) ? "49%" : "1%");
        sAlign = ((i == 0 ) ? "right" : "center");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "InspectionLevel_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function InspectionLevel_Save() {
    var i, strCriteriaDetail = '', strAllBatchString = '', strBatchString = '';
    for (i = InspectionLevel_Heading_Rows; i < InspectionLevel_Records; i++) {

        strBatchString = '|' + GetValueByID('txtInspectionLevel_Sign_' + (i)) + GetValueByID('txtInspectionLevel_Marks_' + (i)) + '|';
        if (strAllBatchString.indexOf(strBatchString) >= 0) {
            alert('The Batch size ' + GetValueByID('txtInspectionLevel_Marks_' + (i)) + ' is duplicate\n\nPlease verify & fix.');
            SetAttributeByID('txtInspectionLevel_Marks_' + (InspectionLevel_ListIndex - 1), '', 'select');
            return false;
        }
        strAllBatchString += strBatchString;
        strCriteriaDetail = strCriteriaDetail + ((strCriteriaDetail == '') ? "" : "~")
		    + GetValueByID('hdInspectionLevel_CpRowID_' + (i))
			+ '|' + GetValueByID('txtInspectionLevel_Sign_' + (i))
			+ '|' + GetValueByID('txtInspectionLevel_Marks_' + (i))
			+ '|' + GetValueByID('cboInspectionLevel_Inspection_' + (i))
			+ '|' + GetValueByID('ChkInspectionLevel_CriteriaRem_' + (i),'nchk'); 
    }
    SetValueByID('hdCriteriaDetail', '', strCriteriaDetail);
    return true; 	
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function InspectionLevel_AddCriteria() {
    sVal = GetValueByID('cboInspectionLevel_Inspection_' + (InspectionLevel_Records - 1));
    InspectionLevel_addItem('', '', sVal, '', 0);

    InspectionLevel_CheckCriteria();

    // --- Focus on New Row ----------------
    InspectionLevel_SetIndex(InspectionLevel_Records - 2);
    SetAttributeByID('txtInspectionLevel_Marks_' + (InspectionLevel_Records - 2), '', 'select', '');

}

function InspectionLevel_checkMarks(jIdx) {
    SetValueByID('txtInspectionLevel_Marks_' + (jIdx), '', getInteger(GetValueByID('txtInspectionLevel_Marks_' + (jIdx))));
    InspectionLevel_CheckCriteria();
}

function InspectionLevel_CheckCriteria() {
    var i;
    for (i = InspectionLevel_Heading_Rows; i < InspectionLevel_Records; i++) {
        SetValueByID('txtInspectionLevel_Sign_' + (i), '', ((i == InspectionLevel_Records - 1) ? ">" : "<="));
        SetAttributeByID('txtInspectionLevel_Marks_' + (i), '', 'disabled', ((i == InspectionLevel_Records - 1 || InspectionLevel_Mode == 0) ? true : false));
    }
    i = getInteger(GetValueByID('txtInspectionLevel_Marks_' + (InspectionLevel_Records - 2)));
    SetValueByID('txtInspectionLevel_Marks_' + (InspectionLevel_Records - 1), '', i);
}
// ================================================================================================
