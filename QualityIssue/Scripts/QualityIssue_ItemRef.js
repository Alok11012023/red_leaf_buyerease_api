// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityIssue_ItemRef = null;
var QualityIssue_ItemRef_Cols = 0;
var QualityIssue_ItemRef_Heading_Rows = 0;
var QualityIssue_ItemRef_Records = 0;

var QualityIssue_ItemRef_ListIndex = -1;
var QualityIssue_ItemRef_Mode = 0;
var QualityIssue_ItemRef_Status = 0;
var QualityIssue_ItemRef_QIHdrID = '';
var QualityIssue_ItemRef_CustomerID = '';
var QualityIssue_ItemRef_VendorID = '';

function QualityIssue_ItemRef_setVars(iMode, iScreenType, iStatus, sQIHdrID, sCustomerID, sVendorID) {
    var sVal, sHelpAnchor;

    tblQualityIssue_ItemRef = GetObjectByID('QualityIssue_ItemRef_Table');
    QualityIssue_ItemRef_Mode = iMode;
    QualityIssue_ItemRef_Status = iStatus;
    QualityIssue_ItemRef_QIHdrID = sQIHdrID;
    QualityIssue_ItemRef_CustomerID = sCustomerID;
    QualityIssue_ItemRef_VendorID = sVendorID;
    
    QualityIssue_ItemRef_Cols = 4;

    // ------- Put Heading ---------------------------------------------
   // QualityIssue_ItemRef_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityIssue_ItemRef_SetIndex(iNewIndex) {
    if (iNewIndex == QualityIssue_ItemRef_ListIndex) return;
    QualityIssue_ItemRef_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityIssue_ItemRef, iNewIndex, QualityIssue_ItemRef_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityIssue_ItemRef_putHeading(sHeading) {
    if (tblQualityIssue_ItemRef == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblQualityIssue_ItemRef.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityIssue_ItemRef.insertRow(QualityIssue_ItemRef_Records);
        QualityIssue_ItemRef_Records++;
    }
    QualityIssue_ItemRef_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "80%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}


function QualityIssue_ItemRef_addItem(sRowID, sItemRef, sPOItemHdrID, iIsRepeat, iSelected) {
    if (tblQualityIssue_ItemRef == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sShowNoShow;

    iRow = QualityIssue_ItemRef_Records;
    objRow = tblQualityIssue_ItemRef.insertRow(iRow);
    QualityIssue_ItemRef_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < QualityIssue_ItemRef_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - QualityIssue_ItemRef_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdQualityIssue_ItemRef_ItemRef_" + iRow + "' name='hdQualityIssue_ItemRef_ItemRef_" + iRow + "' value='" + sItemRef + "' />"
                    + "<input type='hidden' id='hdQualityIssue_ItemRef_POItemHdrID_" + iRow + "' name='hdQualityIssue_ItemRef_POItemHdrID_" + iRow + "' value='" + sPOItemHdrID + "' />"
            		+ "<input type='hidden' id='hdQualityIssue_ItemRef_RowID_" + iRow + "' name='hdQualityIssue_ItemRef_RowID_" + iRow + "' value='" + sRowID + "'  />"
                    + "<input type='hidden' id='hdQualityIssue_ItemRef_IsRepeat_" + iRow + "' name='hdQualityIssue_ItemRef_IsRepeat_" + iRow + "' value='" + iIsRepeat + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkQualityIssue_ItemRef_Include_" + iRow + "' name='chkQualityIssue_ItemRef_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (QualityIssue_ItemRef_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // Item Ref
                sHTML = "";
                if (QualityIssue_ItemRef_Mode > 0) {
                    sHTML += "<a id='ancQualityIssue_ItemRef_" + iRow + "' name='ancQualityIssue_ItemRef_" + iRow + "' class='questext' "
                    + " href=javascript:SetCheckBoxByID('chkQualityIssue_ItemRef_Include_" + iRow + "','',true) >";
                }
                sHTML += sItemRef + "</a>&nbsp;";
                break;

            case 3:            // Issue Type
                sHTML = "";
                if (QualityIssue_ItemRef_Mode > 0) {
                    sHTML += "<a id='ancQualityIssue_ItemRef_IsRepeat_" + iRow + "' name='ancQualityIssue_ItemRef_IsRepeat_" + iRow + "' class='questext' "
                        + " href='javascript:QualityIssue_IsRepeatChanged(" + iRow + ")' " + (QualityIssue_ItemRef_Mode > 0 ? "" : " disabled ") + " >";
                }
                sHTML += (iIsRepeat > 0 ? "Repeat" : "New") + "</a>&nbsp;";
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "80%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 1 || i == 3) ? "center" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "QualityIssue_ItemRef_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (QualityIssue_ItemRef_Mode > 0 && QualityIssue_ItemRef_Records > QualityIssue_ItemRef_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkQualityIssue_ItemRef_IncludeAll', 'chk', 'visibility', sVal);
    QualityIssue_ItemRef_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function QualityIssue_ItemRef_OpenHelp() {
    var sSearchOn = '';
    sSearchOn = " q.CustomerID='" + QualityIssue_ItemRef_CustomerID + "'";
    sSearchOn += " And q.VendorID='" + QualityIssue_ItemRef_VendorID + "'";

    jsOpenHelp("643", "hdQualityIssue_ItemRef_AddRowDs", "hdQualityIssue_ItemRef_AddRowID", "btnQualityIssue_ItemRef_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
function QualityIssue_ItemRef_HelpSelected() {
    var i, sItemRef, sPOItemHdrID = "", sRtnVal, iIsRepeat = 0;
    var sDeptID = "";

    sItemRef = GetValueByID('hdQualityIssue_ItemRef_AddRowDs');
    sPOItemHdrID = GetValueByID('hdQualityIssue_ItemRef_AddRowID');
    SetValueByID('hdQualityIssue_ItemRef_AddRowID', '', ''); SetValueByID('hdQualityIssue_ItemRef_AddRowDs', '', '');
    if (IsBlank(sPOItemHdrID)) return;

    // --- Check If Duplicate --------------------------------------------
    for (i = QualityIssue_ItemRef_Heading_Rows; i < QualityIssue_ItemRef_Records; i++) {
        if ((allTrim(GetValueByID("hdQualityIssue_ItemRef_POItemHdrID_" + i, "")) == allTrim(sPOItemHdrID))) {
            QualityIssue_ItemRef_SetIndex(i);
            SetValueByID('chkQualityIssue_ItemRef_Include_' + i, 'chk', true);
            return false;
        }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------

    // --- Get Issue Type -----------------------------------------------
    sDeptID = GetValueByID('cboDepartment', '');
    sRtnVal = QualityIssueEntry.ItemDetails_IsItemRepeat(QualityIssue_ItemRef_CustomerID, sDeptID, QualityIssue_ItemRef_VendorID, sPOItemHdrID, QualityIssue_ItemRef_QIHdrID).value;
    if (sRtnVal == null) iIsRepeat = getNumeric(sRtnVal);
    // ------------------------------------------------------------------

    QualityIssue_ItemRef_addItem('New' + QualityIssue_ItemRef_Records, sItemRef, sPOItemHdrID, iIsRepeat, 1);
    // -------------------------------------------------------------------

}
// --------------------------------------------------------------------------------------

// --- Issue Type Change ----------------------------------------------------------------
function QualityIssue_IsRepeatChanged(iRow) {
    var iIsRepeat;
    iIsRepeat = getNumeric(GetValueByID('hdQualityIssue_ItemRef_IsRepeat_' + iRow));
    iIsRepeat = ((iIsRepeat > 0) ? 0 : 1);

    SetValueByID('hdQualityIssue_ItemRef_IsRepeat_' + iRow, '', iIsRepeat);
    SetValueByID('ancQualityIssue_ItemRef_IsRepeat_' + iRow, 'html', (iIsRepeat > 0 ? "Repeat" : "New"));
}
// --------------------------------------------------------------------------------------

// --- Save -----------------------------------------------------------------------------
function QualityIssue_ItemRef_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdQualityIssue_ItemRef_SaveDtl', '', '');

    for (i = QualityIssue_ItemRef_Heading_Rows; i < QualityIssue_ItemRef_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdQualityIssue_ItemRef_RowID_' + i)
            + '|' + GetValueByID('hdQualityIssue_ItemRef_ItemRef_' + i)
            + '|' + GetValueByID('hdQualityIssue_ItemRef_POItemHdrID_' + i)
            + '|' + GetValueByID('hdQualityIssue_ItemRef_IsRepeat_' + i)
            + '|' + GetValueByID('chkQualityIssue_ItemRef_Include_' + i, 'nchk');
    }
    SetValueByID('hdQualityIssue_ItemRef_SaveDtl', '', sSaveStr);

    return true;
}
// --------------------------------------------------------------------------------------

// --- Build Customer Item Ref String ---------------------------------------------------
function QualityIssue_ItemRef_SelectedItemRefString() {
    var i, strItemDetail = '';

    for (i = QualityIssue_ItemRef_Heading_Rows; i < QualityIssue_ItemRef_Records; i++) {
        if (GetValueByID('chkQualityIssue_ItemRef_Include_' + i, 'chk')) {
            strItemDetail += ((strItemDetail == '') ? "" : ",")
                        + "'" + allTrim(GetValueByID('hdQualityIssue_ItemRef_POItemHdrID_' + i)) + "'";
        }
    }

    return strItemDetail;
}
// --------------------------------------------------------------------------------------
// ================================================================================================