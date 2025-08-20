// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityIssue_PO = null;
var QualityIssue_PO_Cols = 0;
var QualityIssue_PO_Heading_Rows = 0;
var QualityIssue_PO_Records = 0;

var QualityIssue_PO_ListIndex = -1;
var QualityIssue_PO_Mode = 0;
var QualityIssue_PO_Status = 0;
var QualityIssue_PO_QIHdrID = '';
var QualityIssue_PO_CustomerID = '';
var QualityIssue_PO_VendorID = '';
function QualityIssue_PO_setVars(iMode, iScreenType, iStatus, sQIHdrID, sCustomerID, sVendorID) {
    var sVal;

    tblQualityIssue_PO = GetObjectByID('QualityIssue_PO_Table');
    QualityIssue_PO_Mode = iMode;
    QualityIssue_PO_Status = iStatus;
    QualityIssue_PO_QIHdrID = sQIHdrID;
    QualityIssue_PO_CustomerID = sCustomerID;
    QualityIssue_PO_VendorID = sVendorID;

    QualityIssue_PO_Cols = 4;

    // ------- Put Heading ---------------------------------------------
    // QualityIssue_PO_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityIssue_PO_SetIndex(iNewIndex) {
    if (iNewIndex == QualityIssue_PO_ListIndex) return;
    QualityIssue_PO_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityIssue_PO, iNewIndex, QualityIssue_PO_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityIssue_PO_putHeading(sHeading) {
    if (tblQualityIssue_PO == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblQualityIssue_PO.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityIssue_PO.insertRow(QualityIssue_PO_Records);
        QualityIssue_PO_Records++;
    }
    QualityIssue_PO_Heading_Rows++;

    aCells = sHeading.split("|");
    QualityIssue_PO_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "30%" : ((i == 3) ? "20%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function QualityIssue_PO_addItem(sRowID, sPOID, sPONo, dPODt, iSelected) {
    if (tblQualityIssue_PO == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    
    iRow = QualityIssue_PO_Records;
    objRow = tblQualityIssue_PO.insertRow(iRow);
    QualityIssue_PO_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < QualityIssue_PO_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - QualityIssue_PO_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdQualityIssue_PO_PONo_" + iRow + "' name='hdQualityIssue_PO_PONo_" + iRow + "' value='" + sPONo + "' />"
		            + "<input type='hidden' id='hdQualityIssue_PO_PORowID_" + iRow + "' name='hdQualityIssue_PO_PORowID_" + iRow + "' value='" + sPOID + "' />"
                    + "<input type='hidden' id='hdQualityIssue_PO_PODt_" + iRow + "' name='hdQualityIssue_PO_PODt_" + iRow + "' value='" + dPODt + "' />"
            		+ "<input type='hidden' id='hdQualityIssue_PO_ID_" + iRow + "' name='hdQualityIssue_PO_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;
                
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkQualityIssue_PO_Include_" + iRow + "' name='chkQualityIssue_PO_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (QualityIssue_PO_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // PO No
                sHTML = "<a class='questions' href=javascript:jsCallMasterForm('BPO','" + sPOID + "','301015000') >" + sPONo + "</a>";
                break;

		    case 3:             // Date
                sHTML = "<a class='questions' href=javascript:jsCallMasterForm('BPO','" + sPOID + "','301015000') >" + dPODt + "</a>";
		        break;

		    default: 		    // Any column
		        continue;
		        break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "30%" : ((i == 3) ? "20%" : "1%"));
        sAlign = ((i == 0) ? "right" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "QualityIssue_PO_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (QualityIssue_PO_Mode > 0 && QualityIssue_PO_Records > QualityIssue_PO_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkQualityIssue_PO_IncludeAll', 'chk', 'visibility', sVal);
    QualityIssue_PO_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function QualityIssue_PO_OpenHelp(iFilter) {
    var sSearchOn = '', sPOItemHdrIDs = '';

    sSearchOn = " POHdr.CustomerID='" + QualityIssue_PO_CustomerID + "'";
    sSearchOn += " And POHdr.VendorID='" + QualityIssue_PO_VendorID + "'";

    if (iFilter > 0) {
        sPOItemHdrIDs = QualityIssue_ItemRef_SelectedItemRefString();
        if (!IsBlank(sPOItemHdrIDs)) {
            sSearchOn += " AND POHdr.pRowID IN ( SELECT POItemHdr.POID FROM POItemRef ref INNER JOIN POItemHdr ON POItemHdr.pRowID = ref.POItemHdrID WHERE ref.CustomerID = POHdr.CustomerID AND ref.VendorID = POHdr.VendorID AND ref.ItemRef IN (SELECT ref1.ItemRef FROM [POItemRef] ref1 WHERE ref1.POItemHdrID IN (" + sPOItemHdrIDs + ") AND ref1.CustomerID = ref.CustomerID AND ref1.VendorID = ref.VendorID)) ";
        }
    }
    jsOpenHelp("642", "hdQualityIssue_PO_AddRowDs", "hdQualityIssue_PO_AddRowID", "btnQualityIssue_PO_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
 function QualityIssue_PO_HelpSelected()
   {
    var i, arr, sReturnIDs, sPONo, dPODt = '';
    sPONo = GetValueByID('hdQualityIssue_PO_AddRowDs');
    sReturnIDs = GetValueByID('hdQualityIssue_PO_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdQualityIssue_PO_AddRowID', '', ''); SetValueByID('hdQualityIssue_PO_AddRowDs', '', '');
            
    arr = sReturnIDs.split("|");
    sPORowID = allTrim(arr[0]);
    if (IsBlank(sPORowID)) return;
    // --- Check If Duplicate --------------------------------------------
    for (i = QualityIssue_PO_Heading_Rows; i < QualityIssue_PO_Records; i++) {
        if (allTrim(GetValueByID('hdQualityIssue_PO_PORowID_' + i, "")) == sPORowID)
            {
                QualityIssue_PO_SetIndex(i);
                SetValueByID('chkQualityIssue_PO_Include_' + i, 'chk', true);
                return false;
            }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (arr.length > 1 && !IsBlank(arr[1])) dPODt = ConvertDate2String(StringToDateV5(arr[1], 1));
    QualityIssue_PO_addItem('New' + QualityIssue_PO_Records, sPORowID, sPONo, dPODt, 1);
    // -------------------------------------------------------------------

}
 // --------------------------------------------------------------------------------------

 // --- Save -----------------------------------------------------------------------------
function QualityIssue_PO_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdQualityIssue_PO_SaveDtl', '', '');

    for (i = QualityIssue_PO_Heading_Rows; i < QualityIssue_PO_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') 
            + GetValueByID('hdQualityIssue_PO_ID_' + i)
            + '|' + GetValueByID('hdQualityIssue_PO_PORowID_' + i)
            + '|' + GetValueByID('hdQualityIssue_PO_PONo_' + i)
            + '|' + GetValueByID('txtQualityIssue_PO_PODate_' + i)
            + '|' + (GetValueByID('chkQualityIssue_PO_Include_' + i, 'nchk'));
    }
    SetValueByID('hdQualityIssue_PO_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// ================================================================================================