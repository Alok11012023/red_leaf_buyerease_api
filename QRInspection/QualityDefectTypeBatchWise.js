// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityDefectTypeBatchWise = null;
var QualityDefectTypeBatchWise_Cols = 0;
var QualityDefectTypeBatchWise_Heading_Rows = 0;
var QualityDefectTypeBatchWise_Records = 0;

var QualityDefectTypeBatchWise_ListIndex = -1;
var QualityDefectTypeBatchWise_Mode = 0;

function QualityDefectTypeBatchWise_setVars(iMode, iScreenType) {
    var sVal, sHelpAnchor = '';

    QualityDefectTypeBatchWise_Mode = iMode;

    tblQualityDefectTypeBatchWise = GetObjectByID('QualityDefectTypeBatchWise_Table');

    // ------- Put Heading ---------------------------------------------
    sVal = "Sr.|Products|Remove";
    QualityDefectTypeBatchWise_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityDefectTypeBatchWise_SetIndex(iNewIndex) {
    if (iNewIndex >= QualityDefectTypeBatchWise_Records) return;
    if (iNewIndex == QualityDefectTypeBatchWise_ListIndex) return;
    QualityDefectTypeBatchWise_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityDefectTypeBatchWise, iNewIndex, QualityDefectTypeBatchWise_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityDefectTypeBatchWise_putHeading(sHeading) {
if (tblQualityDefectTypeBatchWise == null) return;

    var i, iWidth, objRow, objCell, aCells;

    objRow = tblQualityDefectTypeBatchWise.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityDefectTypeBatchWise.insertRow(QualityDefectTypeBatchWise_Records);
        QualityDefectTypeBatchWise_Records++;
    }
    QualityDefectTypeBatchWise_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    QualityDefectTypeBatchWise_Cols = aCells.length+2;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        if (i == 1) objCell.colSpan = "2";
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
        objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "90%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", ((i == 1) ? "center" : "right"), "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function QualityDefectTypeBatchWise_addItem(sPRowID, sCategory, sSubCategory, sProduct, sCategoryID, sSubCategoryID, sProductID, iRecEnable, iRemoveFlag) {
if (tblQualityDefectTypeBatchWise == null) return;

    var i, iRow, sVal, sHTML, sAlign, iWidth, objRow, objCell;


    iRow = QualityDefectTypeBatchWise_Records;
    objRow = tblQualityDefectTypeBatchWise.insertRow(iRow);
    QualityDefectTypeBatchWise_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sPRowID == undefined || sPRowID == null || IsBlank(sPRowID))
        sPRowID = "New " + (iRow - QualityDefectTypeBatchWise_Heading_Rows);

    for (i = 0; i < QualityDefectTypeBatchWise_Cols - 1; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - QualityDefectTypeBatchWise_Heading_Rows + 1) + ".&nbsp;</span>"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_pRowID_" + iRow + "' name='hdQualityDefectTypeBatchWise_pRowID_" + iRow + "' value='" + sPRowID + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_CategoryDs_" + iRow + "' name='hdQualityDefectTypeBatchWise_CategoryDs_" + iRow + "' value='" + sCategory + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_SubCategoryDs_" + iRow + "' name='hdQualityDefectTypeBatchWise_SubCategoryDs_" + iRow + "' value='" + sSubCategory + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_ProductDs_" + iRow + "' name='hdQualityDefectTypeBatchWise_ProductDs_" + iRow + "' value='" + sProduct + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_CategoryID_" + iRow + "' name='hdQualityDefectTypeBatchWise_CategoryID_" + iRow + "' value='" + sCategoryID + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_SubCategoryID_" + iRow + "' name='hdQualityDefectTypeBatchWise_SubCategoryID_" + iRow + "' value='" + sSubCategoryID + "' />"
                        + "<input type='hidden' id='hdQualityDefectTypeBatchWise_ProductID_" + iRow + "' name='hdQualityDefectTypeBatchWise_ProductID_" + iRow + "' value='" + sProductID + "' />"; 
                 break;

            case 1:  // 
                sHTML = "<input type='checkbox' id='ChkQualityDefectTypeBatchWise_Active_" + iRow + "' name='ChkQualityDefectTypeBatchWise_Active_" + iRow + "' style=width: 10px " + ((QualityDefectTypeBatchWise_Mode == 0) ? " disabled " : "") + " " + ((iRecEnable == "1") ? " checked " : "") + " value='" + sPRowID + "') />";
                break;
            case 2: //

                sVal = sCategory;
                sVal += ((sVal != '' && sSubCategory != '') ? ' -> ' : '') + sSubCategory;
                sVal += ((sVal != '' && sProduct != '') ? ' -> ' : '') + sProduct;
                sHTML = "<span class='questext2'>" + sVal + "</span>";
                break;
            case 3: //
                sHTML = "<input type='checkbox' id='ChkQualityDefectTypeBatchWise_ProductRem_" + iRow + "' name='ChkQualityDefectTypeBatchWise_ProductRem_" + iRow + "' " + ((QualityDefectTypeBatchWise_Mode == 0) ? " disabled " : "") + " " + ((iRemoveFlag == "1") ? " checked " : "") + " value='" + sPRowID + "' />";
                break;
            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "90%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 1 || i == 3) ? "center" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "QualityDefectTypeBatchWise_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Save =============================================================================
function QualityDefectTypeBatchWise_Save() {
    var i, strDetail = '';
    for (i = QualityDefectTypeBatchWise_Heading_Rows; i < QualityDefectTypeBatchWise_Records; i++) {
        strDetail = strDetail + ((strDetail == '') ? "" : "~") +
				    GetValueByID('hdQualityDefectTypeBatchWise_pRowID_'+ (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_CategoryDs_' + (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_SubCategoryDs_' + (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_ProductDs_' + (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_CategoryID_' + (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_SubCategoryID_' + (i)) +
			        '|' + GetValueByID('hdQualityDefectTypeBatchWise_ProductID_' + (i)) +
                    '|' + GetValueByID('ChkQualityDefectTypeBatchWise_Active_' + (i),'nchk') + 
                    '|' + GetValueByID('ChkQualityDefectTypeBatchWise_ProductRem_' + (i), 'nchk'); 
    }

    SetValueByID('hdSaveDetail','',strDetail);
    return true; 	
}
// ================================================================================================

// ============= Form Functionality ===============================================================

function QualityDefectTypeBatchWise_HelpSelected() {
    var i, oTxt, strIDs, strDSs, arrHelp, arrDesc, arrID;

    strDSs = GetValueByID('hdQualityDefectTypeBatchWise_AddRowDs');
    strIDs = GetValueByID('hdQualityDefectTypeBatchWise_AddRowID');
    if (IsBlank(strIDs)) return;

    SetValueByID('hdQualityDefectTypeBatchWise_AddRowID', '', ''); SetValueByID('hdQualityDefectTypeBatchWise_AddRowDs', '', '');

    arrHelp = strIDs.split('~');
    if (arrHelp.length < 2) return;
    arrDesc = arrHelp[0].split('|')
    arrID = arrHelp[1].split('|');
    if (arrID.length < 3) return;

    // --- Check If Duplicate --------------
    for (i = QualityDefectTypeBatchWise_Heading_Rows; i < QualityDefectTypeBatchWise_Records; i++) {

        // Validate Duplicacy
        // if (GetValueByID('hdQualityDefectTypeBatchWise_ProductID_' + i) == jProdID) {
        if (!QualityDefectTypeBatchWise_CheckDuplicacy(arrID[0], arrID[1], arrID[2], i)) {
            QualityDefectTypeBatchWise_SetIndex(i);
            SetValueByID('ChkQualityDefectTypeBatchWise_ProductRem_' + i, 'chk', false);
            //SetAttributeByID('ChkQualityDefectTypeBatchWise_Active_' + i, 'chk', 'focus', '');
            return;
        }        
    }

    // --- Insert Row ----------------------
    QualityDefectTypeBatchWise_addItem('', (arrDesc[0] == undefined ? '' : arrDesc[0]), (arrDesc[1] == undefined ? '' : arrDesc[1]), (arrDesc[2] == undefined ? '' : arrDesc[2]), arrID[0], arrID[1], arrID[2], 1, 0);

    // --- Focus on New Row ----------------
    QualityDefectTypeBatchWise_SetIndex(QualityDefectTypeBatchWise_Records - 1);
//    oTxt = GetObjectByID('ChkQualityDefectTypeBatchWise_Active_' + (getInteger(QualityDefectTypeBatchWise_Records) - 1));
//    if (oTxt != null) oTxt.focus();
}

function QualityDefectTypeBatchWise_CheckDuplicacy(sSelectedCatgID, sSelectedSubCatgID, sSelectedProdID, iRow) {
    var sCatgID, sSubCatgID, sProdID;
    sCatgID = GetValueByID('hdQualityDefectTypeBatchWise_CategoryID_' + iRow);
    sSubCatgID = GetValueByID('hdQualityDefectTypeBatchWise_SubCategoryID_' + iRow);
    sProdID = GetValueByID('hdQualityDefectTypeBatchWise_ProductID_' + iRow);

    // If Adding a Category, Sub Catg or Product, Where Category does not exist
    if (sCatgID != sSelectedCatgID) return true;

    // If Adding a Category where Sub Catg is blank means Adding full Catg which is already added
    if (IsBlank(sSelectedSubCatgID) && IsBlank(sSubCatgID)) return false;

    // If Adding a Sub Catg or Product, Where Sub-Category does not exist
    if (sSubCatgID != sSelectedSubCatgID) {
        if (IsBlank(sSelectedSubCatgID) && !IsBlank(sSubCatgID)) return true;
        if (!IsBlank(sSelectedSubCatgID) && IsBlank(sSubCatgID)) return false;
        if (!IsBlank(sSelectedSubCatgID) && !IsBlank(sSubCatgID)) return true;
    }

    // If Adding a Product, Whereas full Sub Category exists
    if (!IsBlank(sSelectedProdID) && IsBlank(sProdID)) return false;

    // If Adding a Product, Where Product does not exist
    if (sProdID != sSelectedProdID) return true;

    return false;
}

// ================================================================================================
