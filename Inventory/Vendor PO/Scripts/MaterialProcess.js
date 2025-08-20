
// ============= Constants ========================================================================
//------ Constants ------//
var tblMaterialProcess = null;
var MaterialProcess_Cols = 0;
var MaterialProcess_Heading_Rows = 0;
var MaterialProcess_Records = 0;
var MaterialProcess_ListIndex = -1;
var MaterialProcess_ItemData = new Array();

function CalculateIssueQty() {

    var TQty = getNumeric(GetValueByID('txtOrderQty'));
    var sWastage = 0,TotalQTY=0,IssueQty=0,TotalWastage=0,TotalIssueQty=0;
    for (var i = MaterialProcess_Heading_Rows; i < MaterialProcess_Records; i++) {
        
        if (getInteger(GetValueByID('chkMaterialProcess_Include_' + i, 'nchk')) > 0) {
            sWastage = getNumeric(GetValueByID('txtMaterialProcess_Wastage_' + i, ''));
            IssueQty = Math.ceil(getNumeric(TQty) * getNumeric(sWastage) / 100);
            TotalWastage += sWastage;
           
         }

    }

    TotalIssueQty = TQty + Math.ceil(getNumeric(TQty) * getNumeric(TotalWastage) / 100);
    SetValueByID('hdIssueQty_M', '', TotalIssueQty);
}

function MaterialProcess_setVars(iMode, iScreenType) {
    var sVal;
      
    tblMaterialProcess = GetObjectByID('MaterialProcess_Table');

    // ------- Put Heading ---------------------------------------------
    MaterialProcess_Cols = 7;
    sVal = "Sr.No.||Process|Add Info|Rate|Wastage|MRP Rate"
    MaterialProcess_putHeading( sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function MaterialProcess_SetIndex(iNewIndex) {
    if (iNewIndex >= MaterialProcess_Records) return;
    if (iNewIndex == MaterialProcess_ListIndex) return;
    MaterialProcess_ListIndex = iNewIndex;
    jsTableSelectRow(tblMaterialProcess, iNewIndex, MaterialProcess_Heading_Rows);
    MaterialProcess_SetShuffleButtons();
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MaterialProcess_putHeading( sHeading) {
    if (tblMaterialProcess == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    // ------- Header Row ---------------------------------------------------
    objRow = tblMaterialProcess.rows[MaterialProcess_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblMaterialProcess.insertRow(MaterialProcess_Records);
        MaterialProcess_Records++;
    }
    MaterialProcess_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 3 || i == 4) ? "20%" : "15%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    // -----------------------------------------------------------------
}

function MaterialProcess_addItem(sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, MRPRefRate, MRPRefWastePage, iSelected) {
    if (tblMaterialProcess == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = MaterialProcess_Records;
    objRow = tblMaterialProcess.insertRow(iRow);
    MaterialProcess_Records++;

    objRow.setAttribute("id", "trMaterialProcess_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < MaterialProcess_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - MaterialProcess_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMaterialProcess_Descr_" + (iRow) + "' id='hdMaterialProcess_Descr_" + (iRow) + "' value='" + sProcessDescr + "' />";
                sHTML += "<input type='hidden' name='hdMaterialProcess_ID_" + (iRow) + "' id='hdMaterialProcess_ID_" + (iRow) + "' value='" + sProcessID + "' />";
                sHTML += "<input type='hidden' name='hdMRPRefRate_Max_" + (iRow) + "' id='hdMRPRefRate_Max_" + (iRow) + "' value='" + MRPRefRate + "' />";
                sHTML += "<input type='hidden' name='hdMRPRefWastePage_Max_" + (iRow) + "' id='hdMRPRefWastePage_Max_" + (iRow) + "' value='" + MRPRefWastePage + "' />";
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkMaterialProcess_Include_" + iRow + "' name='chkMaterialProcess_Include_" + iRow + "' onchange='CalculateIssueQty()' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // Process                
                sHTML = "<input type='text' name='txtMaterialProcess_Descr_" + iRow + "' id='txtMaterialProcess_Descr_" + iRow + "' "
                + " value='" + sProcessDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' />";                
                break;
            case 3:             // AddOn Info                
                sHTML = "<input type='text' name='txtMaterialProcess_AddOnInfo_" + iRow + "' id='txtMaterialProcess_AddOnInfo_" + iRow + "' "
                + " maxlength='500' value='" + sAddOnInfo + "' " + " "
                + " class='InputNoBorder questext2' style='text-align:center;" + "; background-Color: transparent;' />";
                break;
             case 4:             // Rate                
                 sHTML = "<input type='text' name='txtMaterialProcess_Rate_" + iRow + "' id='txtMaterialProcess_Rate_" + iRow + "' "
                + " maxlength=10 value='" + iRate + "' " + " "
                + " class='InputNoBorder questext2' onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                 break;   
            case 5:             // Wastage                
                sHTML = "<input type='text' name='txtMaterialProcess_Wastage_" + iRow + "' id='txtMaterialProcess_Wastage_" + iRow + "' "
                + " maxlength=10 value='" + iWastepage + "' " + " "
                + " class='InputNoBorder questext2' onblur=checkMoney(this,0) onchange='CalculateIssueQty()' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 6:             // Max Rate
                sHTML = "<input type='text' name='txtMRPMaxRate_" + iRow + "' id='txtMRPMaxRate_" + iRow + "' "
                + " maxlength=10 value='" + MRPRefRate + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i== 3) ? "20%" : "10%" );
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "MaterialProcess_SetIndex(" + iRow + ");"); 	//-- assign listindex --//    
}

function MaterialProcess_SwapRow(i, j) {     
    SwapValueByID('hdMaterialProcess_Descr', '', i, j);
    SwapValueByID('hdMaterialProcess_ID', '', i, j);    
    SwapValueByID('chkMaterialProcess_Include', 'chk', i, j);
    SwapValueByID('txtMaterialProcess_Descr', '', i, j);
    SwapValueByID('txtMaterialProcess_AddOnInfo', '', i, j);
    SwapValueByID('txtMaterialProcess_Rate', '', i, j);
    SwapValueByID('txtMaterialProcess_Wastage', '', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function MaterialProcess_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = MaterialProcess_Heading_Rows; i < MaterialProcess_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdMaterialProcess_ID_' + i)
		    + strFldSep + GetValueByID('hdMaterialProcess_Descr_' + i)
		    + strFldSep + GetValueByID('txtMaterialProcess_AddOnInfo_' + i)
            + strFldSep + GetValueByID('txtMaterialProcess_Rate_' + i)
            + strFldSep + GetValueByID('txtMaterialProcess_Wastage_' + i)
            + strFldSep + GetValueByID('txtMRPMaxRate_' + i)
            + strFldSep + GetValueByID('hdMRPRefWastePage_Max_' + i)
            + strFldSep + GetValueByID('chkMaterialProcess_Include_' + i, 'nchk');           
    }
    SetValueByID('hdMaterialProcess_Save', '', str);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function MaterialProcess_SetShuffleButtons() {
    var oObj;

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Up');
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex <= MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records;
    }

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Top');
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex <= MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records;
    }

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Dn');
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records - 1;
    }

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Last');
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records - 1;
    }

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_MoveTo');
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records;
    }
}
function MaterialProcess_ShuffleRow(sOffset) {
    var i, j, sNewIndex = 0, oTxt, sVal;
    // ------- Validate ListIndex --------------------------------------
    if (MaterialProcess_ListIndex < MaterialProcess_Heading_Rows) MaterialProcess_ListIndex = MaterialProcess_Heading_Rows;
    if (MaterialProcess_ListIndex >= MaterialProcess_Records) MaterialProcess_ListIndex = MaterialProcess_Records - 1;
    if (MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records) return;
    // -----------------------------------------------------------------

    // ------- Move To Nth Row -----------------------------------------
    if (sOffset == undefined || sOffset == null || sOffset == 0) {
        sVal = window.prompt('Move column to Row No.', getNumeric(MaterialProcess_ListIndex - MaterialProcess_Heading_Rows + 1));
        if (sVal == undefined || sVal == null) return;
        sNewIndex = getNumeric(sVal) + MaterialProcess_Heading_Rows - 1;
        if (sNewIndex < MaterialProcess_Heading_Rows) return;
    }
    else if (getNumeric(sOffset) < -50) // Top
    { sNewIndex = getNumeric(MaterialProcess_Heading_Rows); }
    else if (getNumeric(sOffset) > 50) // Bottom
    { sNewIndex = getNumeric(MaterialProcess_Records - 1); }
    else // Up or Down
    { sNewIndex = MaterialProcess_ListIndex + getNumeric(sOffset); }
    // -----------------------------------------------------------------

    // ------- Validate New ListIndex ----------------------------------
    if (sNewIndex < MaterialProcess_Heading_Rows) sNewIndex = MaterialProcess_Heading_Rows;
    if (sNewIndex >= MaterialProcess_Records) sNewIndex = MaterialProcess_Records - 1;
    if (sNewIndex < MaterialProcess_Heading_Rows || sNewIndex >= MaterialProcess_Records || sNewIndex == MaterialProcess_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < MaterialProcess_ListIndex) {            // Moving Up
        for (i = MaterialProcess_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            MaterialProcess_SwapRow(i, j);
        }
    }
    else {          // Moving Down
        for (i = MaterialProcess_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            MaterialProcess_SwapRow(i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    MaterialProcess_SetIndex(sNewIndex);     
}

// ============= Add A Process Row ==============================================================
function MaterialProcess_OpenActivityHelp() {
    var sHelpNo = '', sSearchOn = '';    
    
    sHelpNo = '228';
    sSearchOn = "numVal3=8";
    jsOpenHelp(sHelpNo, 'hdMaterialProcess_AddRowDs', 'hdMaterialProcess_AddRowID', 'btnMaterialProcess_AddRow', sSearchOn, -1, 6);
}

function MaterialProcess_HelpSelected() {
    var i, sActID, sActDescr, strIDs, arrIDs, aIDs;
    
    sActDescr = GetValueByID('hdMaterialProcess_AddRowDs');
    strIDs = GetValueByID('hdMaterialProcess_AddRowID');
    
    if (IsBlank(strIDs)) return;

    SetValueByID('hdMaterialProcess_AddRowID', '', ''); SetValueByID('hdMaterialProcess_AddRowDs', '', '');
   
    arrIDs = strIDs.split("|");
    aIDs = arrIDs[0].split("~");
    sActID = aIDs[0]; if (aIDs.length > 1) sSubID = aIDs[1];

    // --- Check If Duplicate --------------
    for (i = MaterialProcess_Heading_Rows; i < MaterialProcess_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdMaterialProcess_ID_' + i) == sActID ) {
            MaterialProcess_SetIndex(i);
            //SetValueByID('chkMaterialProcess_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert New Row ----------------------
    MaterialProcess_addItem(sActID, sActDescr,'','','',0,0, 1);

    // --- Focus on New Row ----------------
    MaterialProcess_SetIndex(MaterialProcess_Records - 1);   
}
// ================================================================================================



function MaterialProcessList_Return() {
    var i, str = '';

    for (i = MaterialProcess_Heading_Rows; i < MaterialProcess_Records; i++) {
        if (str == '') {
            str = "'" + GetValueByID('hdMaterialProcess_ID_' + i) + "'"
        }
        else {
            str += "," + "'" + GetValueByID('hdMaterialProcess_ID_' + i) + "'"
        }

		}

    return str;
}