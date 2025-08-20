
// ============= Constants ========================================================================
//------ Constants ------//
var tblMaterialProcess = null;
var MaterialProcess_Cols = 0;
var MaterialProcess_Heading_Rows = 0;
var MaterialProcess_Records = 0;
var MaterialProcess_ListIndex = -1;
var MaterialProcess_ItemData = new Array();

function MaterialProcess_setVars(iRow, pTotal) {
    var sVal;

    tblMaterialProcess = GetObjectByID('tblMaterialProcess_1_' + iRow);

    // ------- Put Heading ---------------------------------------------
    MaterialProcess_Cols = 4;
    sVal = "Sr.No.||Process|Wastage"
    MaterialProcess_putHeading(sVal, iRow, pTotal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function MaterialProcess_SetIndex(iRow, iNewIndex) {
    MaterialProcess_Records = getInteger(GetObjectByID("hdTotalProcess_" + iRow).value);
    if (iNewIndex > MaterialProcess_Records) return;
    if (iNewIndex == MaterialProcess_ListIndex) return;
    MaterialProcess_ListIndex = iNewIndex;
    jsTableSelectRow(GetObjectByID('tblMaterialProcess_1_' + iRow), iNewIndex, MaterialProcess_Heading_Rows, '#D3D3D3');
    MaterialProcess_SetShuffleButtons(iRow);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MaterialProcess_putHeading(sHeading, iRow, pTotal) {
    if (tblMaterialProcess == null) return;

    var i, iWidth, objRow, objCell, aCells,sHTML;
    MaterialProcess_Records = 0;
    MaterialProcess_Heading_Rows = 0;
    jsTableClearRows(objRow);

    // ------- Header Row ---------------------------------------------------
    objRow = tblMaterialProcess.rows[MaterialProcess_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblMaterialProcess.insertRow(MaterialProcess_Records);
        MaterialProcess_Records ++;
    }
    MaterialProcess_Heading_Rows ++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        sHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";
        if (i == 0) {
            sHTML += "<input type='hidden' id='hdTotalProcess_" + iRow + "' name='hdTotalProcess_" + iRow + "' value='" + pTotal + "'>"; ;
        }
        objCell.innerHTML = sHTML;
        iWidth = ((i == 2 || i == 3) ? "20%" : "10%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
    objRow.style.display = "none";  
    // -----------------------------------------------------------------
}

function MaterialProcess_addItem( sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, iSelected,iProcessor,sProcessorName,mRow,sFlag) {
    if (tblMaterialProcess == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, iFlag;
    if (sProcessorName == undefined || sProcessorName == null) sProcessorName = '';
    iFlag = (sFlag == 1) ? 1 : 0;
    tblMaterialProcess = GetObjectByID('tblMaterialProcess_1_' + mRow);
    iRow = MaterialProcess_Records + iFlag;
    objRow = tblMaterialProcess.insertRow(iRow);
    MaterialProcess_Records++;

    objRow.setAttribute("id", "trMaterialProcess_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    
    for (i = 0; i < MaterialProcess_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - MaterialProcess_Heading_Rows + 1 ) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMaterialProcess_Descr_" + mRow + "_" + iRow + "' id='hdMaterialProcess_Descr_" + mRow + "_" + iRow + "' value='" + sProcessDescr + "' />";
                sHTML += "<input type='hidden' name='hdMaterialProcess_ID_" + mRow + "_" + iRow + "' id='hdMaterialProcess_ID_" + mRow + "_" + iRow + "' value='" + sProcessID + "' />";                
                break;
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkMaterialProcess_Include_" + mRow + "_" + iRow + "' name='chkMaterialProcess_Include_" + mRow + "_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // Process                
                sHTML = "<input type='text' name='txtMaterialProcess_Descr_" + mRow + "_" + iRow + "' id='txtMaterialProcess_Descr_" + mRow + "_" + iRow + "' "
                + " value='" + sProcessDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' /><br/>";
                sHTML += "<input title='Add On Info' type='text' name='txtMaterialProcess_AddOnInfo_" + mRow + "_" + iRow + "' id='txtMaterialProcess_AddOnInfo_" + mRow + "_" + iRow + "' "
                + " maxlength='500' value='" + sAddOnInfo + "' " + " "
                + " class='InputBorder questext2' style='text-align:left;" + "; background-Color: transparent;' />";
                sHTML += "<br/><input type='text' name='txtProcessRef_" + mRow + "_" + iRow + "' id='txtProcessRef_" + mRow + "_" + iRow + "' readonly "
        			            + " value='" + sProcessorName + "' maxlength='20' class='InputBorder questext2'  "
        			            + " style='width:99%; background-color: transparent; text-align: right' />";
                sHTML += "<input type='hidden' name='hdProcessRef_" + mRow + "_" + iRow + "' id='hdProcessRef_" + mRow + "_" + iRow + "' value='" + iProcessor + "'/> ";
                sHTML += "<img title='Processor Ref.' style='cursor: pointer' onclick=javascript:jsOpenHelp('993','txtProcessRef_" + mRow + "_" + iRow + "','hdProcessRef_" + mRow + "_" + iRow + "')  src='../sysImages/file.gif'  alt='Select Processor' name='imgHelp' />";       
                break;
           
            case 3:             // Wastage                
                sHTML = "<input title='Wastage in Percent' type='text' name='txtMaterialProcess_Wastage_" + mRow + "_" + iRow + "' id='txtMaterialProcess_Wastage_" + mRow + "_" + iRow + "' "
                + " maxlength=10 value='" + iWastepage + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:65px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2) ? "20%" : "5%" );
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "MaterialProcess_SetIndex(" + mRow + "," + iRow + iFlag + ");");  	//-- assign listindex --//    
}

function MaterialProcess_SwapRow(iRow, i, j) {
    SwapValueByID('hdMaterialProcess_Descr_' + iRow, '', i, j);
    SwapValueByID('hdMaterialProcess_ID_' + iRow, '', i, j);
    SwapValueByID('chkMaterialProcess_Include_' + iRow, 'chk', i, j);
    SwapValueByID('txtMaterialProcess_Descr_' + iRow, '', i, j);
    SwapValueByID('txtMaterialProcess_AddOnInfo_' + iRow, '', i, j);
   // SwapValueByID('txtMaterialProcess_Rate_' + iRow, '', i, j);
    SwapValueByID('txtMaterialProcess_Wastage_' + iRow, '', i, j);
}
// ================================================================================================

// ============= Save Data ========================================================================
function MaterialProcess_Save(mRow) {
    var i, str = '', strFldSep = "!~|";
    MaterialProcess_Records = getInteger(GetValueByID('hdTotalProcess_' + mRow));
    for (i = MaterialProcess_Heading_Rows; i < MaterialProcess_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdMaterialProcess_ID_'+ mRow +'_' + i)
		    + strFldSep + GetValueByID('hdMaterialProcess_Descr_' + mRow + '_' + i)
		    + strFldSep + GetValueByID('txtMaterialProcess_AddOnInfo_' + mRow + '_' + i)
            + strFldSep + GetValueByID('txtMaterialProcess_Rate_' + mRow + '_' + i)
            + strFldSep + GetValueByID('txtMaterialProcess_Wastage_' + mRow + '_' + i)
            + strFldSep + GetValueByID('chkMaterialProcess_Include_' + mRow + '_' + i, 'nchk')
            + strFldSep + GetValueByID('hdProcessRef_' + mRow + '_' + i)
            + strFldSep + GetValueByID('txtProcessRef_' + mRow + '_' + i);           
    }
    SetValueByID('hdMaterialProcess_Save_' + mRow, '', str);
    return true;
}
// ================================================================================================

// ============= Shuffle Rows =====================================================================
function MaterialProcess_SetShuffleButtons(iRow) {
    var oObj;

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Up_' + iRow);
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex <= MaterialProcess_Heading_Rows || MaterialProcess_ListIndex > MaterialProcess_Records;
    }

//    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Top');
//    if (oObj != null) {
//        oObj.disabled = MaterialProcess_ListIndex <= MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records;
//    }

    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Dn_' + iRow);
    if (oObj != null) {
        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex > MaterialProcess_Records - 1;
    }

//    oObj = GetObjectByID('btnMaterialProcess_Shuffle_Last');
//    if (oObj != null) {
//        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records - 1;
//    }

//    oObj = GetObjectByID('btnMaterialProcess_Shuffle_MoveTo');
//    if (oObj != null) {
//        oObj.disabled = MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex >= MaterialProcess_Records;
//    }
}
function MaterialProcess_ShuffleRow(sOffset, iRow) {
    var i, j, sNewIndex = 0, oTxt, sVal;

    MaterialProcess_Heading_Rows = 1;
    MaterialProcess_Records = getInteger(GetObjectByID("hdTotalProcess_" + iRow).value);
    // ------- Validate ListIndex --------------------------------------
    if (MaterialProcess_ListIndex < MaterialProcess_Heading_Rows) MaterialProcess_ListIndex = MaterialProcess_Heading_Rows;
    if (MaterialProcess_ListIndex > MaterialProcess_Records) MaterialProcess_ListIndex = MaterialProcess_Records - 1;
    if (MaterialProcess_ListIndex < MaterialProcess_Heading_Rows || MaterialProcess_ListIndex > MaterialProcess_Records) return;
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
    if (sNewIndex > MaterialProcess_Records) sNewIndex = MaterialProcess_Records - 1;
    if (sNewIndex < MaterialProcess_Heading_Rows || sNewIndex > MaterialProcess_Records || sNewIndex == MaterialProcess_ListIndex) return;
    // -----------------------------------------------------------------

    // ------- Move Rows -----------------------------------------------
    if (sNewIndex < MaterialProcess_ListIndex) {            // Moving Up
        for (i = MaterialProcess_ListIndex, j = i - 1; i > sNewIndex; i--, j--) {
            MaterialProcess_SwapRow(iRow,i, j);
        }
    }
    else {          // Moving Down
        for (i = MaterialProcess_ListIndex, j = i + 1; i < getNumeric(sNewIndex); i++, j++) {
            MaterialProcess_SwapRow(iRow,i, j);
        }
    }
    // -----------------------------------------------------------------

    // ------- Focus on New Index --------------------------------------
    MaterialProcess_SetIndex(iRow,sNewIndex);     
}

// ============= Add A Process Row ==============================================================
function MaterialProcess_OpenActivityHelp(iRow) {
    var sHelpNo = '', sSearchOn = '';    
    
    sHelpNo = '228';
    sSearchOn = "numVal3=8";
    jsOpenHelp(sHelpNo, 'hdMaterialProcess_AddRowDs', 'hdMaterialProcess_AddRowID', 'btnMaterialProcess_AddRow_'+iRow, sSearchOn, -1, 6);
}

function MaterialProcess_HelpSelected(iRow) {
    var i, sActID, sActDescr, strIDs, arrIDs, aIDs;
   
    sActDescr = GetValueByID('hdMaterialProcess_AddRowDs');
    strIDs = GetValueByID('hdMaterialProcess_AddRowID');
    if (IsBlank(strIDs)) return;
    
    SetValueByID('hdMaterialProcess_AddRowID', '', ''); SetValueByID('hdMaterialProcess_AddRowDs', '', '');

    arrIDs = strIDs.split("|");
    aIDs = arrIDs[0].split("~");
    sActID = aIDs[0]; if (aIDs.length > 1) sSubID = aIDs[1];
    MaterialProcess_Records = getInteger(GetValueByID('hdTotalProcess_' + iRow ));
    // --- Check If Duplicate --------------
    for (i = MaterialProcess_Heading_Rows; i <= MaterialProcess_Records; i++) {

        // Validate Duplicacy
        if (GetValueByID('hdMaterialProcess_ID_'+iRow+"_" + i) == sActID ) {
            MaterialProcess_SetIndex(iRow,i);
            //SetValueByID('chkMaterialProcess_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert New Row ----------------------
    MaterialProcess_addItem(sActID, sActDescr, '', '', '', 1,'','', iRow, 1);
    //--- Update Total Records of Process ----------//
    SetValueByID('hdTotalProcess_' + iRow, '', MaterialProcess_Records);
    // --- Focus on New Row ----------------
    MaterialProcess_SetIndex(iRow, MaterialProcess_Records - 1);
}
// ============= Change Raw Material  ==============================================================
function RMaterial_Help(iRow) {

    var sURL, sParam, sSearchOn, strPRowID;
    strPRowID = GetValueByID('hdComponentID_1_' + iRow);
    sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
    sParam = "OptionID=301068000&IdField=hdRMaterial_1_" + iRow + "&TextField=txtRMaterial_1_" + iRow + "&ItemTypeID=hdItemTypeID_1_" + iRow + "&ItemCatgID=hdCategoryID_1_" + iRow + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}
function RawMaterial_OnHelpSelected(iRow) {
    var sID, aVal, ObjID;
    ObjID = GetObjectByID('hdRMaterial_1_' + iRow)
    if (ObjID == undefined || ObjID == null) return;
    sID = ObjID.value;
    aVal = sID.split('|');
    jsSetValueByID(ObjID, '', allTrim(aVal[0]));
}
function ShowProcessList(iRow, bShow) {
    var tblProcess,spRMaterial;
    tblProcess = document.getElementById('tblRMaterial_1_' + iRow);
    spRMaterial = document.getElementById('spRMaterial_1_' + iRow);
    if (tblProcess != null)
        tblProcess.style.visibility = (bShow ? '' : 'hidden');
    if (spRMaterial != null)
        spRMaterial.style.visibility = (bShow ? '' : 'hidden'); 
}
function ShowMaterialHelp(iRow, bShow) {
    var obj = document.getElementById('imgHelp_1_' + iRow);
        if (obj != null)
            obj.style.visibility = (bShow ? '' : 'hidden');        
   
}
// ================================================================================================