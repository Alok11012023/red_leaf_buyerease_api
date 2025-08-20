
// ============= Constants ========================================================================
//------ Constants ------//
var tblOutPutMaterial = null;
var OutPutMaterial_Cols = 0;
var OutPutMaterial_Heading_Rows = 0;
var OutPutMaterial_Records = 0;
var OutPutMaterial_ListIndex = -1;
var OutPutMaterial_ItemData = new Array();
var ShowToolTip_O = 0;
function OutPutMaterial_setVars(iRow, pTotal,iToolTip) {
    var sVal;
    ShowToolTip_O = iToolTip;
   
    tblOutPutMaterial = GetObjectByID('tblOutPutMaterial_' + iRow);

    // ------- Put Heading ---------------------------------------------
    OutPutMaterial_Cols = 4;
    sVal = "OutPutMaterial"
    //MaterialProcess_putHeading(sVal, iRow, pTotal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function OutPutMaterial_SetIndex(iRow, iNewIndex) {
    OutPutMaterial_Records = getInteger(0);
    if (iNewIndex > OutPutMaterial_Records) return;
    if (iNewIndex == OutPutMaterial_ListIndex) return;
    OutPutMaterial_ListIndex = iNewIndex;
   //jsTableSelectRow(GetObjectByID('tblOutPutMaterial_' + iRow), iNewIndex, OutPutMaterial_Heading_Rows, '#D3D3D3');
//    MaterialProcess_SetShuffleButtons(iRow);
}
// ================================================================================================



function OutPutMaterial_addItem(sOutPutMaterialID, sOutPutMaterialDescr, iSelected, iRow,iQnty,sAddOnInfo,sProcID) {
    if (tblOutPutMaterial == null) return;
   var p;
   if (sProcID != undefined && sProcID != ''){
        for (p = MRPCostsheetProduction_Heading_Rows; p < MRPCostsheetProduction_Records; p++) {
            if (GetValueByID('hdComponentID_2' + '_' + p) == sProcID) {
                iRow = (p - MRPCostsheetProduction_Heading_Rows) + 1;
                break;
            }
        }
    }

    var i, j, chkid, sDuplicateValue,NewInputMaterialIDs,NewInputMaterialDsc, sDuplicateID, iRow,icol, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell,sToolTip="";
    tblOutPutMaterial = GetObjectByID('tblOutPutMaterial_' + iRow);
    //iRow = OutPutMaterial_Records;
   icol = 0;
    j = 1;
    //=========added By vinay Rai to find duplicate of row Material
    do {
        sDuplicateValue = GetValueByID('txtOutPutMaterialDescr_' + iRow + '_' + j);
        j++;
        if (sOutPutMaterialDescr == sDuplicateValue) { chkid = chkid + 1; }
        icol = parseInt(icol) + 1;
    }
    while (sDuplicateValue != "");
    if (chkid > 0) return;
    objRow = tblOutPutMaterial.insertRow(icol);
    OutPutMaterial_Records++;
    NewInputMaterialDsc = GetValueByID('hdNewInputMaterialDsc');
    NewInputMaterialIDs = GetValueByID('hdNewInputMaterialIDs');
    if (NewInputMaterialDsc == undefined || NewInputMaterialDsc == null || IsBlank(NewInputMaterialDsc)) { 
    NewInputMaterialDsc = GetValueByID('hdOldInputMaterialDsc'); 
    NewInputMaterialIDs = GetValueByID('hdOldInputMaterialIDs');
}
        NewInputMaterialDsc=NewInputMaterialDsc + "~"+ sOutPutMaterialDescr;
        NewInputMaterialIDs = NewInputMaterialIDs + "~" + sOutPutMaterialID + "|"+"1";
       SetValueByID('hdNewInputMaterialDsc', '', NewInputMaterialDsc); SetValueByID('hdNewInputMaterialIDs', '',NewInputMaterialIDs);
    objRow.setAttribute("id", "trOutPutMaterial_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   // sTitle = "title='header=[Style]body=[klklkl]";
    for (i = 0; i < OutPutMaterial_Cols; i++) {
        objCell = objRow.insertCell(i);
      
        switch (i) {
            case 0:             // OutPutMaterial  

                sHTML = "<input type='checkbox' id='chkOutput_" + iRow + "_" + icol + "' name='chkOutput_" + iRow + "_" + icol + "'"
                        + " " + ((iSelected == 1) ? " checked " : "") + " value='1'  ) />"
                + "<input type='hidden' name='hdOutPutMaterialID_" + iRow + "_" + icol + "' id='hdOutPutMaterialID_" + iRow + "_" + icol + "' "
                + " value='" + sOutPutMaterialID + "' " + " "
                + " />";

                break;
            case 1:
                sToolTip = "title='header=[Item Description]body=[<span>" + sOutPutMaterialDescr + "</span>]'";
                sHTML = "<input type='text' " + (ShowToolTip_O > 0 ? sToolTip : "") + " name='txtOutPutMaterialDescr_" + iRow + "_" + icol + "' id='txtOutPutMaterialDescr_" + iRow + "_" + icol + "' "
                + " value='" + sOutPutMaterialDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='width:90px; background-Color: transparent;' />";
                break;
            case 2:
                sHTML = "<input type='text' placeholder='AddOnInfo' name='txtOutPutMaterialAddonInfo_" + iRow + "_" + icol + "' id='txtOutPutMaterialAddonInfo_" + iRow + "_" + icol + "' "
                + " value='" + sAddOnInfo + "' " + " "
                + " class='InputBorder questext2' " + " style='width:70px; background-Color: transparent;' title='Add On Information'/>";
                
                break;
            case 3:
                sHTML = "<input type='text' placeholder='Quantity' name='txtOutPutMaterialqnty_" + iRow + "_" + icol + "' id='txtOutPutMaterialqnty_" + iRow + "_" + icol + "' onchange=javascript:MRPCostsheetProduction_CalcLabourComponentValue(" + iRow + ",true) "
                + " value='" + iQnty + "' " + " "
                + " class='InputBorder XXSmall' " + " style='width:50px; background-Color: transparent;text-align:right;' title='Quantity'/>";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        //objCell.noWrap = "nowrap";
        iWidth = ((i == 1) ? "20%" : "5%" );
        sAlign = ((i == 0) ? "center" : ((i == 2 || i == 1) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "OutPutMaterial_SetIndex(" + iRow + "," + icol + ");");  	//-- assign listindex --//
    MRPCostsheetProduction_CalcLabourComponentValue(iRow, true);
}



// ============= Save Data ========================================================================

function OutPutMaterial_Save() {
    var i, j, k, getValueFromRow, getValueFromInnerRow, str = '', strFldSep = "!~|";
    j = 1;

    do {
        getValueFromRow = GetValueByID('hdComponentID_2' + "_" + j);
        if (getValueFromRow != "") j = j + 1;

    }
    while (getValueFromRow != "");
    for (i = 1; i < j; i++) {
        k = 1;
        do {
            getValueFromInnerRow = GetValueByID('txtOutPutMaterialDescr_' + i + "_" + k);
            if (getValueFromInnerRow != "") {
  
                str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdComponentID_2' + "_" + i)
		    + strFldSep + GetValueByID('txtOutPutMaterialDescr_' + i + "_" + k)
		    + strFldSep + GetValueByID('hdOutPutMaterialID_' + i + "_" + k)
            + strFldSep + GetValueByID('txtOutPutMaterialqnty_' + i + "_" + k)
            + strFldSep + GetValueByID('txtOutPutMaterialAddonInfo_' + i + "_" + k)
            + strFldSep + GetValueByID('chkOutput_' + i + "_" + k, 'nchk')
            + strFldSep + GetValueByID('chkInclude_2' + i, 'nchk');
            }
            //alert(GetValueByID('hdOutPutMaterialID_' + i + "_" + k));
            k = k + 1;
        }
        while (getValueFromInnerRow != "");
       
    }

    SetValueByID('hdOutPutMaterial_Save', '', str);
    return true;
}
function OutPutMaterial_HelpSelected(iRow) {
    var i, sActID, sActDescr, strIDs, arrIDs, aIDs, arrDsc, arrDsc,sDuplicateId;

    sActDescr = GetValueByID('hdOutPutMaterial_AddRowDs');
    strIDs = GetValueByID('hdOutPutMaterial_AddRowID');
    if (IsBlank(strIDs)) return;
    if (tblOutPutMaterial == null) tblOutPutMaterial = GetObjectByID('tblOutPutMaterial_' + iRow);
    SetValueByID('hdOutPutMaterial_AddRowID', '', ''); SetValueByID('hdOutPutMaterial_AddRowDs', '', '');

    arrIDs = strIDs.split(",");
    aIDs = arrIDs[0].split(",");
    sActID = aIDs[0]; if (aIDs.length > 1) sSubID = aIDs[1];
    //MaterialProcess_Records = getInteger(GetValueByID('hdTotalProcess_' + iRow ));
    // --- Check If Duplicate --------------
//    for (i = MaterialProcess_Heading_Rows; i <= MaterialProcess_Records; i++) {

//        // Validate Duplicacy
//        if (GetValueByID('hdMaterialProcess_ID_'+iRow+"_" + i) == sActID ) {
//            MaterialProcess_SetIndex(iRow,i);
//            //SetValueByID('chkMaterialProcess_Include_' + i, 'chk', true);
//            return;
//        }
//    }

    // --- Insert New Row ----------------------
    if (IsBlank(sActDescr) || IsBlank(strIDs)) return '';
    arrId = strIDs.split(',');
    arrDsc = sActDescr.split(',');


    OutPutMaterial_addItem(strIDs, sActDescr, 1, iRow,0,'');
            OutPutMaterial_SetIndex(iRow, i);
            
    //--- Update Total Records of Process ----------//
    //SetValueByID('hdTotalProcess_' + iRow, '', MaterialProcess_Records);
    // --- Focus on New Row ----------------
   
}

// ================================================================================================