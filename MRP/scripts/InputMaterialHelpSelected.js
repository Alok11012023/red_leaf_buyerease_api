
// ============= Constants ========================================================================
//------ Constants ------//
var tblInputMaterial = null;
var InputMaterial_Cols = 0;
var InputMaterial_Heading_Rows = 0;
var InputMaterial_Records = 0;
var InputMaterial_ListIndex = -1;
var InputMaterial_ItemData = new Array();
var ShowToolTip_I = 0;
function InputMaterial_setVars(iRow, pTotal, iToolTip) {
    var sVal;

    tblInputMaterial = GetObjectByID('tblInputMaterial_' + iRow);
    if (tblInputMaterial != null) {
        tblInputMaterial.setAttribute('width', '100%');
    }
    ShowToolTip_I = iToolTip;
    // ------- Put Heading ---------------------------------------------
    InputMaterial_Cols = 3;
    sVal = "InputMaterial"
    //MaterialProcess_putHeading(sVal, iRow, pTotal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function InputMaterial_SetIndex(iRow, iNewIndex) {
    InputMaterial_Records = getInteger(0);
    if (iNewIndex > InputMaterial_Records) return;
    if (iNewIndex == InputMaterial_ListIndex) return;
    InputMaterial_ListIndex = iNewIndex;
   //jsTableSelectRow(GetObjectByID('tblInputMaterial_' + iRow), iNewIndex, InputMaterial_Heading_Rows, '#D3D3D3');
//    MaterialProcess_SetShuffleButtons(iRow);
}
// ================================================================================================
// ============= INTERNAL =========================================================================
function InputMaterial_SetIndex(iRow, iNewIndex) {
    var i, j, k, Value, Idfield;
  
}
// ================================================================================================



function InputMaterial_addItem(sInputMaterialID, sInputMaterialDescr, iSelected, iRow,iMcol,iQnty, sProcID) {

    if (tblInputMaterial == null) return;
    var p;
    if (sProcID != undefined && sProcID != ''){
        for (p = MRPCostsheetProduction_Heading_Rows; p < MRPCostsheetProduction_Records; p++) {
            if (GetValueByID('hdComponentID_2' + '_' + p) == sProcID) {
                iRow = (p - MRPCostsheetProduction_Heading_Rows) + 1;
                break;
            }
        }
    }

    var sToolTip_I = "";
    var i, j, k,cCunsum,getMrpMaterial,totolCunsum=0,chkid,sDuplicateValueOut, sDuplicateValue, sDuplicateID, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell,arrIDType,strItemType;
    tblInputMaterial = GetObjectByID('tblInputMaterial_' + iRow);
////    iRow = MaterialProcess_Records;
    objRow = tblInputMaterial.insertRow(iMcol);
   MaterialProcess_Records++;

   objRow.setAttribute("id", "trInputMaterial_" + iRow + "_" + iMcol); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    chkid = 0;
    //------by Vinay Rai-------Duplicate value check for Input Material
    j = 1;
    do {
        sDuplicateValue = GetValueByID('txtInputMaterialDescr_' + iRow + '_' + j);
        j++;
        if (sInputMaterialDescr == sDuplicateValue) { chkid = chkid + 1; }
    }
    while (sDuplicateValue != "");
    if (chkid > 0) return;
    //-----by Vinay Rai--------Duplicate value check for Input Material
    k = 1;
    do {
        sDuplicateValueOut = GetValueByID('txtOutPutMaterialDescr_' + iRow + '_' + k);
        k++;
        if (sInputMaterialDescr == sDuplicateValueOut) { chkid = chkid + 1; }
    }
    while (sDuplicateValueOut != "");
    if (chkid > 0) return;

    //--------By Vinay Rai------------Get total consumption-------------------
    if (iQnty <= 0) {
        cCunsum = 1
        do {
            getMrpMaterial = GetValueByID('hdComponentDescr_' + 1 + '_' + cCunsum);
            if (sInputMaterialDescr == getMrpMaterial)
            { totolCunsum = GetValueByID('txtTotalQty_' + 1 + '_' + cCunsum); break; }
            cCunsum = cCunsum + 1;
        }
        while (getMrpMaterial != "");
//        if (totolCunsum == 0) totolCunsum = "0";
    }
    else {
        totolCunsum = parseInt(iQnty);
    }
         arrIDType = sInputMaterialID.split("|");
         sInputMaterialID = arrIDType[0];
         strItemType = arrIDType[1];
        
    for (i = 0; i < InputMaterial_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0:             // Process  
                sHTML = "<input type='checkbox' id='chkInput_" + iRow + "_" + iMcol + "' name='chkInput_" + iRow + "_" + iMcol + "'"
                        + " " + ((iSelected == 1) ? " checked " : "") + " value='1'  ) />"
                + "<input type='hidden' name='hdInputMaterialID_" + iRow + "_" + iMcol + "' id='hdInputMaterialID_" + iRow + "_" + iMcol + "' "
                + " value='" + sInputMaterialID + "' " + " "
                + " />"
                 + "<input type='hidden' name='hdInputMaterialType_" + iRow + "_" + iMcol + "' id='hdInputMaterialType_" + iRow + "_" + iMcol + "' "
                + " value='" + strItemType + "' " + " "
                + " />";

                break;
            case 1:
                sToolTip_I = "title='header=[Description]body=[<span>" + sInputMaterialDescr + "</span>]'";
                sHTML = "<input type='text' " + (ShowToolTip_I > 0 ? sToolTip_I : "") + " name='txtInputMaterialDescr_" + iRow + "_" + iMcol + "' id='txtInputMaterialDescr_" + iRow + "_" + iMcol + "' "
                  + " value='" + sInputMaterialDescr + "' " + " "
                  + " class='InputNoBorder questext2'  readonly" + " style='width:120px; background-Color: transparent;' />";
                break;
            case 2:
                sHTML = "<input type='text' placeholder='Quantity' name='txtInPutMaterialqnty_" + iRow + "_" + iMcol + "' id='txtInPutMaterialqnty_" + iRow + "_" + iMcol + "' "
                + " value='" + totolCunsum + "' " + " "
                + " class='InputBorder XXSmall' " + " style='width:50px; background-Color: transparent;'   title='Quantity'/>";
                break;   
            default: 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        //objCell.noWrap = "nowrap";
        //iWidth = ((i == 2) ? "3%" : "2%" );
        //sAlign = ((i == 0) ? "left" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "InputMaterial_SetIndex(" + iRow + "," + iMcol + ");");  	//-- assign listindex --//    
}



// ============= Save Data ========================================================================
function InputMaterail_Save() {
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
            getValueFromInnerRow = GetValueByID('txtInputMaterialDescr_' + i + "_" + k);
            if ( getValueFromInnerRow != "") {
                str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdComponentID_2' + "_" + i)
		    + strFldSep + GetValueByID('txtInputMaterialDescr_' + i + "_" + k)
		    + strFldSep + GetValueByID('hdInputMaterialID_' + i + "_" + k)
            + strFldSep + GetValueByID('txtInPutMaterialqnty_' + i + "_" + k)
            + strFldSep + GetValueByID('hdInputMaterialType_' + i + "_" + k)
            + strFldSep + GetValueByID('chkInput_' + i + "_" + k, 'nchk')
            + strFldSep + GetValueByID('chkInclude_2' + i, 'nchk');
            } 
            k = k + 1;
        }
        while (getValueFromInnerRow != "");
      
    }
    SetValueByID('hdInputMaterial_Save', '', str);
    return true;
}

function InputMaterial_HelpSelected(iRow) {
    var i, sActID, sActDescr, strIDs, arrIDs, aIDs, arrDsc, arrDsc,sDuplicateId;

    sActDescr = GetValueByID('hdInputMaterial_AddRowDs');
    strIDs = GetValueByID('hdInputMaterial_AddRowID');
    if (tblInputMaterial == null)  tblInputMaterial = GetObjectByID('tblInputMaterial_' + iRow);
    if (IsBlank(strIDs)) return;

    SetValueByID('hdInputMaterial_AddRowID', '', ''); SetValueByID('hdInputMaterial_AddRowDs', '', '');

    arrIDs = strIDs.split("~");
    aIDs = arrIDs[0].split("~");
    sActID = aIDs[0]; if (aIDs.length > 1) sSubID = aIDs[1];
   
    // --- Insert New Row ----------------------
    if (IsBlank(strIDs) || IsBlank(sActDescr)) return '';
    arrId = strIDs.split('~');
    arrDsc = sActDescr.split('~');
  
    for (i = 0; i < arrId.length; i++) {
        var TR_Index = getInteger(tblInputMaterial.rows.length);
       
        InputMaterial_addItem(arrId[i], arrDsc[i], 1, iRow, TR_Index, 0);
            InputMaterial_SetIndex(iRow, TR_Index);
     }
    
  
}

// ================================================================================================