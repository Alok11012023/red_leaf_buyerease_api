// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_ItemRef = null;
var Claims_ItemRef_Cols = 0;
var Claims_ItemRef_Heading_Rows = 0;
var Claims_ItemRef_Records = 0;

var Claims_ItemRef_ListIndex = -1;
var Claims_ItemRef_Mode = 0;
var Claims_ItemRef_CustomerID = '';
var Claims_ItemRef_VendorID = '';
var Claims_ItemRef_ItemDetailApplicable = 0;
var Claims_ItemRef_OptionID = '';

function Claims_ItemRef_setVars(iMode, iScreenType, sCustomerID, sVendorID, iItemDetailApplicable, sOptionID) {
    var sVal, sHelpAnchor;

    Claims_ItemRef_Mode = iMode;
    Claims_ItemRef_CustomerID = sCustomerID;
    Claims_ItemRef_VendorID = sVendorID;
    Claims_ItemRef_ItemDetailApplicable = iItemDetailApplicable;
    Claims_ItemRef_OptionID = sOptionID;
    tblClaims_ItemRef = GetObjectByID('Claims_ItemRef_Table');

    sVal = "&nbsp;"
        + "|<input type='checkbox' name='chkClaims_ItemRef_IncludeAll' id='chkClaims_ItemRef_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_ItemRef_Include','chk',this.checked,Claims_ItemRef_Records,true) style='visibility:hidden' />"
        + "|Item Ref. No.|&nbsp;";

    if (Claims_ItemRef_Mode > 0) {
        sHelpAnchor = "javascript:Claims_ItemRef_OpenHelp()"
        sVal += "<a class='AncHomePage' href=" + sHelpAnchor + ">ADD</a>&nbsp;"
                + "<img id='img_Claims_ItemRef_AddHelpIcon' name='img_Claims_ItemRef_AddHelpIcon' "
                    + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
                    + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a Item...' onclick=" + sHelpAnchor + " />"
                    + "&nbsp;";

        if (Claims_ItemRef_ItemDetailApplicable > 0) {
            sVal += "|&nbsp;";
        }
    }
    // ------- Put Heading ---------------------------------------------
    Claims_ItemRef_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_ItemRef_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_ItemRef_ListIndex) return;
    Claims_ItemRef_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_ItemRef, iNewIndex, Claims_ItemRef_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_ItemRef_putHeading(sHeading) {
    if (tblClaims_ItemRef == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_ItemRef.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_ItemRef.insertRow(Claims_ItemRef_Records);
        Claims_ItemRef_Records++;
    }
    Claims_ItemRef_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_ItemRef_Cols = aCells.length;
    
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


function Claims_ItemRef_addItem(sRowID, sCustRefNo, sCustRefNoPO, sCustRefNoSamp, iSelected, sDefaultImageRowID) {
    if (tblClaims_ItemRef == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, blnWarehouseInsp=false;

    Claims_ItemRef_Cols = 3;
    if (Claims_ItemRef_ItemDetailApplicable > 0)
        Claims_ItemRef_Cols++;

    if( !sRowID.trim().startsWith('New')) blnWarehouseInsp = true;

    iRow = Claims_ItemRef_Records;
    objRow = tblClaims_ItemRef.insertRow(iRow);
    Claims_ItemRef_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < Claims_ItemRef_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_ItemRef_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_ItemRef_NoPO_" + iRow + "' name='hdClaims_ItemRef_NoPO_" + iRow + "' value='" + sCustRefNoPO + "' />"
		            + "<input type='hidden' id='hdClaims_ItemRef_NoSample_" + iRow + "' name='hdClaims_ItemRef_NoSample_" + iRow + "' value='" + sCustRefNoSamp + "' />"
            		+ "<input type='hidden' id='hdClaims_ItemRef_RowID_" + iRow + "' name='hdClaims_ItemRef_RowID_" + iRow + "' value='" + sRowID + "'  />";
                break;
                
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkClaims_ItemRef_Include_" + iRow + "' name='chkClaims_ItemRef_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (Claims_ItemRef_Mode > 0 ? "" : " disabled ") + " />";
                break;


            case 2:             // Item Ref
                objCell.colSpan = "2";
                sHTML = "<input type='text' id='txtClaims_ItemRef_NoValue_" + iRow + "' name='txtClaims_ItemRef_NoValue_" + iRow + "' value='" + sCustRefNo + "' readonly class = 'InputNoBorder questext2' style = 'background-color: transparent; width:100%;' />";
                break;

            case 3:             // Item Details    
                sHTML = "&nbsp;";
                if (blnWarehouseInsp) {
                    sHTML = "&nbsp;<img name='imgIsApplicability_" + iRow + "' id='imgIsApplicability_" + iRow + "' "
                        + " style='cursor:pointer;'"
                        + " onclick=javascript:Claims_ItemRef_OpenQualityControl(" + iRow + ",'" + sRowID + "','" + sCustRefNoPO + "','" + sCustRefNoSamp + "','" + sDefaultImageRowID + "') src='" + jRootPath + "/sysImages/icon_toolbox.gif' />";
                }
                break;

            default: 		// Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2) ? "80%" : "1%");
        sAlign = ((i == 0) ? "right" : ((i == 1) ? "center" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_ItemRef_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_ItemRef_Mode > 0 && Claims_ItemRef_Records > Claims_ItemRef_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_ItemRef_IncludeAll', 'chk', 'visibility', sVal);
    Claims_ItemRef_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function Claims_ItemRef_OpenHelp() {
    var sSearchOn = '';
    sSearchOn = " Hdr.CustomerID='" + Claims_ItemRef_CustomerID + "'";
    sSearchOn += " And Hdr.VendorID='" + Claims_ItemRef_VendorID + "'";

    jsOpenHelp("243", "hdClaims_ItemRef_AddRowDs", "hdClaims_ItemRef_AddRowID", "btnClaims_ItemRef_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
 function Claims_ItemRef_HelpSelected()
   {
    var i, arr, jItemRefID, jItemRefDs, sCustRefNoPO = "", sCustRefNoSamp = "";
    jItemRefDs = GetValueByID('hdClaims_ItemRef_AddRowDs');
    jItemRefID = GetValueByID('hdClaims_ItemRef_AddRowID');
    if (IsBlank(jItemRefID)) return;
    SetValueByID('hdClaims_ItemRef_AddRowID', '', ''); SetValueByID('hdClaims_ItemRef_AddRowDs', '', '');
            
    jItemRefDs = strTrans(strTrans(jItemRefDs, "'", "&#39;"),'//','/');
    jItemRefID = strTrans(jItemRefID,'//','/');
    arr = jItemRefID.split("|");

    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_ItemRef_Heading_Rows; i < Claims_ItemRef_Records; i++) {
        if ((getNumeric(arr[1]) < 1 && allTrim(GetValueByID("hdClaims_ItemRef_NoPO_" + i, "")) == allTrim(arr[0])) || (getNumeric(arr[1]) > 0 && allTrim(GetValueByID("hdClaims_ItemRef_NoSample_" + i, "")) == allTrim(arr[0])))
            {
                Claims_ItemRef_SetIndex(i);
                SetValueByID('chkClaims_ItemRef_Include_' + i, 'chk', true);
                return false;
            }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (arr.length < 2 || getNumeric(arr[1]) < 1) { sCustRefNoPO = arr[0]; }
    else { sCustRefNoSamp = arr[0]; }
    
    Claims_ItemRef_addItem('New' + Claims_ItemRef_Records, jItemRefDs, sCustRefNoPO, sCustRefNoSamp, 1,'');
    // -------------------------------------------------------------------

 }
 // --------------------------------------------------------------------------------------

 // --- Save -----------------------------------------------------------------------------
function Claims_ItemRef_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_ItemRef_SaveDtl', '', '');

    for (i = Claims_ItemRef_Heading_Rows; i < Claims_ItemRef_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_ItemRef_RowID_' + i)
            + '|' + GetValueByID('txtClaims_ItemRef_NoValue_' + i)
            + '|' + GetValueByID('hdClaims_ItemRef_NoPO_' + i)
            + '|' + GetValueByID('hdClaims_ItemRef_NoSample_' + i)
            + '|' + (GetValueByID('chkClaims_ItemRef_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_ItemRef_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// --- Build Customer Item Ref String ---------------------------------------------------
function Claims_ItemRef_CustomerItemRefString() {
    var i, strItemDetail = '';

    for (i = Claims_ItemRef_Heading_Rows; i < Claims_ItemRef_Records; i++) {
        if(GetValueByID('chkClaims_ItemRef_Include_' + i, 'chk')) {
            strItemDetail += ((strItemDetail == '') ? "" : ",")
                        + "'" + allTrim(GetValueByID('txtClaims_ItemRef_NoValue_' + i)) + "'";
        }
    }
    
    return strItemDetail;
}
// --------------------------------------------------------------------------------------

function Claims_ItemRef_OpenQualityControl(jIdx, sCSRowID, sPOHdrID, sSmplHdrID, sDefaultImageRowID) {
    if (sPOHdrID.trim() == '' && sSmplHdrID.trim() == '') return;
    var sVal = '', sCaption = '', iApplicability = 0;
    
    sVal = '' + jRootPath + '/Claims/Claims_Item_QualityControl.aspx?OptionID=' + Claims_ItemRef_OptionID + '&CSRowID=' + sCSRowID + ''
        + '&rowIndex=' + jIdx + '&POHdrID=' + sPOHdrID + ''
        + '&SampleHdrID=' + sSmplHdrID + '&intMode=' + Claims_ItemRef_Mode
        + '&ClaimAmt=' + GetValueByID('txtTotalClaimAmt')
        + '&DefaultPO=' + GetValueByID('hdClaims_PO_PONo_1')
        +'&DefaultPOID=' + GetValueByID('hdClaims_PO_PORowID_1') + '';

    sCaption = "Warehouse Inspection";
    jsC1Window_Show(sVal, sCaption, 1, false, true, 1200, 750);

//    OpenFormParamEx(jRootPath + '/Claims/Claims_Item_QualityControl.aspx', sVal, "_blank", "toolbar=no, status=yes, scrollbars=yes", 0);

}

// ================================================================================================