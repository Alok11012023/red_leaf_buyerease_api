// ============= Constants ========================================================================
//------ Constants ------//
var tblClaims_PO = null;
var Claims_PO_Cols = 0;
var Claims_PO_Heading_Rows = 0;
var Claims_PO_Records = 0;

var Claims_PO_ListIndex = -1;
var Claims_PO_Mode = 0;
var Claims_PO_CustomerID = '';
var Claims_PO_VendorID = '';
function Claims_PO_setVars(iMode, iScreenType, sCustomerID, sVendorID, sTeam) {
    var sVal;

    Claims_PO_Mode = iMode;
    Claims_PO_CustomerID = sCustomerID;
    Claims_PO_VendorID = sVendorID;
    tblClaims_PO = GetObjectByID('Claims_PO_Table');

    sVal = "&nbsp;|<input type='checkbox' name='chkClaims_PO_IncludeAll' id='chkClaims_PO_IncludeAll' value='1' onclick=SetArrayValueByID('chkClaims_PO_Include','chk',this.checked,Claims_PO_Records,true) style='visibility:hidden' />";
        
    if (Claims_PO_Mode < 1)
    { sVal += "|&nbsp;<span class='questext2'>PO No.†</span>&nbsp;|&nbsp;"; }
    else {
        // PO No.
        sVal += "|&nbsp;<a class=questions href=javascript:jsCallMasterForm('PONAV','301015000') >PO No.† &nbsp;</a>"
            + "|&nbsp;<a class='AncHomePage' href='javascript:Claims_PO_OpenHelp()'>ADD</a>&nbsp;"
            + "<img id='img_Claims_PO_AddHelpIcon' name='img_Claims_PO_AddHelpIcon' "
            + " style='cursor: pointer; visibility:" + (iScreenType > 0 ? "visible" : "hidden") + ";' "
            + " src='" + jRootPath + "/sysImages/help.gif' alt='Select a PO...' onclick='javascript:Claims_PO_OpenHelp()' />&nbsp;";
    }
    sVal += "|&nbsp;Date&nbsp;|&nbsp;" + sTeam + "&nbsp;";
    // ------- Put Heading ---------------------------------------------
    Claims_PO_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function Claims_PO_SetIndex(iNewIndex) {
    if (iNewIndex == Claims_PO_ListIndex) return;
    Claims_PO_ListIndex = iNewIndex;
    jsTableSelectRow(tblClaims_PO, iNewIndex, Claims_PO_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Claims_PO_putHeading(sHeading) {
    if (tblClaims_PO == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblClaims_PO.rows[0];
    if (objRow == undefined) {
        objRow = tblClaims_PO.insertRow(Claims_PO_Records);
        Claims_PO_Records++;
    }
    Claims_PO_Heading_Rows++;

    aCells = sHeading.split("|");
    Claims_PO_Cols = aCells.length;
    
    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2 || i == 5) ? "30%" : ((i == 4) ? "20%" : "1%"));
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function Claims_PO_addItem(sRowID, sBuyerPONo, dPODt, sTeamDescr, sPOID, iSelected) {
    if (tblClaims_PO == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    Claims_PO_Cols = 5;

    iRow = Claims_PO_Records;
    objRow = tblClaims_PO.insertRow(iRow);
    Claims_PO_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
   
    for (i = 0; i < Claims_PO_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Claims_PO_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdClaims_PO_PONo_" + iRow + "' name='hdClaims_PO_PONo_" + iRow + "' value='" + ZeroRemoval(sBuyerPONo, 3) + "' />"
		            + "<input type='hidden' id='hdClaims_PO_PORowID_" + iRow + "' name='hdClaims_PO_PORowID_" + iRow + "' value='" + sPOID + "' />"
            		+ "<input type='hidden' id='hdClaims_PO_ID_" + iRow + "' name='hdClaims_PO_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;
                
            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkClaims_PO_Include_" + iRow + "' name='chkClaims_PO_Include_" + iRow + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + " " + (Claims_PO_Mode > 0 ? "" : " disabled ") + " />";
                break;

            case 2:             // PO No
                objCell.colSpan = "2";
                sHTML = "<a class='AncHomePage XXSmall' href=javascript:jsCallMasterForm('BPO','" + sPOID + "','301015000') >" + sBuyerPONo + "</a>";
                break;

		    case 3:             // Date
		        sHTML = "<input type='text' id='txtClaims_PO_PODate_" + iRow + "' name='txtClaims_PO_PODate_" + iRow + "' value='" + dPODt + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;'  />";
		        break;

		    case 4:             // Team
		        sHTML = "<input type='text' id='txtClaims_PO_TeamDescr_" + iRow + "' name='txtClaims_PO_TeamDescr_" + iRow + "' value='" + sTeamDescr + "' readonly class='InputNoBorder questext2' style='background-color: transparent; width:97%;' />";
		        break;

		    default: 		    // Any column
		        continue;
		        break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 2 || i == 4) ? "30%" : ((i == 3) ? "20%" : "1%"));
        sAlign = ((i == 0) ? "right" : ((i>1) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "Claims_PO_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   

    sVal = (Claims_PO_Mode > 0 && Claims_PO_Records > Claims_PO_Heading_Rows + 1 ? "visible" : "hidden");
    SetAttributeByID('chkClaims_PO_IncludeAll', 'chk', 'visibility', sVal);
    Claims_PO_SetIndex(iRow);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
// --- Open Help ------------------------------------------------------------------------
function Claims_PO_OpenHelp() {
    var sSearchOn = '', sCustomerItemRefString = '';

    sCustomerItemRefString = Claims_ItemRef_CustomerItemRefString();
    if (IsBlank(sCustomerItemRefString)) {
        alert("Please select Item Reference");
        return;
    }
    sSearchOn = " Hdr.CustomerID='" + Claims_PO_CustomerID + "'";
    sSearchOn += " And Hdr.VendorID='" + Claims_PO_VendorID + "'";

    sSearchOn += " And (Hdr.CustomerItemRef in(" + sCustomerItemRefString + ") OR Hdr.ItemBriefDescr in(" + sCustomerItemRefString + ") ) ";
    jsOpenHelp("242", "hdClaims_PO_AddRowDs", "hdClaims_PO_AddRowID", "btnClaims_PO_AddRow", sSearchOn, -1, 6);
}
// --------------------------------------------------------------------------------------

// --- Help Selected --------------------------------------------------------------------
 function Claims_PO_HelpSelected()
   {
    var i, arr, sReturnIDs, sBuyerPONo, dPODt = '';
    sBuyerPONo = GetValueByID('hdClaims_PO_AddRowDs');
    sReturnIDs = GetValueByID('hdClaims_PO_AddRowID');
    if (IsBlank(sReturnIDs)) return;
    SetValueByID('hdClaims_PO_AddRowID', '', ''); SetValueByID('hdClaims_PO_AddRowDs', '', '');
            
    sBuyerPONo = strTrans(strTrans(sBuyerPONo, "'", "&#39;"),'//','/');
    sReturnIDs = strTrans(sReturnIDs,'//','/');
    arr = sReturnIDs.split("|");
    sPORowID = allTrim(arr[0]);
    if (IsBlank(sPORowID)) return;
    // --- Check If Duplicate --------------------------------------------
    for (i = Claims_PO_Heading_Rows; i < Claims_PO_Records; i++) {
        if (allTrim(GetValueByID('hdClaims_PO_PORowID_' + i, "")) == sPORowID)
            {
                Claims_PO_SetIndex(i);
                SetValueByID('chkClaims_PO_Include_' + i, 'chk', true);
                return false;
            }
    }       //for            
    // -------------------------------------------------------------------

    // --- Insert Row ----------------------------------------------------
    if (arr.length > 1 && !IsBlank(arr[1])) dPODt = ConvertDate2String(StringToDateV5(arr[1], 1));
    Claims_PO_addItem('New' + Claims_PO_Records, sBuyerPONo, dPODt, '', sPORowID, 1);
    // -------------------------------------------------------------------

}
 // --------------------------------------------------------------------------------------

 // --- Save -----------------------------------------------------------------------------
function Claims_PO_Save() {
    var i, sSaveStr = '';
    SetValueByID('hdClaims_PO_SaveDtl', '', '');

    for (i = Claims_PO_Heading_Rows; i < Claims_PO_Records; i++) {
        sSaveStr += ((sSaveStr == '') ? '' : '~') + GetValueByID('hdClaims_PO_ID_' + i)
            + '|' + GetValueByID('hdClaims_PO_PORowID_' + i)
            + '|' + GetValueByID('hdClaims_PO_PONo_' + i)
            + '|' + GetValueByID('txtClaims_PO_PODate_' + i)
            + '|' + GetValueByID('txtClaims_PO_TeamDescr_' + i)
            + '|' + (GetValueByID('chkClaims_PO_Include_' + i, 'nchk'));
    }
    SetValueByID('hdClaims_PO_SaveDtl', '', sSaveStr);
    return true;
}
// --------------------------------------------------------------------------------------

// ================================================================================================