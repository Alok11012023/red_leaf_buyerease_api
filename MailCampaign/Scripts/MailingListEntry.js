// ============= Constants ========================================================================
//------ Constants ------//
    var tblMailingListEntry = null;
    var MailingListEntry_Cols = 0;
    var MailingListEntry_Heading_Rows = 0;
    var MailingListEntry_Records = 0;

    var MailingListEntry_ListIndex = -1;
    var MailingListEntry_Mode = 0;

    var MailingListEntry_ItemData = new Array();

    function MailingListEntry_setVars(iMode, iScreenType) {
        var sVal;

        MailingListEntry_Mode = iMode;

        tblMailingListEntry = GetObjectByID('MailingListEntry_Table');
        // ------- Put Heading ---------------------------------------------

        sVal = "S No."
            + "|<input type='checkBox' name='chkMailingListEntry_SelectAll' id='chkMailingListEntry_SelectAll' onclick='MailingListEntry_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
            + "|Email|Name|Company|Phone|Mobile|Fax|Address|Keyword|Enable";

        MailingListEntry_putHeading(sVal);
        // -----------------------------------------------------------------
    }
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function MailingListEntry_SetIndex(iNewIndex) {
    if (iNewIndex == MailingListEntry_ListIndex) return;
    MailingListEntry_ListIndex = iNewIndex;
    jsTableSelectRow(tblMailingListEntry, iNewIndex, MailingListEntry_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function MailingListEntry_putHeading(sHeading) {
    if (tblMailingListEntry == null) return;

    var i, iWidth, objRow, objCell, aCells;

	objRow = tblMailingListEntry.rows[0];
	if (objRow == undefined) {
	    objRow = tblMailingListEntry.insertRow(MailingListEntry_Records);
	    MailingListEntry_Records++;
	}
	MailingListEntry_Heading_Rows++;

	jsTableClearRows(objRow);

	aCells = sHeading.split("|");
	MailingListEntry_Cols = aCells.length;
		
	for (i=0; i < aCells.length; i++) {		
		objCell = objRow.insertCell(i);
		objCell.innerHTML = aCells[i];

		iWidth = ((i < 2 || i == 10) ? "2%" : "12%");
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function MailingListEntry_addItem(sRowID, iSrNo, sEmailID, sDisplayName, sCompanyName, sPhone, sMobile, sFax, sAddress, sKeywords, iRecEnable, sIsInclude) {
    if (tblMailingListEntry == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, aCells;

    iRow = MailingListEntry_Records;
    objRow = tblMailingListEntry.insertRow(iRow);
    MailingListEntry_Records++;

    objRow.setAttribute("id", "trMailingListEntry_" + iRow + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) { sRowID = 'New ' + (iRow - MailingListEntry_Heading_Rows); }

    for (i = 0; i < MailingListEntry_Cols; i++) {
        objCell = objRow.insertCell(i);
       
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = "&nbsp;<span class='questext2'>" + iSrNo + ".</span>&nbsp;";
                sHTML += "<input type='hidden' id='hdMailingListEntry_RowID_" + iRow + "' name='hdMailingListEntry_RowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1:             // Include
                sHTML = "&nbsp;<input type='checkbox' id='chkMailingListEntry_Include_" + iRow + "' name='chkMailingListEntry_Include_" + iRow + "' "
                    + " value='1' " + (sIsInclude ? " checked " : " ") + " "
                    + " " + ((MailingListEntry_Mode > 0) ? "" : " disabled ") + " />&nbsp;";
                break;
            case 2: // Email ID
                sHTML = "<input type='text' id='txtMailingListEntry_EmailID_" + iRow + "' name='txtMailingListEntry_EmailID_" + iRow + "' value='" + sEmailID + "' " 
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 3: //Display Name
                sHTML = "<input type='text' id='txtMailingListEntry_DisplayName_" + iRow + "' name='txtMailingListEntry_DisplayName_" + iRow + "' value='" + sDisplayName + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 4: // Company Name
                sHTML = "<input type='text' id='txtMailingListEntry_CompanyName_" + iRow + "' name='txtMailingListEntry_CompanyName_" + iRow + "' value='" + sCompanyName + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 5: // Phone
                sHTML = "<input type='text' id='txtMailingListEntry_Phone_" + iRow + "' name='txtMailingListEntry_Phone_" + iRow + "' value='" + sPhone + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 6: //Mobile
                sHTML = "<input type='text' id='txtMailingListEntry_Mobile_" + iRow + "' name='txtMailingListEntry_Mobile_" + iRow + "' value='" + sMobile + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 7: //Fax
                sHTML = "<input type='text' id='txtMailingListEntry_Fax_" + iRow + "' name='txtMailingListEntry_Fax_" + iRow + "' value='" + sFax + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 8: // Address
                sHTML = "<input type='text' id='txtMailingListEntry_Address_" + iRow + "' name='txtMailingListEntry_Address_" + iRow + "' value='" + sAddress + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 9: // Keywords
                sHTML = "<input type='text' id='txtMailingListEntry_Keywords_" + iRow + "' name='txtMailingListEntry_Keywords_" + iRow + "' value='" + sKeywords + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " readOnly ") + " maxlength=100 class='InputNoBorder questext' style='background-color: transparent; width:99%;' />";
                break;
            case 10: //Enable
                sHTML = "<input type='checkbox' id='chkMailingListEntry_Enable_" + iRow + "' name='chkMailingListEntry_Enable_" + iRow + "' "
                        + ((MailingListEntry_Mode > 0) ? "" : " disabled ") + " " + ((iRecEnable == 1) ? " checked " : "") + " value='" + sRowID + "' />"
                break;
           default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i < 2 || i == 10) ? "2%" : "12%");
        sAlign = ((i == 0) ? "right" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), ((i != 1) ? 1 : 0), 0, 1);

    }   // for

    objRow.setAttribute("onclick", "MailingListEntry_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkMailingListEntry_SelectAll', 'chk', 'visibility', (MailingListEntry_Mode > 0 && MailingListEntry_Records > MailingListEntry_Heading_Rows + 1 ? "visible" : "hidden"));

     // MailingListEntry_SetIndex(iRow);
 
}
// ================================================================================================

// ============= Save Data ========================================================================
function MailingListEntry_Save() {
    var i, strEmailAddresses = '', jFldSep = "!~|";

    for (i = MailingListEntry_Heading_Rows; i < MailingListEntry_Records; i++) {
        if (GetValueByID('chkMailingListEntry_Include_' + i, 'chk') && IsBlank(GetValueByID('txtMailingListEntry_EmailID_' + i))
                && IsBlank(GetValueByID('txtMailingListEntry_DisplayName_' + i)) && IsBlank(GetValueByID('txtMailingListEntry_CompanyName_' + i))
                && IsBlank(GetValueByID('txtMailingListEntry_Phone_' + i)) && IsBlank(GetValueByID('txtMailingListEntry_Mobile_' + i))
                && IsBlank(GetValueByID('txtMailingListEntry_Fax_' + i)) && IsBlank(GetValueByID('txtMailingListEntry_Address_' + i))
                && IsBlank(GetValueByID('txtMailingListEntry_Keywords_' + i))) {
            alert("Cannot save blank Contacts details\n\nPlease specify Email Address, Phone, Mobile, Fax, or Address!");
            SetAttributeByID('txtMailingListEntry_EmailID_' + i, '', 'focus', '');
            return false;
        }
        strEmailAddresses += (IsBlank(strEmailAddresses) ? "" : "|~!")
	            + GetValueByID('hdMailingListEntry_RowID_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_DisplayName_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_CompanyName_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_EmailID_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_Phone_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_Mobile_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_Fax_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_Address_' + i)
	            + jFldSep + GetValueByID('txtMailingListEntry_Keywords_' + i)
	            + jFldSep + GetValueByID('chkMailingListEntry_Enable_' + i, 'nchk')
	            + jFldSep + GetValueByID('chkMailingListEntry_Include_' + i, 'nchk');
    }

    if (IsBlank(strEmailAddresses)) {
        alert("Please specify Email IDs!");
        return false;
    }

    SetValueByID('hdMailingListEntry_Save', '', strEmailAddresses);
    return true;
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function MailingListEntry_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkMailingListEntry_Include', 'chk', IsChecked, MailingListEntry_Records, false);
}

function MailingListEntry_AddContact() {
    MailingListEntry_addItem('', 0, '', '', '', '', '', '', '', '', 1, 1);

    // --- Focus on New Row ----------------
    MailingListEntry_SetIndex(getInteger(MailingListEntry_Records) - 1);
    SetAttributeByID('txtMailingListEntry_EmailID_' + (getInteger(MailingListEntry_Records) - 1), '', 'focus', '');
}
// ================================================================================================
