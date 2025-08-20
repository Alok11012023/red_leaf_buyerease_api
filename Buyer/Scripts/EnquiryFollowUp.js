// ============= Constants ========================================================================
//------ Constants ------//
var tblFollowUp = null;
var FollowUp_Cols = 0;
var FollowUp_Heading_Rows = 0;
var FollowUp_Records = 0;
var FollowUp_ListIndex = -1;
var FollowUp_OptionID = '';
var FollowUp_UserID = '';

function FollowUp_setVars(sOptionID, iScreenType, iUserType, sUserID) 
 {
    var sVal;
    FollowUp_OptionID = sOptionID;
    FollowUp_UserType = iUserType;
    FollowUp_UserID = sUserID;
    tblFollowUp = GetObjectByID('FollowUp_Table');
    
    // ------- Put Heading ---------------------------------------------
    FollowUp_Cols = 8;

    sVal = "&nbsp;Sr.No.&nbsp;|&nbsp;"
        + "|&nbsp;Date&nbsp;|&nbsp;Buyer Comment&nbsp;"
        + "|&nbsp;Company Comment&nbsp;|&nbsp;Next FollowUp </br>Date&nbsp;|&nbsp;Attachment&nbsp;"
        + "|&nbsp;&nbsp;Digitals&nbsp;&nbsp;";
    FollowUp_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function FollowUp_SetIndex(iNewIndex) {
    if (iNewIndex == FollowUp_ListIndex) return;
    FollowUp_ListIndex = iNewIndex;
    jsTableSelectRow(tblFollowUp, iNewIndex, FollowUp_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
// --- Column Headings ------------------------------------------------------------------
function FollowUp_putHeading(sHeading) {
    if (tblFollowUp == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

	jsTableClearRows(objRow);

	objRow = tblFollowUp.rows[0];
	if (objRow == undefined) {
	    objRow = tblFollowUp.insertRow(FollowUp_Records);
	    FollowUp_Records++;
	}
	FollowUp_Heading_Rows++;

	aCells = sHeading.split("|");

	for (i = 0, iCol = 0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(iCol++);
	    objCell.innerHTML = "<span class='NinePX Bold'>" + aCells[i] + "</span>";
	    objCell.style.height = '25px';
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, (i==2?0:1), (i==7?1:0), 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
// --------------------------------------------------------------------------------------

// --- Add Item Row ---------------------------------------------------------------------
function FollowUp_addItem(sRowID, sBuyerComment, sCompanyComment, iAttachmentCount, iDigitalCount, sDate, sNextDate) 
{
    if (tblFollowUp == null) return;
    
    var i, iCol, iRow, sRowID, iVal, sVal, sVal1, sVal2, sHTML, sAlign, iWidth, objRow, objCell;

    var butup, bShow, bAny, bCan, sFld = '', aCells, aComps, arrOpt, arrOptCol, j, iOpt;

    iRow = FollowUp_Records;
    objRow = tblFollowUp.insertRow(iRow);
    FollowUp_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;        

    for (i = 0, iCol = 0; i < FollowUp_Cols; i++) {
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - FollowUp_Heading_Rows + 1) + ".&nbsp;"
                    + "<input type='hidden' id='hdFollowUp_pRowID_" + iRow + "' name='hdFollowUp_pRowID_" + iRow + "' value='" + sRowID + "' />"
                    + "<input type='hidden' id='hdFollowUp_imgArray_" + iRow + "' name='hdFollowUp_imgArray_" + iRow + "' value='" + imgArray + "' />";
                break;

            case 1:             // Include
                sHTML = "<input type='checkbox' id='chkFollowUp_Select_" + iRow + "' checked=true name='chkFollowUp_Select_" + iRow + "' value='1' />";                
                break;

            case 2:             // FollowUp Date                
                sHTML = JSGetC1DateTextHTML("txtFollowUp_Date_" + iRow, "hdFollowUp_Date_" + iRow, (IsBlank(sDate) ? GetSystemDateV5(0) : sDate), 0, true, true, 0, true, "", "OnMouseOver", "OnMouseOver", "", ""); 
                break;

            case 3:             // Buyer Comment              
                sHTML = "<input type='text' id='txtFollowUp_BuyerComment_" + iRow + "' name='txtFollowUp_BuyerComment_" + iRow + "' "
                        + " value='" + strTrans(sBuyerComment, "'", "&#39;") + "' class='InputNoBorder questext2' style='width: 99%; background-color: transparent;' />";
                break;

            case 4:             // Company Comment
                sHTML = "<input type='text' id='txtFollowUp_CompanyComment_" + iRow + "' name='txtFollowUp_CompanyComment_" + iRow + "' "
                        + " value='" + strTrans(sCompanyComment, "'", "&#39;") + "' class='InputNoBorder questext2' style='width: 99%; background-color: transparent;' />";
                break;

            case 5:             // Next FollowUp Date                
                sHTML = JSGetC1DateTextHTML("txtNextFollowUp_Dt_" + iRow, "txtNextFollowUp_Dt_" + iRow, sNextDate, 0, true, false, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 6:             // Attachment Count
                sHTML = '';
                sVal = jRootPath + "/sysImages/" + ((iAttachmentCount < 1) ? "icon_saveallempty.gif" : "icon_saveall.gif");
                sVal1 = iAttachmentCount + " Enclosures";
                sVal2 = "javascript:jsCallMasterForm(\"ENCLOSURES\", \"" + sRowID + "\", \"98\", \"\", \"301026000\")";
                if (sRowID.substring(0, 3) != 'New')
                    sHTML = "<img style='cursor: pointer'  alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                break;

            case 7:             // Digital Count
                if (sRowID.substring(0, 3) != 'New') {
                    sVal2 = "javascript:jsCallMasterForm(\"ENCLOSURES\", \"" + sRowID + "\", \"97\", \"\", \"301026000\")";
                    if (iDigitalCount > 0)
                        sHTML = "<a class='questions Bold' href=javascript:ShowImages(1," + (iRow - 1) + ")>" + iDigitalCount + "</a>";
                    else
                        sHTML = "<span class='questions'>" + iDigitalCount + "</span>";
                    //sHTML += "<span style='float:right;'><a class='questions' href=javascript:Upload_FollowUpImages('" + sRowID + "')>[Add]</a>&nbsp;</span>";
                    sHTML += "<span style='float:right;'><a class='questions' href='" + sVal2 + "'>[Add]</a>&nbsp;</span>";
                }

                break;

            default: 		// Any column
                sHTML = i;
                break;
        } // switch


        objCell.innerHTML = sHTML;

        iWidth = (i == 0 || i == 1 || i == 2 || i == 5 || i == 6 || i == 7 ? "1%" : "20%");
        
        sAlign = (i == 0 || i == 6 || i == 7) ? "center" : "left";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "center", iWidth);
        jsTableSetCellBorder(objCell, (i==2?0:1), (i==7)?1:0, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "FollowUp_SetIndex(" + iRow + ");");

}
// --------------------------------------------------------------------------------------
// ================================================================================================


// ===================== Validate & Save Calendar ===============================================


function FollowUp_Save() {
    var str = '', bInclude;

    for (i = FollowUp_Heading_Rows; i < FollowUp_Records; i++) {
        bInclude = GetValueByID('chkFollowUp_Select_' + i, 'chk');
        if (GetValueByID('hdFollowUp_pRowID_' + i, '').indexOf('New') > -1 && (!bInclude || (IsBlank(GetValueByID('txtFollowUp_BuyerComment_' + i, '')) && IsBlank(GetValueByID('txtFollowUp_CompanyComment_' + i, '')))))
            continue;        

        str += (IsBlank(str) ? "" : "|~!");
        
        str += GetValueByID('hdFollowUp_pRowID_' + i, '');        
        str += '|' + GetValueByID('txtFollowUp_Date_' + i, '');
        str += '|' + GetValueByID('txtFollowUp_BuyerComment_' + i, '');
        str += '|' + GetValueByID('txtFollowUp_CompanyComment_' + i, '');
        str += '|' + ((bInclude) ? 1 : 0);
        str += '|' + GetValueByID('txtNextFollowUp_Dt_' + i, '');
    }
    
    SetValueByID('hdFollowUp_Save', '', str);
    return !IsBlank(str);
}
// ============================================================================================== /

// ============= Add An Task Row ==============================================================
function FollowUp_AddNewRow() {
    FollowUp_addItem('New' + FollowUp_Records, '', '', '', '','','');
    FollowUp_SetIndex(FollowUp_Records - 1);
}
// ================================================================================================
