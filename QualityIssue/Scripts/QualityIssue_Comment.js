// ============= Constants ========================================================================
//------ Constants ------//
var tblQualityIssue_Comment = null;
var QualityIssue_Comment_Cols = 0;
var QualityIssue_Comment_Heading_Rows = 0;
var QualityIssue_Comment_Records = 0;

var QualityIssue_Comment_ListIndex = -1;
var QualityIssue_Comment_Mode = 0;
var QualityIssue_Comment_Status = 0;
var QualityIssue_Comment_SendIntimation = 0;
var QualityIssue_Comment_QIHdrID = '';
var QualityIssue_Comment_UserID = '';
var QualityIssue_Comment_UserName = '';

function QualityIssue_Comment_setVars(iMode, iScreenType, iStatus, iSendIntimation, sQIHdrID, sUserID, sUserName) {
    var sVal;

    tblQualityIssue_Comment = GetObjectByID('QualityIssue_Comment_Table');
    QualityIssue_Comment_Mode = iMode;
    QualityIssue_Comment_Status = iStatus;
    QualityIssue_Comment_SendIntimation = iSendIntimation;
    QualityIssue_Comment_QIHdrID = sQIHdrID;
    QualityIssue_Comment_UserID = sUserID;
    QualityIssue_Comment_UserName = sUserName;

    QualityIssue_Comment_Cols = 5;

    // ------- Put Heading ---------------------------------------------
    // QualityIssue_Comment_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function QualityIssue_Comment_SetIndex(iNewIndex) {
    if (iNewIndex == QualityIssue_Comment_ListIndex) return;
    QualityIssue_Comment_ListIndex = iNewIndex;
    jsTableSelectRow(tblQualityIssue_Comment, iNewIndex, QualityIssue_Comment_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function QualityIssue_Comment_putHeading(sHeading) {
    if (tblQualityIssue_Comment == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);
    objRow = tblQualityIssue_Comment.rows[0];
    if (objRow == undefined) {
        objRow = tblQualityIssue_Comment.insertRow(QualityIssue_Comment_Records);
        QualityIssue_Comment_Records++;
    }
    QualityIssue_Comment_Heading_Rows++;

    aCells = sHeading.split("|");    

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "30%" : "1%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i == 2) ? 0 : 1), 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function QualityIssue_Comment_addItem(sRowID, sCommentBy, sCommentOn, sCommentString, iVisibility, iViewCount, iOwner) {
    if (tblQualityIssue_Comment == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;

    iRow = QualityIssue_Comment_Records;
    objRow = tblQualityIssue_Comment.insertRow(iRow);
    QualityIssue_Comment_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < QualityIssue_Comment_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 			// Sr. No.
                objCell.style.display = "none";
                sHTML = "<span class='questext2'>" + (iRow - QualityIssue_Comment_Heading_Rows + 1) + ".&nbsp;</span>"
                    + "<input type='hidden' id='hdQualityIssue_Comment_CommentString2_" + iRow + "' name='hdQualityIssue_Comment_CommentString2_" + iRow + "' value='" + sCommentString + "'  />"
                    + "<input type='hidden' id='hdQualityIssue_Comment_Visibility_" + iRow + "' name='hdQualityIssue_Comment_Visibility_" + iRow + "' value='" + iVisibility + "'  />"
                    + "<input type='hidden' id='hdQualityIssue_Comment_ViewCount_" + iRow + "' name='hdQualityIssue_Comment_ViewCount_" + iRow + "' value='" + iViewCount + "'  />"
            		+ "<input type='text' id='hdQualityIssue_Comment_ID_" + iRow + "' name='hdQualityIssue_Comment_ID_" + iRow + "' value='" + sRowID + "'  />";
                break;

            case 1:             // Read / Unread
                if (QualityIssue_Comment_SendIntimation > 0) objCell.style.display = "none";
                if (iViewCount > 0)
                    sVal = "read.gif";
                else sVal = "unread.gif";
                sHTML = "<img id='imgQualityIssue_Comment_ViewCount_" + iRow + "' name='imgQualityIssue_Comment_ViewCount_" + iRow + "' "
                    + " " + ((QualityIssue_Comment_SendIntimation < 1) ? " style='cursor: pointer' onclick='QualityIssue_Comment_setReadUnread(" + iRow + ")' " : "")
                    + " src='" + jRootPath + "/sysImages/" + sVal + "' />";
                break;

            case 2:             // Visibility
                switch (iVisibility) {
                    case 0: sVal = "flag_red.gif"; break;
                    case 1: sVal = "flag_yellow.gif"; break;
                    default: sVal = "flag_grey.gif"; break;
                }
                sHTML = "<img id='imgQualityIssue_Comment_Visibility_" + iRow + "' name='imgQualityIssue_Comment_Visibility_" + iRow + "' "
                    + " " + ((QualityIssue_Comment_Mode > 0 || iOwner > 0) ? " style='cursor: pointer' onclick='QualityIssue_Comment_setFlag(" + iRow + ")' " : "")
                    + " src='" + jRootPath + "/sysImages/" + sVal + "' />";
                break;

            case 3:             // Comment By
                sHTML = "<table cellspacing='0' cellpadding='1' width='100%' border='0'>";
                sHTML += "<tr>";
                sHTML += "<td align='left' class='questext2'>" + sCommentBy + "&nbsp;</td>";
                sHTML += "<td width='1%' align='right'>&nbsp;";
                if (QualityIssue_Comment_Mode > 0) {
                    sHTML += "<img id='imgQualityIssue_Comment_Remove_" + iRow + "' name='imgQualityIssue_Comment_Remove_" + iRow + "' "
                        + " style='cursor: pointer' onclick='QualityIssue_Comment_DeleteComment(" + iRow + ",0)' "
                        + " src='" + jRootPath + "/sysImages/cross.gif' />";
                }
                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += "<tr id='trQualityIssue_Comment_Text_" + iRow + "' name='trQualityIssue_Comment_Text_" + iRow + "'>"
                    + "<td colspan='2' align='left' class='questext2'>";
                if (QualityIssue_Comment_Mode > 0 || iOwner > 0) {
                    sHTML += "<a id='ancQualityIssue_Comment_Text_" + iRow + "' name='ancQualityIssue_Comment_Text_" + iRow + "' class='questions' href='javaScript:QualityIssue_Comment_ChangeMode(" + iRow + ",true)' >";
                }
                sHTML += "" + sCommentString + "</a></td></tr>";
                sHTML += "<tr id='trQualityIssue_Comment_TextArea_" + iRow + "' name='trQualityIssue_Comment_TextArea_" + iRow + "' style='display:none'>"
                    + "<td colspan='2' align='left' class='questext2'>"
                    + "<textarea id='txtQualityIssue_Comment_CommentString_" + iRow + "' name='txtQualityIssue_Comment_CommentString_" + iRow + "' "
                        + " onblur='javaScript:QualityIssue_Comment_UpdateComments(" + iRow + ")' "
                        + " rows='3' class='InputBorder questext2' style='background-color: transparent; width:99%;' >"
                        + "" + sCommentString + "</textarea>"
                    + "</td></tr>";
                sHTML += "</table>";
                break;

            case 4:             // Comment On
                sHTML = "<span class='questext2'>" + sCommentOn + "</span>";
                break;

            default: 		    // Any column
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 3) ? "90%" : "1%");
        sAlign = ((i == 0 || i == 4) ? "right" : ((i == 3) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, 1, 0);

    }   // for
    objRow.setAttribute("onclick", "QualityIssue_Comment_SetIndex(" + iRow + ");"); 	//-- assign listindex --//   
    QualityIssue_Comment_SetIndex(iRow);
}

// ============= Form Functionality ===============================================================
// ------- Set All Comments As Read --------------------------------
function QualityIssue_Comment_setAllRead() {
    var iRow, sVal = '';
    if (IsBlank(QualityIssue_Comment_QIHdrID)) return;
    if (QualityIssue_Comment_SendIntimation > 0) return;

    sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, '', 16, '').value;
    if (sVal == null || IsBlank(sVal)) return;

    for (iRow = QualityIssue_Comment_Heading_Rows; iRow < QualityIssue_Comment_Records; iRow++) {
        SetAttributeByID('imgQualityIssue_Comment_ViewCount_' + iRow, 'html', 'src', jRootPath + "/sysImages/read.gif");
        SetValueByID('hdQualityIssue_Comment_ViewCount_' + iRow, '', 1);
    }
}
// -----------------------------------------------------------------

// ------- Set Read/Unread -----------------------------------------
function QualityIssue_Comment_setReadUnread(iRow) {
    var sRowID, iViewCount, sVal = '';

    sRowID = GetValueByID('hdQualityIssue_Comment_ID_' + iRow);
    if (IsBlank(sRowID)) return;

    iViewCount = getNumeric(GetValueByID('hdQualityIssue_Comment_ViewCount_' + iRow));
    iViewCount = ((iViewCount > 0) ? 0 : 1);

    sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, sRowID, iViewCount + 10, '').value;
    if (sVal == null || IsBlank(sVal)) return;

    sVal = ((iViewCount > 0) ? "read.gif" : "unread.gif");
    SetAttributeByID('imgQualityIssue_Comment_ViewCount_' + iRow, 'html', 'src', jRootPath + "/sysImages/" + sVal);
    SetValueByID('hdQualityIssue_Comment_ViewCount_' + iRow, '', iViewCount);

    return;
}
// -----------------------------------------------------------------

// ------- Set Flag ------------------------------------------------
function QualityIssue_Comment_setFlag(iRow) {
    var sRowID, iVisibility, sVal = '';

    sRowID = GetValueByID('hdQualityIssue_Comment_ID_' + iRow);
    if (IsBlank(sRowID)) return;

    iVisibility = getNumeric(GetValueByID('hdQualityIssue_Comment_Visibility_' + iRow));
    iVisibility--; if (iVisibility < 0) iVisibility = 2;

    sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, sRowID, 2, iVisibility).value;
    if (sVal == null || IsBlank(sVal)) return;

    switch (iVisibility) {
        case 0: sVal = "flag_red.gif"; break;
        case 1: sVal = "flag_yellow.gif"; break;
        default: sVal = "flag_grey.gif"; break;
    }
    SetAttributeByID('imgQualityIssue_Comment_Visibility_' + iRow, 'html', 'src', jRootPath + "/sysImages/" + sVal);
    SetValueByID('hdQualityIssue_Comment_Visibility_' + iRow, '', iVisibility);

    return;
}
// -----------------------------------------------------------------

// ------- Delete Comment ------------------------------------------
function QualityIssue_Comment_DeleteComment(iRow, iCalledFrom) {
    var sRowID, sVal = '';
    if (iCalledFrom < 1 && !confirm('Are you sure to DELETE the comments?')) return;

    sRowID = GetValueByID('hdQualityIssue_Comment_ID_' + iRow);
    if (!IsBlank(sRowID)) {
        sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, sRowID, 7, '').value;
        if (sVal == null || IsBlank(sVal)) return;
    }

    jsSetAttributeByID(tblQualityIssue_Comment.rows[iRow], 'html', 'display', 'none');
    return;
}
// -----------------------------------------------------------------
// ================================================================================================

// ============= Comment Description ==============================================================
// ------- Write a New Comments ------------------------------------
function QualityIssue_Comment_WriteANew() {
    QualityIssue_Comment_addItem('', QualityIssue_Comment_UserName, 'Now', '', 2, 1, 1);
    QualityIssue_Comment_ChangeMode(QualityIssue_Comment_Records - 1, true);
}
// -----------------------------------------------------------------

// ------- Start Typing Comments -----------------------------------
function QualityIssue_Comment_ChangeMode(iRow, bEditable) {
    SetAttributeByID('trQualityIssue_Comment_Text_' + iRow, 'html', 'display', (bEditable ? "none" : ""));
    SetAttributeByID('trQualityIssue_Comment_TextArea_' + iRow, 'html', 'display', (bEditable ? "" : "none"));
    if (bEditable) SetAttributeByID('txtQualityIssue_Comment_CommentString_' + iRow, 'html', 'select', '');
}
// -----------------------------------------------------------------

// ------- Update Comments -----------------------------------------
function QualityIssue_Comment_UpdateComments(iRow) {
    var sRowID, sText, sText2, sVal, sSubTeamIDs;

    sRowID = GetValueByID('hdQualityIssue_Comment_ID_' + iRow);
    sText = GetValueByID('txtQualityIssue_Comment_CommentString_' + iRow);
    sText2 = GetValueByID('hdQualityIssue_Comment_CommentString2_' + iRow);

    if (IsBlank(sText)) {
        if (IsBlank(sRowID)) QualityIssue_Comment_DeleteComment(iRow, 2);
        SetValueByID('txtQualityIssue_Comment_CommentString_' + iRow, '', sText2);
        QualityIssue_Comment_ChangeMode(iRow, false);
        return;
    }

    if (allTrim(sText) == allTrim(sText2)) {
        QualityIssue_Comment_ChangeMode(iRow, false);
        return;
    }

    if (IsBlank(sRowID)) {
        sSubTeamIDs = "";
        if (QualityIssue_Comment_SendIntimation > 0) sSubTeamIDs = QualityIssue_TeamDesc_SelectedSubTeamString();
        sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, sSubTeamIDs, 6, sText).value;
    }
    else {
        sVal = QualityIssueEntry.UpdateCommentInfo(QualityIssue_Comment_QIHdrID, sRowID, 1, sText).value;
    }
    if (sVal == null || IsBlank(sVal)) {
        alert('Could not Update Comments');
        SetAttributeByID('txtQualityIssue_Comment_CommentString_' + iRow, 'html', 'focus', '');
        return;
    }
    if(IsBlank(sRowID))
        SetValueByID('hdQualityIssue_Comment_ID_' + iRow, '', sVal);
    SetValueByID('hdQualityIssue_Comment_CommentString2_' + iRow, '', sText);
    SetValueByID('ancQualityIssue_Comment_Text_' + iRow, 'html', sText);

    QualityIssue_Comment_ChangeMode(iRow, false);
}
// -----------------------------------------------------------------
// ================================================================================================

