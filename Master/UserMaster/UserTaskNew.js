// ============= Constants ========================================================================
//------ Constants ------//
var tblUserTask = null;
var UserTask_Cols = 0;
var UserTask_Heading_Rows = 0;
var UserTask_Records = 0;

var UserTask_ListIndex = -1;
var UserTask_UserCombo = '';
var UserTask_OptionID = '';
var UserTask_UserID = '';

function UserTask_setVars(sOptionID, iScreenType, iUserType, sUserCombo, sUserID) 
 {
    var sVal;
    UserTask_OptionID = sOptionID;
    UserTask_UserType = iUserType;
    UserTask_UserCombo = sUserCombo;
    UserTask_UserID = sUserID;
    tblUserTask = GetObjectByID('TaskList_Table');
    
    // ------- Put Heading ---------------------------------------------
    UserTask_Cols = 13;

    sVal = "&nbsp;Sr.No.&nbsp;"
        + "|&nbsp;Task&nbsp;|&nbsp;Task Descriptioin&nbsp;"
        + "|&nbsp;Customer&nbsp;|&nbsp;Department&nbsp;"
        + "|&nbsp;Start Date&nbsp;|&nbsp;Start Time&nbsp;|&nbsp;Target Date&nbsp;|&nbsp;Target Time&nbsp;|&nbsp;Completion Date&nbsp;|&nbsp;Completion Time&nbsp;"
        + "|&nbsp;User&nbsp;"
        + "|&nbsp;Remove&nbsp;";
    UserTask_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= INTERNAL =========================================================================
function UserTask_SetIndex(iNewIndex) {
    if (iNewIndex == UserTask_ListIndex) return;
    UserTask_ListIndex = iNewIndex;
    jsTableSelectRow(tblUserTask, iNewIndex, UserTask_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
// --- Column Headings ------------------------------------------------------------------
function UserTask_putHeading(sHeading) {
    if (tblUserTask == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

	jsTableClearRows(objRow);

	objRow = tblUserTask.rows[0];
	if (objRow == undefined) {
	    objRow = tblUserTask.insertRow(UserTask_Records);
	    UserTask_Records++;
	}
	UserTask_Heading_Rows++;

	aCells = sHeading.split("|");

	for (i = 0, iCol = 0; i < aCells.length; i++) {
	    objCell = objRow.insertCell(iCol++);
	    objCell.innerHTML = "<span class='NinePX Bold'>" + aCells[i] + "</span>";
	    objCell.style.height = '25px';
		jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
		jsTableSetCellBorder(objCell, 1, 0, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
// --------------------------------------------------------------------------------------

// --- Add Item Row ---------------------------------------------------------------------
function UserTask_addItem(sRowID, sTaskID, sTaskName, sTaskDescr, sCustomerID, sCustomer, sDepID, sDepartment, sUserID, sStartTime, sCompletionTime, sStartDate, sTargetTime, sTargetDate, sCompletionDate) 
{
    if (tblUserTask == null) return;
    
    var i, iCol, iRow, sRowID, iVal, sVal, sVal1, sVal2, sHTML, sAlign, iWidth, objRow, objCell;

    var butup, bShow, bAny, bCan, sFld = '', aCells, aComps, arrOpt, arrOptCol, j, iOpt;

    iRow = UserTask_Records;
    objRow = tblUserTask.insertRow(iRow);
    UserTask_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;        

    for (i = 0, iCol = 0; i < UserTask_Cols; i++) {
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: 			// Sr. No.
                sHTML = (iRow - UserTask_Heading_Rows + 1) + ".&nbsp;"
				    + "<input type='hidden' id='hdUserTask_TaskID_" + iRow + "' name='hdUserTask_TaskID_" + iRow + "' value='" + sTaskID + "' />"
				    + "<input type='hidden' id='hdUserTask_CustomerID_" + iRow + "' name='hdUserTask_CustomerID_" + iRow + "' value='" + sCustomerID + "' />"
				    + "<input type='hidden' id='hdUserTask_DepID_" + iRow + "' name='hdUserTask_DepID_" + iRow + "' value='" + sDepID + "' />"
                    + "<input type='hidden' id='hdUserTask_UserID_" + iRow + "' name='hdUserTask_UserID_" + iRow + "' value='" + sUserID + "' />"
                    + "<input type='hidden' id='hdUserTask_pRowID_" + iRow + "' name='hdUserTask_pRowID_" + iRow + "' value='" + sRowID + "' />";
                break;

            case 1:             // Task Name                
                sHTML = "<input type='text' id='txtUserTask_TaskName_" + iRow + "' name='txtUserTask_TaskName_" + iRow + "' readonly "
                        + " value='" + sTaskName + "' class='Task InputNoBorder questext2' style='width: 90%; background-color: transparent;' />";

                sHTML += "<IMG style='CURSOR: pointer;float:right;' onclick=jsOpenHelp('328','txtUserTask_TaskName_" + iRow +"','hdUserTask_TaskID_" + iRow + "','','numVal8=1',-1,1) alt='' src='" + jRootPath + "/sysImages/file.gif' name='imgHelp' TabIndex='25'>&nbsp;";
                break;

            case 2:             // Task Descr                
                sHTML = "<input type='text' id='txtUserTask_TaskDescr_" + iRow + "' name='txtUserTask_TaskDescr_" + iRow + "' "
                        + " value='" + sTaskDescr + "' class='InputNoBorder questext2' style='width: 99%; background-color: transparent;' />";
                break;

            case 3:             // Customer
                sHTML = "<input type='text' id='txtUserTask_Customer_" + iRow + "' name='txtUserTask_Customer_" + iRow + "' readonly onchange=OnCustomerHelpSelected(" + iRow + ") "
                        + " readonly value='" + sCustomer + "' class='InputNoBorder questext2' style='width: 90%; background-color: transparent;' />";

                sHTML += "<IMG style='CURSOR: pointer;float:right;' onclick=OpenCustomerHelp(" + iRow + ") alt='' src='" + jRootPath + "/sysImages/file.gif' name='imgHelp' TabIndex='25'>&nbsp;";
                sHTML += "<input type='hidden' id='hdUserTask_DepCount_" + iRow + "' name='hdUserTask_DepCount_" + iRow + "' value='' />";
                break;

            case 4:             // Department
                sHTML = "<input type='text' id='txtUserTask_Dept_" + iRow + "' placeholder='' name='txtUserTask_Dept_" + iRow + "' onchange=OnDepartmentHelpSelected(" + iRow + ") "
                        + " readonly value='" + sDepartment + "' class='InputNoBorder questext2' style='width: 90%; background-color: transparent;' />";

                sHTML += "<IMG style='CURSOR: pointer;float:right;' onclick=OpenDepartmentHelp(" + iRow + ") alt='' src='" + jRootPath + "/sysImages/file.gif' name='imgHelp' TabIndex='25'>&nbsp;";
                break;                 
            
            case 5:             // Start Date
                sHTML = JSGetC1DateTextHTML("txtUserTask_StartDate_" + iRow, "hdUserTask_StartDate_" + iRow, sStartDate, 0, true, true, 0, true, "ValidateStartDate(" + iRow + ")", "OnMouseOver", "OnMouseOver", "", "");
                break;
                
            case 6:             // Start Time 
                sHTML = "<input type='text' id='txtUserTask_StartTime_" + iRow + "' maxLength='5' title='24 hrs. Format' placeholder='00:00' name='txtUserTask_StartTime_" + iRow + "' "
                        + " value='" + sStartTime + "' onblur=checkTime(this,0) class='InputNoBorder questext2' style='width: 37px; background-color: transparent;' />";
                break;

            case 7:             // Target Date
                sHTML = JSGetC1DateTextHTML("txtUserTask_TargetDate_" + iRow, "hdUserTask_TargetDate_" + iRow, sTargetDate, 0, true, true, 0, true, "ValidateTargetDate(" + iRow + ")", "OnMouseOver", "OnMouseOver", "", "");
                break;
                
            case 8:             // Target Time 
                sHTML = "<input type='text' id='txtUserTask_TargetTime_" + iRow + "' maxLength='5' title='24 hrs. Format' placeholder='00:00' name='txtUserTask_TargetTime_" + iRow + "' "
                        + " value='" + sTargetTime + "' onblur=checkTime(this,0) class='InputNoBorder questext2' style='width: 37px; background-color: transparent;' />";
                break;

            case 9:             // Completion Date
                sHTML = JSGetC1DateTextHTML("txtUserTask_CompletionDate_" + iRow, "hdUserTask_CompletionDate_" + iRow, sCompletionDate, 0, true, false, 0, true, "ValidateCompletionDate(" + iRow + ")", "OnMouseOver", "OnMouseOver", "", "");
                break;

            case 10:             // Completion Time
                sHTML = "<input type='text' id='txtUserTask_CompletionTime_" + iRow + "' maxLength='5' title='24 hrs. Format' placeholder='00:00' name='txtUserTask_CompletionTime_" + iRow + "' "
                        + " value='" + sCompletionTime + "' onblur=checkTime(this,0) class='InputNoBorder questext2' style='width: 37px; background-color: transparent;' />";
                break;
                          
            case 11:             // User                
                sHTML = jsBuildComboString("cboUserTask_User_" + iRow + "", UserTask_UserCombo, sUserID, 1, "90%", true, "");
                break;

            case 12:            // Remove
                sHTML = "<input type='checkbox' id='chkUserTask_Remove_" + iRow + "' name='chkUserTask_Remove_" + iRow + "' value='1' />";
                break;

            default: 		// Any column
                sHTML = i;
                break;
        } // switch


        objCell.innerHTML = sHTML;

        iWidth = (i==1 || i==2 || i==3 || i==4 || i==11 ? "10%":"1%");
        sAlign = ((i < 2 || i == 3) ? "right" : ((i == 5 || i == 6 || i==7) ? "center" : "left"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 1, 0, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "UserTask_SetIndex(" + iRow + ");");

        

}
// --------------------------------------------------------------------------------------
// ================================================================================================

//function BindTaskSearch(id, iRow) {
//    $('#txtUserTask_TaskName_1').autocomplete({
//        source: function (request, response) {
//            $.ajax({
//                url: 'UserTaskNew.aspx/GetTaskList',
//                data: request,
//                dataType: 'json',
//                type: 'POST',
//                contentType: 'application/json; charset=utf-8',
//                success: function (data) {
//                    response($.map(data.d, function (item) {
//                        return {
//                            label: item.split('|')[0],
//                            val: item.split('|')[1]
//                        }
//                    }))
//                },
//                error: function (response) {
//                    alert(response.responseText);
//                },
//                failure: function (response) {
//                    alert(response.responseText);
//                }
//            });
//        },
//        select: function (e, i) {
//            $('#hdUserTask_TaskID_' + iRow).val(i.item.val);
//        },
//        minLength: 1
//    })    
//};

// ===================== Validate & Save Calendar ===============================================

function ValidateStartDate(iRow) {
    var sDt = "UserTask_StartDate_" + iRow;
    var cDt = "txtUserTask_CompletionDate_" + iRow;
    var tDt = "txtUserTask_TargetDate_" + iRow;
    var oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 1);

    var CompletedDate = GetValueByID(cDt);
    if (!IsBlank(CompletedDate) && !IsBlank(oDt.value) && compareDateV5(oDt.value, CompletedDate, 0) > 0) {
        alert('Start Date can not be beyond Completed Date.');
        SetValueByID("txt" + sDt, '', CompletedDate);
        SetValueByID("hd" + sDt, '', CompletedDate);
    }

    var TargetDate = GetValueByID(tDt);
    if (!IsBlank(TargetDate) && !IsBlank(oDt.value) && compareDateV5(oDt.value, TargetDate, 0) > 0) {
        alert('Start Date can not be beyond Target Date.');
        SetValueByID("txt" + sDt, '', TargetDate);
        SetValueByID("hd" + sDt, '', TargetDate);
    }
}

function ValidateTargetDate(iRow) {
    var sDt = "txtUserTask_StartDate_" + iRow;    
    var tDt = "UserTask_TargetDate_" + iRow;
    var oDt = GetObjectByID("txt" + tDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + tDt, 0, 1);

    var StartDate = GetValueByID(sDt);
    if (!IsBlank(StartDate) && !IsBlank(oDt.value) && compareDateV5( StartDate, oDt.value, 0) > 0) {
        alert('Target Date can not be earlier than Start Date.');
        SetValueByID("txt" + tDt, '', StartDate);
        SetValueByID("hd" + tDt, '', StartDate);
    }
}

function ValidateCompletionDate(iRow) {
    var sDt = "txtUserTask_StartDate_" + iRow;
    var cDt = "UserTask_CompletionDate_" + iRow;
    var oDt = GetObjectByID("txt" + cDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + cDt, 0, 0);

    var StartDate = GetValueByID(sDt);
    if (!IsBlank(StartDate) && !IsBlank(oDt.value) && compareDateV5(StartDate, oDt.value, 0) > 0) {
        alert('Completion Date can not be earlier than Start Date.');
        SetValueByID("txt" + cDt, '', StartDate);
        SetValueByID("hd" + cDt, '', StartDate);
    }
}

function UserTask_Save() {
    var str = '', strVal = '', iActivityType, iActivityCount = 0, bVal = false, bIsRemove;
    if (GetDepCount() > 0)
        return false;

    for (i = UserTask_Heading_Rows; i < UserTask_Records; i++) {
        bIsRemove = GetValueByID('chkUserTask_Remove_' + i, 'chk');
        if (GetValueByID('hdUserTask_pRowID_' + i, '').indexOf('New') > -1 && (bIsRemove || IsBlank(GetValueByID('hdUserTask_TaskID_' + i, ''))))
            continue;        

        str += (IsBlank(str) ? "" : "|~!");
        
        str += GetValueByID('hdUserTask_pRowID_' + i, '');

        str += '|' + GetValueByID('hdUserTask_TaskID_' + i, '');
        str += '|' + GetValueByID('txtUserTask_TaskName_' + i, '');
        str += '|' + GetValueByID('txtUserTask_TaskDescr_' + i, '');
        str += '|' + GetValueByID('hdUserTask_CustomerID_' + i, '');
        str += '|' + GetValueByID('txtUserTask_Customer_' + i, '');
        str += '|' + GetValueByID('hdUserTask_DepID_' + i, '');
        str += '|' + GetValueByID('txtUserTask_Dept_' + i, '');
        str += '|' + GetValueByID('txtUserTask_StartTime_' + i, '');
        str += '|' + GetValueByID('txtUserTask_StartDate_' + i, '');
        str += '|' + GetValueByID('txtUserTask_TargetTime_' + i, '');
        str += '|' + GetValueByID('txtUserTask_TargetDate_' + i, '');
        str += '|' + GetValueByID('txtUserTask_CompletionTime_' + i, '');
        str += '|' + GetValueByID('txtUserTask_CompletionDate_' + i, '');        
        str += '|' + GetValueByID('cboUserTask_User_' + i, '');        
        str += '|' + ((bIsRemove) ? 0 : 1);        
    }
    
    SetValueByID('hdUserTask_Save', '', str);
    return !IsBlank(str);
}
// ============================================================================================== /

// ============= Add An Task Row ==============================================================
function UserTask_AddNewRow() {
    UserTask_addItem('New' + UserTask_Records, '', '', '', '', '', '', '', UserTask_UserID, '', '','','','','');
    UserTask_SetIndex(UserTask_Records - 1);
}

function OpenCustomerHelp(iRow) {
    jsOpenHelp('230','txtUserTask_Customer_' + iRow,'hdUserTask_CustomerID_' + iRow,'','',-1,1,'',0,'','','','',1);
}

function OnCustomerHelpSelected(iRow) {    
    var count = UserTaskNew.GetDepartmentCount(GetValueByID('hdUserTask_CustomerID_' + iRow)).value;
    SetValueByID('hdUserTask_DepCount_' + iRow, '', count);
}

function OpenDepartmentHelp(iRow) { 
    jsOpenHelp('10','txtUserTask_Dept_' + iRow ,'hdUserTask_DepID_' + iRow ,'', (!IsBlank(GetValueByID('hdUserTask_CustomerID_' + iRow)) ? " AssoID = '" + GetValueByID('hdUserTask_CustomerID_' + iRow) + "'":''),-1,1,'',0,'','','','',1);
}

function OnDepartmentHelpSelected(iRow) {
    SetValueByID('hdUserTask_DepCount_' + iRow, '', 0);
}

function GetDepCount() {
    var count = 0;
    for (i = UserTask_Heading_Rows; i < UserTask_Records; i++) {
        if (GetValueByID('hdUserTask_DepCount_' + i) > 0) {
            count += GetValueByID('hdUserTask_DepCount_' + i);             
        }
    }
    if (count > 0)
        alert('Please choose department.');
    return count;
}
// ================================================================================================
