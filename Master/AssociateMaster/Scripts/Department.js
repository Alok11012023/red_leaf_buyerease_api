// ============= Constants ========================================================================
//------ Constants ------//
var tblDepartment = null;
var Department_Cols = 0;
var Department_Heading_Rows = 0;
var Department_Records = 0;
var Department_ScreenType = 0;
var Department_ShowTeam = 0;
var Department_ShowCommission = 0;
var Department_ProductCount = 0;

var Department_ListIndex = -1;
var Department_Mode = 0;
var Department_ProductCount = 0;
/*      Team or Commission
    000 - None
    100 - Customer wise
    101 - Customer wise + Product wise
    110 - Dept wise
    111 - Dept wise + Product wise
*/
/*Freight & OverHead*/
var BuyerOverHead_Cols = 5;
var Dept_OverHead_Status = 0;
var Dept_iFreight_Status = 0;
/*Freight & OverHead*/
var Dept_Tax_Status = 0;
var Taxes_Cols = 5;
var Dept_CommissionSetting_Status = 0;

function Department_setVars(iMode, iScreenType, iShowTeam, iShowCommission, iProductCount, FreightStatus, OverheadStatus, TaxStatus, CommissionSettingStatus) {

    var sVal, sAnchor;

    Department_Mode = iMode;
    Department_ScreenType = iScreenType;
    Department_ShowTeam = iShowTeam;
    Department_ShowCommission = iShowCommission;
    Department_ProductCount = iProductCount;
    Dept_OverHead_Status = OverheadStatus;
    Dept_iFreight_Status = FreightStatus;
    Dept_Tax_Status = TaxStatus
    Dept_CommissionSetting_Status = CommissionSettingStatus
    tblDepartment = GetObjectByID('Department_Table');
    
    // ------- Put Heading ---------------------------------------------
    // Add New Feild Export's & Vendor's Overheads AC Brother Customization------------------------By Deepak 16 Dec 2014
    sVal = "S. No."
            + "|<input type='checkBox' name='chkDepartment_SelectAll' id='chkDepartment_SelectAll' onclick='Department_SetArrayValueByID(this.checked)' style='visibility:hidden' />"
            + "|<a class='AncHomePage' href=javascript:jsCallMasterForm('315') >Department</a>"
            + "|Team|Freights|Export's & Vendor's Overhead|Taxes";
    sVal += "|Commision|Commission Setting";
    sVal +="|Projections<br />for year<br /><input type='text' id='txtDeptFiscalYearMsg' name='txtDeptFiscalYearMsg' value='year' readonly "
                    + " style='width:100%; text-align:center; background-color: transparent' class='InputNoBorder questext2 Bold' />";
    
    Department_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function Department_SetIndex(iNewIndex) {
    if (iNewIndex >= Department_Records) return;
    if (iNewIndex == Department_ListIndex) return;
    Department_ListIndex = iNewIndex;
    jsTableSelectRow(tblDepartment, iNewIndex, Department_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function Department_putHeading(sHeading) {
    if (tblDepartment == null) return;

    var i, iCol, iWidth, objRow, objCell, aCells;

    // --- Focus on New Row ----------------
    objRow = tblDepartment.rows[0];
    if (objRow == undefined) {
        objRow = tblDepartment.insertRow(Department_Records);
        Department_Records++;
    }
    Department_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    Department_Cols = aCells.length;

    for (i = 0, iCol = 0; i < Department_Cols; i++) {
        if ((i == 3 && Department_ShowTeam < 1) || (i == 7 && Department_ShowCommission < 1) || (i == 4 && Dept_iFreight_Status < 1) || (i == 5 && Dept_OverHead_Status < 1) || (i == 6 && Dept_Tax_Status < 1) || (i == 8 && Dept_CommissionSetting_Status < 1)) continue;

        objCell = objRow.insertCell(iCol++);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 2) ? "20%" : ((i == 5) ? "25%" : "1%"));
                

        jsTableSetCellFormat(objCell, "bold", "xx-small","center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 1 && i < Department_Cols - 1) ? 1 : 0), 1, 0);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}
function Department_addItem(sDeptID, sDeptDescr, sDeptRowID, iSelected, sBusinessProjection, iTeamMode, sTeamString, iCommisionMode, sCommisionString, iFreights, sOverHeads, sTaxes, sCommSetting) {
    if (tblDepartment == null) return;
   
    var i, iRow, iCol, sRowID, sHTML, sAlign, iWidth, objRow, objCell, aVal;

    iRow = Department_Records;
    objRow = tblDepartment.insertRow(iRow);
    Department_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    sRowID = sDeptRowID;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) 
    { sRowID = 'New_' + Department_Heading_Rows; }

    for (i = 0, iCol = 0; i < Department_Cols; i++) {
        if ((i == 3 && Department_ShowTeam < 1) || (i == 7 && Department_ShowCommission < 1) || (i == 4 && Dept_iFreight_Status < 1) || (i == 5 && Dept_OverHead_Status < 1) || (i == 6 && Dept_Tax_Status < 1) || (i == 8 && Dept_CommissionSetting_Status < 1)) continue;
       
        objCell = objRow.insertCell(iCol++);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (iRow - Department_Heading_Rows + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' id='hdDepartment_DeptDescr_" + iRow + "' name='hdDepartment_DeptDescr_" + iRow + "' value='" + sDeptDescr + "' />"
                      + "<input type='hidden' id='hdDepartment_DeptID_" + iRow + "' name='hdDepartment_DeptID_" + iRow + "' value='" + sDeptID + "' />"
                      + "<input type='hidden' id='hdDepartment_Team_" + iRow + "' name='hdDepartment_DeptID_" + iRow + "' value='" + sTeamString + "' />"
                      + "<input type='hidden' id='hdDepartment_pRowID_" + iRow + "' name='hdDepartment_pRowID_" + iRow + "' value='" + sRowID + "' />";
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chkDepartment_Include_" + iRow + "' name='chkDepartment_Include_" + iRow + "' " + ((Department_Mode < 1) ? " disabled " : "")
                    + " " + ((iSelected == 1) ? " checked " : "") + " value='1' />";
                break;
            case 2:         // Department Description
                sHTML = "<a id='ancDepartment_DeptDescr_" + iRow + "' name='ancDepartment_DeptDescr_" + iRow + "' "
                    + " class='questext2' " + (Product_Mode > 0 ? "" : " disabled ") + " "
                    + " href=javascript:SetCheckBoxByID('chkDepartment_Include_" + iRow + "') >" + sDeptDescr + "</a>&nbsp;";
                break;
            case 3: 			//  Team
                sHTML = "";
                if (sDeptID == '000') break;
                if (iTeamMode == 1) {        /* 111 - Dept + Product wise */
                    if (!IsBlank(sDeptRowID) && !IsBlank(sTeamString))
                        sHTML += "<a class='AncHomePage' href=javascript:TeamAssociate('" + sDeptRowID + "') >" + sTeamString + "</a>";
                }
                else if (iTeamMode == 2) {        /* 000 - None; 110 - Dept wise */
                    sHTML += BuildComboString("cboDepartment_Team_" + iRow, SubTeamArray, sTeamString, Department_Mode, "120px", true,
                                "onchange='javascript:Department_OnTeamComboChanged(" + iRow + ")'", '', '', false);
                    if (Department_ProductCount > 1 && !IsBlank(sDeptRowID))
                        sHTML += "&nbsp;&nbsp;<img style='cursor: pointer' src='../../sysImages/redo.gif' alt='Product wise Teams' onclick=javascript:TeamAssociate('" + sDeptRowID + "') />";
                    objCell.noWrap = "nowrap";
                }
                if (IsBlank(sHTML)) sHTML = "&nbsp;";
                break;
            case 4:
                sHTML = "";
                if (sDeptID == '000') break;
                sHTML = "<input type='text' id='txtFreights_" + iRow + "' name='txtFreights_" + iRow + "' maxLength='10' "
                        + " value='" + iFreights + "' " + ((Department_Mode > 0) ? " onblur='checkMoney(this,0)' " : " readonly ") + " "
                        + " class='InputBorder questext2' style='width:60px; text-align:right' />";
                break;
            case 5:
                sHTML = "";
                if (sDeptID == '000') break;    //Virtual Department
                sHTML = ExportNVendorOverHead(iRow, sOverHeads);
                break; 
            case 6:
                sHTML = CreateTaxTable(iRow);
                break; 
            case 7: 			//  Commissions %age & Lead Time
                sHTML = "";
                if (sDeptID == '000') break;    //Virtual Department

                if (iCommisionMode == 1) {        /* 111 - Dept + Product wise */
                    if (!IsBlank(sDeptRowID) && !IsBlank(sCommisionString)) 
                        sHTML += "<a class='AncHomePage' href=javascript:CommisionAssociate('" + sDeptRowID + "') >" + sCommisionString + "</a>";
                }
                else if (iCommisionMode == 2) {        /* 000 - None; 110 - Dept wise */
                    aVal = sCommisionString.split('~');
                    sHTML += "<input type='text' id='txtDepartment_CommissionsPage_" + iRow + "' name='txtDepartment_CommissionsPage_" + iRow + "' maxLength='10' "
                        + " value='" + getNumeric(aVal[0]) + "' " + ((Department_Mode > 0) ? " onblur='checkPercentage(this)' " : " readonly ") + " "
                        + " class='InputBorder questext2' style='width:40px; text-align:right' />";
                    sHTML += "<span class='questext2'>&nbsp;%&nbsp;&nbsp;in&nbsp;</span>";
                    sHTML += "<input type='text' id='txtDepartment_CommissionsLeadTime_" + iRow + "' name='txtDepartment_CommissionsLeadTime_" + iRow + "' maxLength='4' "
                        + " value='" + (aVal.length > 1 ? getNumeric(aVal[1]) : 0) + "' " + ((Department_Mode > 0) ? " onblur='checkInteger(this,2)' " : " readonly ") + " "
                        + " class='InputBorder questext2' style='width:40px; text-align:right' />";
                    sHTML += "<span class='questext2'>&nbsp;days&nbsp;</span>";

                    if (Department_ProductCount > 1 && !IsBlank(sDeptRowID))
                        sHTML += "&nbsp;&nbsp;<img style='cursor: pointer' src='../../sysImages/redo.gif' alt='Product wise Commission Rate' onclick=javascript:CommisionAssociate('" + sDeptRowID + "') />";
                    objCell.noWrap = "nowrap";
                }
                if (IsBlank(sHTML)) sHTML = "&nbsp;";
                break;
            case 8:
                sHTML = CreateCommissionSettingTable(iRow);
                break; 
            case 9: 			//  Fiscal Year Business Projections
                sHTML = "";
                if (sDeptID == '000') break;    //Virtual Department
                if (!IsBlank(sDeptRowID)) {
                    sHTML = "<input type='text' id='txtDepartment_FiscalYearProjections_" + iRow + "' name='txtDepartment_FiscalYearProjections_" + iRow + "' maxlength='20' "
                        + " value='" + (getNumeric(sBusinessProjection) > 0 ? sBusinessProjection : '') + "' "
                        + " " + ((Department_Mode > 0) ? " onblur='Department_OnDeptProjectionChange(this)' " : " readonly ") + " "
                        + " class='InputNoBorder questext2' style='width:120px; text-align:right; background-color:transparent' />";
                }
                if (IsBlank(sHTML)) sHTML = "&nbsp;";
                break;
            default:         // 
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        if(i != 2 && i != 3) objCell.noWrap = "nowrap";

        iWidth = ((i == 2) ? "25%" : ((i == 5) ? "25%" : "1%"));
        sAlign = ((i < 2) || (i == 8)? "right" : ((i == 2 || i == 5) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, ((i != 1 && i < Department_Cols - 1) ? 1 : 0), 1, 0);

    }   // for

    


    objRow.setAttribute("onclick", "Department_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    SetAttributeByID('chkDepartment_SelectAll', 'chk', 'visibility', (Department_Mode > 0 && Department_Records > Department_Heading_Rows + 1 ? "visible" : "hidden"));
    var KeyID = "OverHead" + "_" + iRow;
    ExportNVendorOverHead_Bind(KeyID, sOverHeads);
    
    KeyID = "Taxes" + "_" + iRow;
    Taxes_Bind(KeyID, sTaxes);

    KeyID = "CommSetting_" + iRow;
    CommSetting_Bind(KeyID, sCommSetting);
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function Department_OnTeamComboChanged(iRow) {
    SetValueByID("hdDepartment_Team_" + iRow, "", GetValueByID("cboDepartment_Team_" + iRow));
}
function Department_OnDeptProjectionChange(obj) {
    obj.value = getNumeric(obj.value);
    var dTotal = CalcArrayTotalByID('txtDepartment_FiscalYearProjections', (Department_Records - Department_Heading_Rows) + 1);
    SetValueByID('txtFiscalYearValue', '', dTotal);
}

function Department_SetDeptBusinessProjection(jDeptRowID, jBussProjValue) {
    var j = 0;
    for (j = Department_Heading_Rows; j < Department_Records; j++) {
        if (GetValueByID('hdDepartment_pRowID_' + j) == jDeptRowID) {
            SetValueByID('txtDepartment_FiscalYearProjections_' + j, '', getNumeric(jBussProjValue));
            return;
        }
    }
}
function Department_ResetDeptBusinessProjection() {
    var i = 0;
    for (i = Department_Heading_Rows; i < Department_Records; i++) {
        SetValueByID('txtDepartment_FiscalYearProjections_' + i, '', 0);
    }
}
// ================================================================================================

// ============= Add / Remove Department ==========================================================
function Department_Add() {
    jsOpenHelp('13', 'hdDepartment_AddRowDs', 'hdDepartment_AddRowID', 'btnDepartment_AddRow', '', -1, 6);
}

function Department_HelpSelected() {
    var i, sID, sDs, aVal;

    sDs = GetValueByID('hdDepartment_AddRowDs');
    sID = GetValueByID('hdDepartment_AddRowID');
    SetValueByID('hdDepartment_AddRowID', '', ''); SetValueByID('hdDepartment_AddRowDs', '', '');
    if (IsBlank(sID)) return;

    aVal = sID.split('|');
    if (aVal.length < 2) return;

    // --- Check If Duplicate --------------
    for (i = Department_Heading_Rows; i < Department_Records; i++) {

        // Validate Duplicacy
        if (allTrim(GetValueByID('hdDepartment_DeptID_' + i)) == allTrim(aVal[1])) {
            Department_SetIndex(i);
            SetValueByID('chkDepartment_Include_' + i, 'chk', true);
            return;
        }
    }

    // --- Insert Row ----------------------
    Department_addItem(strTrans(allTrim(aVal[1]), "'", "&#39;"), allTrim(aVal[0]), '', 1, '', 0, '', 0, '',0,'');


    // --- Focus on New Row ----------------
    Department_SetIndex(Department_Records - 1);
}
function Department_SetArrayValueByID(IsChecked) {
    SetArrayValueByID('chkDepartment_Include', 'chk', IsChecked, Department_Records, false);
}
function Department_AddVirtualDepartment() {
    SetValueByID('hdDepartment_AddRowID', '', 'Department Not Specified|000'); SetValueByID('hdDepartment_AddRowDs', '', 'Department Not Specified');
    Department_HelpSelected();
}
// ================================================================================================

// ============= Save Data ========================================================================
function Department_Save() {
    var i, str = '',OverHead='', Taxes = '', CommSetting = '';
    for (i = Department_Heading_Rows; i < Department_Records; i++) {
        
        OverHead = GetExportNVendorOverHead(i); //Export And Vendor OverHeadData
        Taxes = GetTaxes(i); //PO Taxes
        CommSetting = GetCommSetting(i); // Commission Setting

        str += (IsBlank(str) ? "" : "~")
            + GetValueByID('hdDepartment_pRowID_' + i)
			+ '|' + GetValueByID('hdDepartment_DeptID_' + i)
			+ '|' + GetValueByID('hdDepartment_DeptDescr_' + i)
			+ '|' + GetValueByID('chkDepartment_Include_' + i, 'nchk')
			+ '|' + GetValueByID('hdDepartment_Team_' + i)
			+ '|' + GetValueByID('txtDepartment_CommissionsPage_' + i)
			+ '|' + GetValueByID('txtDepartment_CommissionsLeadTime_' + i)
			+ '|' + GetValueByID('txtDepartment_FiscalYearProjections_' + i)
            + '|' + GetValueByID('txtFreights_' + i);
        if (Dept_OverHead_Status == 1) { str += '|' + OverHead; }
        else { str += '|'; }

        if (Dept_Tax_Status == 1) { str += '|' + Taxes; }
        else { str += '|'; }

        if (Dept_CommissionSetting_Status == 1) { str += '|' + CommSetting; }
        else { str += '|'; }
    }
   
    SetValueByID('hdDepartment_Save', '', str);
    return true;
}
// ================================================================================================

function GetExportNVendorOverHead(iRowNo) {
    var TblObj, MainKey = "",TotalRow,str="";
    MainKey = GetValueByID('hdSaveOverheadTableKey_' + iRowNo);

    TblObj = GetObjectByID('Tbl_' + MainKey);
   
    if (TblObj == null) return "";
    TotalRow = TblObj.rows.length;
   
    if (TotalRow > 0) {
        var hdComponentID,Row_ID, OverHeadID, FormulaType, ComponentValue, IsSelected;
        for (var R = 0; R < TotalRow; R++) {
            if (str != '') { str += '!'; }
            Row_ID = GetValueByID('hdRowID_' + MainKey + "_" + R); //0 For RowID
            OverHeadID = GetValueByID('hdOverHeadID_' + MainKey + "_" + R); //1 For OVERHEAD TYPE
            hdComponentID = GetValueByID('hdComponentID_' + MainKey + "_" + R); //2 For Component ID
            FormulaType = GetValueByID('hdCompFormulaType_' + MainKey + "_" + R);  //3 For Component Formula
            ComponentValue = GetValueByID('txtComponentValue_' + MainKey + "_" + R); //4 For Component Value
            IsSelected = GetValueByID('chk_' + MainKey + "_" + R, 'nchk'); //5 For Is Selected

           str += Row_ID + "^" + OverHeadID + "^" + hdComponentID + "^" + FormulaType + "^" + ComponentValue + "^" + IsSelected;
      }        
    } 

   return str;
 }

 function ExportNVendorOverHead(iRow,sOverHeads) {
    var sHTML = "", OpenHelp = "", HelpID = "", KeyID = "";
   
    KeyID = "OverHead" + "_" + iRow;
    OpenHelp = "javascript:jsOpenHelp('1016','hd_" + KeyID + "_AddRowDs','hd_" + KeyID + "_AddRowID','btn_" + KeyID + "_AddRow','',-1,1)";
    sHTML = "<div style='width:100%;'>";
    sHTML += "<div style='float:left;clear:Both;'>";
    sHTML += "<input type='hidden' name='hdSaveOverheadTableKey_" + iRow + "' id='hdSaveOverheadTableKey_" + iRow + "' value='" + KeyID + "' />"

    sHTML += "<input type='hidden' name='hd_" + KeyID + "_AddRowID' id='hd_" + KeyID + "_AddRowID' />"
    sHTML += "<input type='hidden' name='hd_" + KeyID + "_AddRowDs' id='hd_" + KeyID + "_AddRowDs' />"
    sHTML += "<input type='button' name='btn_" + KeyID + "_AddRow' id='btn_" + KeyID + "_AddRow' onclick=OverHead_HelpSelected('Tbl_" + KeyID + "'," + iRow + ",'" + KeyID + "')  style='width:0px;height:0px;visibility:hidden' />"
    sHTML += "</div>"
    sHTML += "<div style='float:right;clear:Both;'><br class='FourPX' />"
    sHTML += "<img style='cursor: pointer' onclick=" + OpenHelp + " src='../../sysImages/help.gif' id='imgHelp' name='imgHelp' TabIndex='125' title='Export & Vendor Overheads'/> ";
    sHTML += "<img style='cursor: pointer' onclick=javascript:jsCallMasterForm('120') src='../../sysImages/icon_toolbox.gif' id='imgToolBox' name='imgToolBox' TabIndex='125' title='Configure Export Overheads'/> ";
    sHTML += "<img style='cursor: pointer' onclick=javascript:jsCallMasterForm('125') src='../../sysImages/icon_toolbox.gif' id='imgToolBox' name='imgToolBox' TabIndex='125' title='Configure Vendor Overheads'/> ";
    sHTML += "</div><div style='clear:Both;'></div><br>";
    sHTML += "<div style='width:100%'>";
    sHTML += "<table cellspacing='0' name='Tbl_" + KeyID + "' id='Tbl_" + KeyID + "' cellpadding='2' width='100%' border='0' borderColor='silver'>";
    sHTML += "</table>";
    sHTML += "<br></div>";
    return sHTML;
}

function ExportNVendorOverHead_Bind(KeyID, sOverHeads) {
    var sHTML = "", arrMainIDs, arrSubIDs,TBLObj;
    var ComponentID, ComponentName, iCompFormula, iCompValue, OverHeadTypeID, OverHeadTypeName,RowID;
    TblObj = GetObjectByID('Tbl_' + KeyID);
    
    if (sOverHeads == '') {return ;}
    arrMainIDs = sOverHeads.split("!");
    if (arrMainIDs.length < 1) { return ; }

    for (var M = 0; M < arrMainIDs.length; M++) {

        arrSubIDs = arrMainIDs[M].split("^");
       
        RowID = arrSubIDs[0];
        OverHeadTypeID = arrSubIDs[1];
        ComponentID = arrSubIDs[2];
        ComponentName = arrSubIDs[3];
        iCompFormula = arrSubIDs[4];
        iCompValue = arrSubIDs[5];
       
        // --- Check If Duplicate --------------
        for (var i = 0; i < M; i++) {
            if (GetValueByID('hdComponentID_' + KeyID + '_' + i) == ComponentID && GetValueByID('hdOverHeadID_' + KeyID + '_' + i) == OverHeadTypeID) {
                SetValueByID('chk_' + KeyID + '_' + i, 'chk', true);
                return;
            }
        }
        // --- Check If Duplicate --------------
        if (OverHeadTypeID == 8) { OverHeadTypeName = "Vendor"; } else { OverHeadTypeName = "Export"; }
        BuyerOverHead_AddItem(TblObj, KeyID, M, OverHeadTypeID, OverHeadTypeName, RowID, M, ComponentID, ComponentName, iCompFormula, iCompValue, 1);
    }
    
    return ;
}

function OverHead_HelpSelected(Tbl,iRowID,KeyID) {
    var i, oTxt, jComponentDs, str, NameOb = "", IDOBj = "", TblObj, Row_Index = 0, arrIDs;

    TblObj = GetObjectByID(Tbl);
    NameOb = GetValueByID('hd_' + KeyID + '_AddRowDs');
    IDOBj = GetValueByID('hd_' + KeyID + '_AddRowID');
    Row_Index = TblObj.rows.length;
    var ComponentID, ComponentName, iCompFormula, iCompValue, OverHeadTypeID, OverHeadTypeID_New, OverHeadTypeName;

    arrIDs = IDOBj.split("|");
    OverHeadTypeID = arrIDs[0];
    ComponentID = arrIDs[1];
    ComponentName = arrIDs[2];
    iCompFormula = arrIDs[3];
    iCompValue = arrIDs[4];
   
    // --- Check If Duplicate --------------
    for (var i = 0; i < Row_Index; i++) {
        if (GetValueByID('hdComponentID_' + KeyID + '_' + i) == ComponentID && GetValueByID('hdOverHeadID_' + KeyID + '_' + i) == OverHeadTypeID) {
            SetValueByID('chk_' + KeyID + '_' + i, 'chk', true);
            return;
        }
     }
    // --- Check If Duplicate --------------
    
    if (OverHeadTypeID == '125') { OverHeadTypeName = "Vendor"; } else { OverHeadTypeName = "Export"; }
    if (OverHeadTypeID == '125') { OverHeadTypeID_New = 8; } else { OverHeadTypeID_New = 9; }

    BuyerOverHead_AddItem(TblObj, KeyID, Row_Index, OverHeadTypeID_New, OverHeadTypeName, '', 0, ComponentID, ComponentName, iCompFormula, iCompValue, 1);
}

function BuyerOverHead_AddItem(TblObj, KeyID, Row_Index, OverHeadTypeID, OverHeadTypeName, sRowID, iSeqNo, sComponentID, sComponentName, iCompFormula, iCompValue, iIsIncluded) {

    if (TblObj == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor,KeyIDNew="";
   
    objRow = TblObj.insertRow(Row_Index);
    objRow.setAttribute("id", Row_Index); 	//-- assign listindex --//

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (Row_Index);

    KeyIDNew=KeyID+ "_"+ Row_Index;

    for (i = 0; i < BuyerOverHead_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (Row_Index + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdRowID_" + KeyIDNew + "' id='hdRowID_" + KeyIDNew + "' value='" + sRowID + "' />"
                sHTML += "<input type='hidden' name='hdOverHeadID_" + KeyIDNew + "' id='hdOverHeadID_" + KeyIDNew + "' value='" + OverHeadTypeID + "' />"
                sHTML += "<input type='hidden' name='hdComponentID_" + KeyIDNew + "' id='hdComponentID_" + KeyIDNew + "' value='" + sComponentID + "' />"
                sHTML += "<input type='hidden' name='hdComponentName_" + KeyIDNew + "' id='hdComponentName_" + KeyIDNew + "' value='" + sComponentName + "' />"
                sHTML += "<input type='hidden' name='hdCompFormulaType_" + KeyIDNew + "' id='hdCompFormulaType_" + KeyIDNew + "' value='" + iCompFormula + "' />"
                sHTML += "<input type='hidden' name='hdComponentValue_" + KeyIDNew + "' id='hdComponentValue_" + KeyIDNew + "' value='" + iCompValue + "' />"
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chk_" + KeyIDNew + "' name='chk_" + KeyIDNew + "' " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + KeyIDNew + "' name='ancParticulars_" + KeyIDNew + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chk_" + KeyIDNew + "') >" + sComponentName + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// OverHeadType
                sHTML = "<a id='ancOverHeadName_" + KeyIDNew + "' name='ancOverHeadName_" + KeyIDNew + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chk_" + KeyIDNew + "') >" + OverHeadTypeName + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 4: 			// Percentage
                sHTML = "<table><tr><td>";
                sHTML += "<input type='text' name='txtComponentValue_" + KeyIDNew + "' id='txtComponentValue_" + KeyIDNew + "' "
        			            + " value='" + iCompValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' onblur='checkMoney(this, 0)'/>";
                sHTML += "</td><td>";
                if (getInteger(iCompFormula) < 1) sHTML += "&nbsp;<span class='questions'>%</span>"; else sHTML += "&nbsp;<span class='questions'>Amount</span>";
                sHTML += "</td></tr><table>";
                break;
            default:         // 
                continue;
                break;
        } //End switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((Row_Index == 0) ? 1 : 0), 1);

    }   //End for
}




// ************** Taxes Functionality [Start] *************************************************//

function CreateTaxTable(iRow) {
    var sHTML = "", OpenHelp = "", HelpID = "", KeyID = "";

    KeyID = "Taxes" + "_" + iRow;
    OpenHelp = "javascript:jsOpenHelp('1022','hd_" + KeyID + "_AddRowDs','hd_" + KeyID + "_AddRowID','btn_" + KeyID + "_AddRow','',-1,1)";
    sHTML = "<div style='width:100%;'>";
    sHTML += "<div style='float:left;clear:Both;'>";
    sHTML += "<input type='hidden' name='hdSaveTaxesTableKey_" + iRow + "' id='hdSaveTaxesTableKey_" + iRow + "' value='" + KeyID + "' />"

    sHTML += "<input type='hidden' name='hd_" + KeyID + "_AddRowID' id='hd_" + KeyID + "_AddRowID' />"
    sHTML += "<input type='hidden' name='hd_" + KeyID + "_AddRowDs' id='hd_" + KeyID + "_AddRowDs' />"
    sHTML += "<input type='button' name='btn_" + KeyID + "_AddRow' id='btn_" + KeyID + "_AddRow' onclick=Taxes_HelpSelected('Tbl_" + KeyID + "'," + iRow + ",'" + KeyID + "')  style='width:0px;height:0px;visibility:hidden' />"
    sHTML += "</div>"
    sHTML += "<div style='float:right;clear:Both;'><br class='FourPX' />"
    sHTML += "<img style='cursor: pointer' onclick=" + OpenHelp + " src='../../sysImages/help.gif' id='imgHelp' name='imgHelp' TabIndex='125' title='Taxes'/> ";
    sHTML += "<img style='cursor: pointer' onclick=javascript:jsCallMasterForm('115') src='../../sysImages/icon_toolbox.gif' id='imgToolBox' name='imgToolBox' TabIndex='125' title='Configure PO Taxes'/> ";
    sHTML += "</div><div style='clear:Both;'></div><br>";
    sHTML += "<div style='width:100%'>";
    sHTML += "<table cellspacing='0' name='Tbl_" + KeyID + "' id='Tbl_" + KeyID + "' cellpadding='2' width='100%' border='0' borderColor='silver'>";
    sHTML += "</table>";
    sHTML += "<br></div>";
    return sHTML;
}


function Taxes_Bind(KeyID, sTaxes) {
    var sHTML = "", arrMainIDs, arrSubIDs, TBLObj;
    var ComponentID, ComponentName, iCompFormula, iCompValue, OverHeadTypeID, OverHeadTypeName, RowID;
    TblObj = GetObjectByID('Tbl_' + KeyID);

    if (sTaxes == '') { return; }
    arrMainIDs = sTaxes.split("!");
    if (arrMainIDs.length < 1) { return; }

    for (var M = 0; M < arrMainIDs.length; M++) {

        arrSubIDs = arrMainIDs[M].split("^");

        RowID = arrSubIDs[0];
        OverHeadTypeID = arrSubIDs[1];
        ComponentID = arrSubIDs[2];
        ComponentName = arrSubIDs[3];
        iCompFormula = arrSubIDs[4];
        iCompValue = arrSubIDs[5];

        // --- Check If Duplicate --------------
        for (var i = 0; i < M; i++) {
            if (GetValueByID('hdComponentID_' + KeyID + '_' + i) == ComponentID && GetValueByID('hdOverHeadID_' + KeyID + '_' + i) == OverHeadTypeID) {
                SetValueByID('chk_' + KeyID + '_' + i, 'chk', true);
                return;
            }
        }
        // --- Check If Duplicate --------------
        OverHeadTypeName = "PO Taxes";
        Taxes_AddItem(TblObj, KeyID, M, OverHeadTypeID, OverHeadTypeName, RowID, M, ComponentID, ComponentName, iCompFormula, iCompValue, 1);
    }

    return;
}


function Taxes_AddItem(TblObj, KeyID, Row_Index, OverHeadTypeID, OverHeadTypeName, sRowID, iSeqNo, sComponentID, sComponentName, iCompFormula, iCompValue, iIsIncluded) {

    if (TblObj == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, KeyIDNew = "";

    objRow = TblObj.insertRow(Row_Index);
    objRow.setAttribute("id", Row_Index); 	//-- assign listindex --//

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (Row_Index);

    KeyIDNew = KeyID + "_" + Row_Index;

    for (i = 0; i < Taxes_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0: // Sr. No.
                sHTML = "<span class='questext2'>" + (Row_Index + 1) + ".&nbsp;</span>";
                sHTML += "<input type='hidden' name='hdRowID_" + KeyIDNew + "' id='hdRowID_" + KeyIDNew + "' value='" + sRowID + "' />"
                sHTML += "<input type='hidden' name='hdOverHeadID_" + KeyIDNew + "' id='hdOverHeadID_" + KeyIDNew + "' value='" + OverHeadTypeID + "' />"
                sHTML += "<input type='hidden' name='hdComponentID_" + KeyIDNew + "' id='hdComponentID_" + KeyIDNew + "' value='" + sComponentID + "' />"
                sHTML += "<input type='hidden' name='hdComponentName_" + KeyIDNew + "' id='hdComponentName_" + KeyIDNew + "' value='" + sComponentName + "' />"
                sHTML += "<input type='hidden' name='hdCompFormulaType_" + KeyIDNew + "' id='hdCompFormulaType_" + KeyIDNew + "' value='" + iCompFormula + "' />"
                sHTML += "<input type='hidden' name='hdComponentValue_" + KeyIDNew + "' id='hdComponentValue_" + KeyIDNew + "' value='" + iCompValue + "' />"
                break;
            case 1: 			// Add Check Box
                sHTML = "<input type='checkbox' id='chk_" + KeyIDNew + "' name='chk_" + KeyIDNew + "' " + ((iIsIncluded == 1) ? " checked " : "") + " value='1'  />";
                break;
            case 2: 			// Particulars
                sHTML = "<a id='ancParticulars_" + KeyIDNew + "' name='ancParticulars_" + KeyIDNew + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chk_" + KeyIDNew + "') >" + sComponentName + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 3: 			// OverHeadType
                sHTML = "<a id='ancOverHeadName_" + KeyIDNew + "' name='ancOverHeadName_" + KeyIDNew + "' class='questext2' "
                    + " href=javascript:SetCheckBoxByID('chk_" + KeyIDNew + "') >" + OverHeadTypeName + "</a>&nbsp;";
                if (getInteger(iCompFormula) > 0) objCell.style.borderRight = "none";
                break;
            case 4: 			// Percentage
                sHTML = "<table><tr><td>";
                sHTML += "<input type='text' name='txtComponentValue_" + KeyIDNew + "' id='txtComponentValue_" + KeyIDNew + "' "
        			            + " value='" + iCompValue + "' maxlength='10' class='InputNoBorder questext2' "
        			            + " style='width:70px; background-color: transparent; text-align: right' onblur='checkMoney(this, 0)'/>";
                sHTML += "</td><td>";
                if (getInteger(iCompFormula) < 1) sHTML += "&nbsp;<span class='questions'>%</span>"; else sHTML += "&nbsp;<span class='questions'>Amount</span>";
                sHTML += "</td></tr><table>";
                break;
            default:         // 
                continue;
                break;
        } //End switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 0) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), ((i == 1) ? 0 : 1), ((Row_Index == 0) ? 1 : 0), 1);

    }   //End for
}


function GetTaxes(iRowNo) {
    var TblObj, MainKey = "", TotalRow, str = "";
    MainKey = GetValueByID('hdSaveTaxesTableKey_' + iRowNo);

    TblObj = GetObjectByID('Tbl_' + MainKey);

    if (TblObj == null) return "";
    TotalRow = TblObj.rows.length;

    if (TotalRow > 0) {
        var hdComponentID, Row_ID, OverHeadID, FormulaType, ComponentValue, IsSelected;
        for (var R = 0; R < TotalRow; R++) {
            if (str != '') { str += '!'; }
            Row_ID = GetValueByID('hdRowID_' + MainKey + "_" + R); //0 For RowID
            OverHeadID = GetValueByID('hdOverHeadID_' + MainKey + "_" + R); //1 For OVERHEAD TYPE
            hdComponentID = GetValueByID('hdComponentID_' + MainKey + "_" + R); //2 For Component ID
            FormulaType = GetValueByID('hdCompFormulaType_' + MainKey + "_" + R);  //3 For Component Formula
            ComponentValue = GetValueByID('txtComponentValue_' + MainKey + "_" + R); //4 For Component Value
            IsSelected = GetValueByID('chk_' + MainKey + "_" + R, 'nchk'); //5 For Is Selected

            str += Row_ID + "^" + OverHeadID + "^" + hdComponentID + "^" + FormulaType + "^" + ComponentValue + "^" + IsSelected;
        }
    }

    return str;
}


function Taxes_HelpSelected(Tbl, iRowID, KeyID) {
    var i, oTxt, jComponentDs, str, NameOb = "", IDOBj = "", TblObj, Row_Index = 0, arrIDs;

    TblObj = GetObjectByID(Tbl);
    NameOb = GetValueByID('hd_' + KeyID + '_AddRowDs');
    IDOBj = '115|' + GetValueByID('hd_' + KeyID + '_AddRowID');
    Row_Index = TblObj.rows.length;
    var ComponentID, ComponentName, iCompFormula, iCompValue, OverHeadTypeID, OverHeadTypeID_New, OverHeadTypeName;

    arrIDs = IDOBj.split("|");
    OverHeadTypeID = arrIDs[0];
    ComponentID = arrIDs[1];
    ComponentName = arrIDs[2];
    iCompFormula = arrIDs[3];
    iCompValue = arrIDs[4];

    // --- Check If Duplicate --------------
    for (var i = 0; i < Row_Index; i++) {
        if (GetValueByID('hdComponentID_' + KeyID + '_' + i) == ComponentID && GetValueByID('hdOverHeadID_' + KeyID + '_' + i) == OverHeadTypeID) {
            SetValueByID('chk_' + KeyID + '_' + i, 'chk', true);
            return;
        }
    }
    // --- Check If Duplicate --------------

    OverHeadTypeName = "PO Taxes";
    OverHeadTypeID_New = 2;

    BuyerOverHead_AddItem(TblObj, KeyID, Row_Index, OverHeadTypeID_New, OverHeadTypeName, '', 0, ComponentID, ComponentName, iCompFormula, iCompValue, 1);
}
// ************** Taxes [End] *****************************************************************//



// ************** Commission Setting [Start] **************************************************//

function CreateCommissionSettingTable(iRow) {
    var sHTML = "", OpenHelp = "", HelpID = "", KeyID = "";

    KeyID = "CommSetting" + "_" + iRow;

    //sHTML = "<div style='width:100%;'>";
//    sHTML += "<div style='float:left;clear:Both;'>";
//    
//    sHTML += "</div>"

    sHTML += "<div style='float:right;clear:Both;'>"
    sHTML += "<input type='hidden' name='hdSaveCommSettingTableKey_" + iRow + "' id='hdSaveCommSettingTableKey_" + iRow + "' value='" + KeyID + "' />";
    sHTML += "<a style='color:#0582b6' class='questions' href=javascript:CommissinSetting_AddItem('" + KeyID + "'," + iRow + ",'','','',1,0,0,0,0,0,1)> Add New</a>";
    sHTML += "</div>";
    sHTML += "<div style='width:100%'>";
    sHTML += "<table cellspacing='0' name='Tbl_" + KeyID + "' id='Tbl_" + KeyID + "' cellpadding='2' width='100%' border='0' borderColor='silver'>";
    sHTML += "  <tr class='silver'>";
    sHTML += "      <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'> Commission Type </td>";
    sHTML += "      <td align='center' class='BorderRightSilver BorderTopSilver BorderBottomSilver'> Commission Value </td>";
    sHTML += "      <td align='center' class='BorderRightSilver BorderTopSilver BorderBottomSilver' colspan=2> Slab </td>";
    sHTML += "      <td align='center' class='BorderRightSilver BorderTopSilver BorderBottomSilver'> From </td>";
    sHTML += "      <td align='center' class='BorderRightSilver BorderTopSilver BorderBottomSilver'> To </td>";
    sHTML += "      <td align='center' class='BorderRightSilver BorderTopSilver BorderBottomSilver'> On Date </td>";
    sHTML += "      <td class='BorderRightSilver BorderTopSilver BorderRightSilver BorderBottomSilver'> Is Enable </td>";
    sHTML += "  </tr>";
    sHTML += "</table>";
    sHTML += "</div>";
    return sHTML;
}


function CommissinSetting_AddItem(tblID, Row_Index, sToDt, sFromDt, sRowID, iCommType, iSlab1, iSlab2, iCommFormula, iCommValue, iOnDate, iStatus) {

    var TblObj = GetObjectByID('Tbl_' + tblID);
    if (TblObj == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, str, sHelpAnchor, KeyIDNew = "";
    
    iRow = TblObj.rows.length;

    var CommFormula = [];
    CommFormula.push({ id: 0, ds: '%' });
    CommFormula.push({ id: 1, ds: 'Amt' });

    var CommTypeArray = [];
    CommTypeArray.push({ id: 1, ds: 'On Business' });
    CommTypeArray.push({ id: 0, ds: 'On Visit'});    

    var OnDate = [];
    OnDate.push({ id: 0, ds: 'PO Date' });
    OnDate.push({ id: 1, ds: 'Shipping Date' });
    OnDate.push({ id: 2, ds: 'Invoice Date' });
    OnDate.push({ id: 3, ds: 'Sailed-out Date' });

    objRow = TblObj.insertRow(iRow);
    objRow.setAttribute("id", iRow); 	//-- assign listindex --//

    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sRowID == undefined || sRowID == null || IsBlank(sRowID)) sRowID = 'New' + (Row_Index);

    KeyIDNew = tblID + "_" + iRow;

    for (i = 0; i < 8; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 0:             // Commission Type
                sHTML = "<input type='hidden' name='hdRowID_" + KeyIDNew + "' id='hdRowID_" + KeyIDNew + "' value='" + sRowID + "' />"
                sHTML += BuildComboString("cboCommType_" + KeyIDNew, CommTypeArray, iCommType, 1, "96px", true,
                                "onchange='javascript:Department_OnTeamComboChanged(" + iRow + ")'", '', '', false);
                break;
            case 1: 			// Commission Value
                sHTML = "<input type='text' name='txtCommValue_" + KeyIDNew + "' id='txtCommValue_" + KeyIDNew + "' "
        			        + " value='" + iCommValue + "' maxlength='10' class='InputNoBorder questext2' "
        			        + " style='width:70px; background-color: transparent; text-align: right' onblur='checkMoney(this, 0)'/>";
                sHTML += BuildComboString("cboCommAmtType_" + KeyIDNew, CommFormula, iCommFormula, 1, "45px", true,
                                "onchange='javascript:Department_OnTeamComboChanged(" + iRow + ")'", '', '', false);
                break;
            case 2: 			// Slab 1
                sHTML = "<input type='text' name='txtSlab1_" + KeyIDNew + "' id='txtSlab1_" + KeyIDNew + "' "
        			        + " value='" + iSlab1 + "' maxlength='10' class='InputNoBorder questext2' "
        			        + " style='width:70px; background-color: transparent; text-align: right' onblur='checkMoney(this, 0)'/>";
                break;
            case 3: 			// Slab 2
                sHTML = "<input type='text' name='txtSlab2_" + KeyIDNew + "' id='txtSlab2_" + KeyIDNew + "' "
        			        + " value='" + iSlab2 + "' maxlength='10' class='InputNoBorder questext2' "
        			        + " style='width:70px; background-color: transparent; text-align: right' onblur='checkMoney(this, 0)'/>";
                break;
            case 4: 			// From Date
                sHTML = JSGetC1DateTextHTML("txtCommFrom_Dt_" + KeyIDNew, "hdCommFrom_Dt_" + KeyIDNew, (IsBlank(sFromDt) ? GetSystemDateV5(0) : sFromDt), 0, true, true, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;
            case 5: 			// To Date
                sHTML = JSGetC1DateTextHTML("txtCommTo_Dt_" + KeyIDNew, "hdCommTo_Dt_" + KeyIDNew, (IsBlank(sToDt) ? GetSystemDateV5(0) : sToDt), 0, true, true, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                break;
            case 6: 			// On Date
                sHTML = BuildComboString("cboOnDate_" + KeyIDNew, OnDate, iOnDate, 1, "115px", true,
                                "onchange='javascript:Department_OnTeamComboChanged(" + iRow + ")'", '', '', false);
                break;
            case 7: 			// Status
                sHTML = "<input type='checkbox' id='chk_CommStatus_" + KeyIDNew + "' name='chk_CommStatus_" + KeyIDNew + "' " + ((iStatus == 1) ? " checked " : "") + " value='1'  />";
                break;
            default:         // 
                continue;
                break;
        } //End switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 2) ? "79%" : "10%"));
        sAlign = ((i == 7) ? "center" : "left");

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }   //End for
}

function GetCommSetting(iRowNo) {
    var TblObj, MainKey = "", TotalRow, str = "";
    MainKey = GetValueByID('hdSaveCommSettingTableKey_' + iRowNo);

    TblObj = GetObjectByID('Tbl_' + MainKey);

    if (TblObj == null) return "";
    TotalRow = TblObj.rows.length;

    if (TotalRow > 0) {
        var hdComponentID, Row_ID, CommValue, CommType, Slab1, Slab2, FromDt, ToDt, OnDate, IsSelected, formula;
        for (var R = 1; R < TotalRow; R++) {
            if (str != '') { str += '!'; }
            Row_ID = GetValueByID('hdRowID_' + MainKey + "_" + R); //0 For RowID
            CommValue = GetValueByID('txtCommValue_' + MainKey + "_" + R); //1 For Commission TYPE
            CommType = GetValueByID('cboCommType_' + MainKey + "_" + R); //2 
            Slab1 = GetValueByID('txtSlab1_' + MainKey + "_" + R);  //3 
            Slab2 = GetValueByID('txtSlab2_' + MainKey + "_" + R);  //4 
            FromDt = GetValueByID('txtCommFrom_Dt_' + MainKey + "_" + R); //5
            ToDt = GetValueByID('txtCommTo_Dt_' + MainKey + "_" + R); //6 
            OnDate = GetValueByID('cboOnDate_' + MainKey + "_" + R); //7 
            formula = GetValueByID('cboCommAmtType_' + MainKey + "_" + R); //8 
            IsSelected = GetValueByID('chk_CommStatus_' + MainKey + "_" + R, 'nchk'); //9

            str += Row_ID + "^" + CommValue + "^" + CommType + "^" + Slab1 + "^" + Slab2 + "^" + FromDt + "^" + ToDt + "^" + OnDate + "^" + formula + "^" + IsSelected;
        }
    }

    return str;
}


function CommSetting_Bind(KeyID, sSettings) {
    var sHTML = "", arrMainIDs, arrSubIDs, TBLObj;
    var ComponentID, ComponentName, iCompFormula, iCompValue, OverHeadTypeID, OverHeadTypeName, RowID;
    TblObj = GetObjectByID('Tbl_' + KeyID);

    if (sSettings == '') { return; }
    arrMainIDs = sSettings.split("!");
    if (arrMainIDs.length < 1) { return; }

    for (var M = 0; M < arrMainIDs.length; M++) {

        arrSubIDs = arrMainIDs[M].split("^");      
        
        sRowID = arrSubIDs[0];
        iCommType = arrSubIDs[2];
        iCommValue = arrSubIDs[3];
        iCommFormula = arrSubIDs[4];
        iSlab1 = arrSubIDs[5];
        iSlab2 = arrSubIDs[6];
        sFromDt = getDate(arrSubIDs[7]);
        sToDt = getDate(arrSubIDs[8]);
        iOnDate = arrSubIDs[9];
        iStatus = arrSubIDs[10];

        CommissinSetting_AddItem(KeyID, M, sToDt, sFromDt, sRowID, iCommType, iSlab1, iSlab2, iCommFormula, iCommValue, iOnDate, iStatus);
    }

    return;
}
// ************** Commission Setting [End] ****************************************************//