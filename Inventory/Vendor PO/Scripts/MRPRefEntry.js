
// ============= Constants ========================================================================
//------ Constants ------//
var tblMaterialMRPRef = null;
var MaterialMRPRef_Cols = 0;
var MaterialMRPRef_Heading_Rows = 0;
var MaterialMRPRef_Records = 0;
var MaterialMRPRef_ListIndex = -1;
var MaterialMRPRef_ItemData = new Array();
var Material_VPOTypeID = "";

function VPOMRPREfValidation() {
    var IsRef = 0, TotalQTY = 0, Msg = "", StockAval = 0, stockMsg = "", RateMsg = "", TotalOrderQty=0,MaxRate=0;
    TotalOrderQty = getNumeric(GetValueByID('txtOrderQty', ''));

    if (Material_VPOTypeID == "11") {
        
        var IssueQty = getNumeric(GetValueByID('hdIssueQty_M', ''));
        var CompanyID = GetValueByID('hdCompanyID');
        var StoreID = GetValueByID('hdPlacetxtIssueMaterial');
        var MaterialID = GetValueByID('hdMaterialID');
        var ColorID = GetValueByID('hdColorIDMaterial');
        if (StoreID == "") { alert("Select material issue place!"); return false; }
        StockAval = VPOItemEntry.GetStockAvailablity(0, CompanyID, MaterialID, ColorID, StoreID).value;
        if (IssueQty > getNumeric(StockAval)) {
            var StockValid = GetObjectByID('DivStockAval');
            StockValid.innerHTML = "<div style='color:red;'>Available Stock:" + StockAval + "</div>";
            stockMsg = "Available stock is less then issue Qty";
        }
    }


    if (tblMaterialMRPRef == null) { return true; }
    for (var i = MaterialMRPRef_Heading_Rows; i < MaterialMRPRef_Records; i++) {

       
        if (getInteger(GetValueByID('chkMRPRef_Chk_' + i, 'nchk')) > 0) {
            IsRef = 1;
            var MaterialQty = getNumeric(GetValueByID('txtConsumQty_MRP_' + i, ''));
            var IssueQty = getNumeric(GetValueByID('txtIssueQty_MRP_' + i, ''));
            TotalQTY += getNumeric(MaterialQty);
            if (IssueQty > MaxRate) {MaxRate = IssueQty; }
        }

    }

    

   
    if (IsRef > 0) {

        if (Material_VPOTypeID == "11") {
            var tblMatProcess = GetObjectByID('MaterialProcess_Table');
            if (tblMatProcess != null) {

                var PR_Index = tblMatProcess.rows.length;

                for (var i = 1; i < PR_Index; i++) {
                    if (getInteger(GetValueByID('chkMaterialProcess_Include_' + i, 'nchk')) > 0) {
                        var Rate = getNumeric(GetValueByID('txtMaterialProcess_Rate_' + i, ''));
                        var MRPRate = getNumeric(GetValueByID('txtMRPMaxRate_' + i, ''));
                        if (Rate > MRPRate) {
                            RateMsg = "Process Rate is greater then MRR Ref Rate";
                            break;
                        }
                     }
                }

            }
        }
        if (Material_VPOTypeID == "01") {
            var MaterialRate = getNumeric(GetValueByID('hdPrice', ''));
            if (MaterialRate > MaxRate) {
                RateMsg = "Material Rate is greater then MRR Ref Rate";
            }
            else if (MaterialRate < MaxRate) {

                RateMsg = "Material Rate is less then MRR Ref Rate";
             }
         }

       
        if (getNumeric(TotalOrderQty) > getNumeric(TotalQTY)) {     
            Msg = "Material Ordered Qty is greater then MRP Ref Qty so required approval!";
        }

        if (Msg != "" || RateMsg != "" || stockMsg != "") {

            if (Msg != "" && RateMsg != "" && stockMsg != "") { Msg = "1.)" + stockMsg + "\n2.)" + Msg + "\n3.)" + RateMsg; }
            else if (Msg == "" && RateMsg != "" && stockMsg != "") { Msg = "1.)" + stockMsg + "\n2.)" + RateMsg; }
            else if (Msg != "" && RateMsg == "" && stockMsg != "") { Msg = "1.)" + stockMsg + "\n2.)" + Msg; }
            else if (Msg != "" && RateMsg != "" && stockMsg == "") { Msg = "1.)" + Msg + "\n2.)" + RateMsg; }
            else if (Msg != "") { Msg = Msg; }
            else if (RateMsg != "") { Msg = RateMsg; }
            else if (stockMsg != "") { Msg = stockMsg; }
            var r = confirm(Msg);
            if (r == true) { return true; }
            else { return false; }
        }


    }
    return true;
}

function VPO_MRPRefHelp(VPOTypeID, sVendorID) {

    var jSearchOn = '', jMaterial = '', jRawMaterial = '', Process = '';

 

    jMaterial = GetValueByID('hdMaterialID_O');

     if (IsBlank(jMaterial)) {
            alert('Please select the Material first.');
            SetAttributeByID('hdMaterialtxt_O', 'txt', 'focus', '');
            return false;
        }

        if (VPOTypeID == "01") {

            jSearchOn = "(Case When CS.Buy=0 then CS.MaterialID Else CS.RMaterialID End)='" + jMaterial + "'  And Isnull(CS.VendorID,'')='" + sVendorID + "' ";
        jsOpenHelp('1006', 'hdMaterialMRPRef_AddRowDs', 'hdMaterialMRPRef_AddRowID', 'btnMaterialMRPRef_AddRow', jSearchOn)
    }
    else {


    Process= MaterialProcessList_Return();
  
        jRawMaterial = GetValueByID('hdMaterialID');
        if (IsBlank(jRawMaterial)) {
            alert('Please select the Raw Material first.');
            SetAttributeByID('hdMaterialtxt', 'txt', 'focus', '');
            return false;
        }


        if (IsBlank(Process)) {
            alert('Please select the Material Process.');
         
            return false;
        }


        jSearchOn = " CS.pRowID In (Select POMRPCSID From POMRPProcActivity Where  Processor='" + sVendorID + "' And MaterialID='" + jMaterial + "' And RMaterialID='" + jRawMaterial + "' And  (ProcessID in (" + Process + ")))"
        jsOpenHelp('1012', 'hdMaterialMRPRef_AddRowDs', 'hdMaterialMRPRef_AddRowID', 'btnMaterialMRPRef_AddRow', jSearchOn)
    
    }
}


function MaterialMRPRef_setVars(iMode, iScreenType, VPOTypeID) {
    var sVal="";
    Material_VPOTypeID = VPOTypeID;
    tblMaterialMRPRef = GetObjectByID('MaterialMRPRef_Table');
    // ------- MRP Ref Heading ---------------------------------------------
    if (Material_VPOTypeID == "01") {
        sVal = "Sr.No.||MRP Ref No|AddOn Info|Material Qty|Rate|Date"
    }
    else {
        sVal = "Sr.No.||MRP Ref No|AddOn Info|Material Qty|Issue Qty|Date"
    }
    MaterialMRPRef_Cols = 7;
    MaterialMRPRef_putHeading(sVal);
    // ------- MRP Ref Heading ---------------------------------------------
}
// ================================================================================================



// ============= Heading Row Add =================================================================BY Deepak
function MaterialMRPRef_putHeading(sHeading) {
    if (tblMaterialMRPRef == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    objRow = tblMaterialMRPRef.rows[MaterialMRPRef_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblMaterialMRPRef.insertRow(MaterialMRPRef_Records);
        MaterialMRPRef_Records++;
    }
    MaterialMRPRef_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 3 || i == 4) ? "20%" : "15%");
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
 }
// ============= Heading Row Add =================================================================BY DK


 // ============= Set TR Index Number Row ========================================================BY DK
 function MRPRef_SetIndex(iNewIndex) {
     if (iNewIndex >= MaterialMRPRef_Records) return;
     if (iNewIndex == MaterialMRPRef_ListIndex) return;
     MaterialMRPRef_ListIndex = iNewIndex;
     jsTableSelectRow(tblMaterialMRPRef, iNewIndex, MaterialMRPRef_Heading_Rows);
    
 }
 // ============= Set TR Index Number Row ========================================================BY DK


// ============= On Help Selected Row Add ========================================================BY DK
 function MaterialMRPRef_HelpSelected() {
     var i, jItemRef = "", MRPReturnStr = "", sMRPCostSheetpRowID, sMRPCostSheetNO, sMRPCostSheetAddOn, sMRPConsumQty, sMRPIssueQty, sAddDate;
     
     if (IsBlank(document.Form1.hdMaterialMRPRef_AddRowID.value)) return;


     jItemRef = document.Form1.hdMaterialMRPRef_AddRowID.value;
   
     MRPReturnStr = VPOItemEntry.GetMRPRefDetails(jItemRef).value;

    

    if (IsBlank(MRPReturnStr)) {
        alert('The specified MRP  Reference does not exist\nPlease select the MRP  Reference');
        return;
    }  
    
    //Set Blank For New Row
    SetValueByID('hdMaterialMRPRef_AddRowID', '', ''); SetValueByID('hdMaterialMRPRef_AddRowDs', '', '');
    //Set Blank For New Row
    
    arrIDs = MRPReturnStr.split("|");
    sMRPCostSheetpRowID = arrIDs[0];
    sMRPCostSheetNO = arrIDs[1];
    sMRPCostSheetAddOn = arrIDs[2];
    sMRPConsumQty = getNumeric(arrIDs[3]);
    sMRPIssueQty = getNumeric(arrIDs[4]);
    sAddDate = arrIDs[5];


    // --- Check If Duplicate --------------
    for (i = MaterialMRPRef_Heading_Rows; i < MaterialMRPRef_Records; i++) {
        
        // Validate Duplicacy
        if (GetValueByID('hdMRPRef_ID_' + i) == sMRPCostSheetpRowID) {
            MRPRef_SetIndex(i);
         
           return;
        }
    }


   VPOMRPRef_AddNew(sMRPCostSheetpRowID, sMRPCostSheetNO, sMRPCostSheetAddOn, sMRPConsumQty, sMRPIssueQty, sAddDate, 1);
   CalculateMaterialQty();
    // --- Focus on New Row ----------------
   MaterialProcess_SetIndex(MaterialMRPRef_Records - 1);
   // --- Focus on New Row ----------------
}
// ============= On Help Selected Row Add ========================================================BY DK



// ============= Save Data ========================================================================
function VPOMRP_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = MaterialMRPRef_Heading_Rows; i < MaterialMRPRef_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdMRPRef_ID_' + i)
		    + strFldSep + GetValueByID('txtMRPRefAddOn_Info_' + i)
            + strFldSep + GetValueByID('txtConsumQty_MRP_' + i)
            + strFldSep + GetValueByID('txtIssueQty_MRP_' + i)
		    + strFldSep + GetValueByID('chkMRPRef_Chk_' + i, 'nchk');
    }
    SetValueByID('hdVPOMRPRef_Save', '', str);
    return true;
}
// ================================================================================================



// ============= Add New Row in MRP Ref Table ====================================================BY DK
function VPOMRPRef_AddNew(sMRPpRowID, sMRPNo, sMRPAddOnInfo, sMRPMatQty, sMRPIssueQty, sAddDate, iSelected) {
    if (tblMaterialMRPRef == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell;
   
    iRow = MaterialMRPRef_Records;
    objRow = tblMaterialMRPRef.insertRow(iRow);
    MaterialMRPRef_Records++;
  
    objRow.setAttribute("id", "trVPOMRPRef_" + iRow + ""); 
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < MaterialMRPRef_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - MaterialMRPRef_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMRPRef_Descr_" + (iRow) + "' id='hdMRPRef_Descr_" + (iRow) + "' value='" + sMRPNo + "' />";
                sHTML += "<input type='hidden' name='hdMRPRef_ID_" + (iRow) + "' id='hdMRPRef_ID_" + (iRow) + "' value='" + sMRPpRowID + "' />";
                break;
            case 1:             // CheckBob
                sHTML = "<input type='checkbox' id='chkMRPRef_Chk_" + iRow + "' name='chkMRPRef_Chk_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + " onchange='CalculateMaterialQty()' />";
                break;
            case 2:             // MRP No                
                sHTML = "<input type='text' name='txtMRPRefNo_" + iRow + "' id='txtMRPRefNo_" + iRow + "' "
                + " value='" + sMRPNo + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' />";
                break;
            case 3:             // Add On Info                
                sHTML = "<input type='text' name='txtMRPRefAddOn_Info_" + iRow + "' id='txtMRPRefAddOn_Info_" + iRow + "' "
                + " maxlength='500' value='" + sMRPAddOnInfo + "' " + " "
                + " class='InputNoBorder questext2' style='text-align:center;" + "; background-Color: transparent;' PlaceHolder='AddOn Info' />";
                break;
            case 4:             //Return Qty                
                sHTML = "<input type='text' name='txtConsumQty_MRP_" + iRow + "' id='txtConsumQty_MRP_" + iRow + "' "
                + " maxlength=10 value='" + sMRPMatQty + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 5:             //Issue Qty  
                sHTML = "<input type='text' name='txtIssueQty_MRP_" + iRow + "' id='txtIssueQty_MRP_" + iRow + "' "
                + " maxlength=10 value='" + sMRPIssueQty + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 6:             // Date                
                sHTML = "<input type='text' name='txtMRP_Date_" + iRow + "' id='txtMRP_Date_" + iRow + "' "
                + " maxlength=10 value='" + sAddDate + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:100px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            default:
                continue;
                break;
        } // switch

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 2 || i == 3) ? "20%" : "10%");
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "MRPRef_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
    
}

function CalculateMaterialQty() {
    if (tblMaterialMRPRef == null) { return false; }
    var TotalQTY = 0;
    for (var i = MaterialMRPRef_Heading_Rows; i < MaterialMRPRef_Records; i++) {

       
        if (getInteger(GetValueByID('chkMRPRef_Chk_' + i, 'nchk')) > 0) {

            var MaterialQty = getNumeric(GetValueByID('txtConsumQty_MRP_' + i, ''));
            TotalQTY += getNumeric(MaterialQty);
        }

    }

    if (Material_VPOTypeID == "11") {
        SetValueByID('txtOrderQty', '', TotalQTY);
        CalculateIssueQty();
    
     }
    else {
        SetValueByID('txtOrderQty', '', TotalQTY);
     }
  
}
// ============= Add New Row in MRP Ref Table ====================================================BY DK