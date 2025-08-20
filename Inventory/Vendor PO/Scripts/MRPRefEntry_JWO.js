// ============= MRP Ref Header Part Insert Update============================================By Deepak=================///////
// ============= MRP Ref Header Part Insert Update============================================By Deepak=================///////

var tblMRPRef_Table = null;
var MRPRef_Heading_Rows = 0;
var MRPRef_Cols = 0;
var MRPRef_Records = 0;
var MRPRef_ListIndex = -1;
var MRPRef_ItemData = new Array();
var MRPRef_IsEnabled = 0;
var MRPRef_ReturnString = new Array();
var MRPRef_VPOTypeID = "";
//=============================Interanl And Exteranl JOb Work Order=============================//

function MRPRef_setVars(iMode, iScreenType, IsEnableMode, sVPOTypeID) {

    var sVal;
    tblMRPRef_Table = GetObjectByID('MRPRef_Table');
    // ------- MRP Ref Heading ---------------------------------------------
    sVal = "Sr.No.||MRP Ref No|Production Activity|Item Descr|Input|Output|Capacity/day|Rate|Unit|Value"
    MRPRef_Cols = 11;
    MRPRef_putHeading(sVal);
    MRPRef_IsEnabled = IsEnableMode;
    MRPRef_VPOTypeID = sVPOTypeID;
    // ------- MRP Ref Heading ---------------------------------------------
}


// ============= Set TR Index Number Row ========================================================BY DK
function MRPRef_SetIndex(iNewIndex) {
    if (iNewIndex >= MRPRef_Records) return;
    if (iNewIndex == MRPRef_ListIndex) return;
    MRPRef_ListIndex = iNewIndex;
    jsTableSelectRow(tblMRPRef_Table, iNewIndex, MRPRef_Heading_Rows);
  
}
// ============= Set TR Index Number Row ========================================================BY DK


// ==============First Time MRP Ref Add //=======================================================By DK

// ==============First Time MRP Ref Add //=======================================================By DK


// ============= Heading Row Add =================================================================BY Deepak
function MRPRef_putHeading(sHeading) {
    if (tblMRPRef_Table == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    objRow = tblMRPRef_Table.rows[MRPRef_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblMRPRef_Table.insertRow(MRPRef_Records);
        MRPRef_Records++;
    }
    MRPRef_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
       
        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

    

        iWidth = ((i == 0 || i == 1 || i == 2 || i == 3 || i == 4 || i == 7 || i == 8 || i == 9) ? "1%" : "");

        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 0, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}
// ============= Heading Row Add =================================================================BY DK

function MRPRef_Ref_DetailAdd(CostSheetID, ActivityID, ActivityName, ItemID, ItemName, ItemDescr, ColorID, ColorName, SizeGroupID, SizeGroup) {

    
    if (IsBlank(document.Form1.hdActivityID.value)) {
        document.Form1.hdActivityID.value = ActivityID;
        document.Form1.hdActivity.value = ActivityName;
        document.Form1.hdAddCostSheetID.value = CostSheetID;

    }
    if (IsBlank(document.Form1.hdItemID_O.value)) {
        document.Form1.hdItemID_O.value = ItemID;
        document.Form1.hdItemtxt_O.value = ItemName;
        document.Form1.txtItemAddOn_O.value = ItemDescr;
        document.Form1.hdSColorID_O.value = ColorID;
        document.Form1.hdColortxt_O.value = ColorName;
        document.Form1.hdSizeGroupID_O.value = SizeGroupID;
        document.Form1.hdSizeGrouptxt_O.value = SizeGroup;
    }
  
}


// ============= On Help Selected Row Add ========================================================BY DK
 function MRPRef_HelpSelected() {
     var i, jItemRef = "", MRPReturnStr = "",PODtlID="";
     var sMRPID, sMRPName, sMRPCostsheetID, sMRPCostsheetName, PActivityName, PActivityID,AddOnInfo,ItemID,ItemName,ItemDesrc,ColorID,ColorName,SizeGroupID,SizeGroupName,Qty,InputMaterial,OutpuMaterial;
     var Capacity = 0, CapacityUnit = 0, TotalValue = 0, Rate = 0, PerUnitRate=0,PlaceID="",Place="";
     if (IsBlank(document.Form1.hdMRPRefID.value)) return;

     jItemRef = document.Form1.hdMRPRefID.value;
     PlaceID = GetValueByID('hdhdDelvPlaceID');
     Place = GetValueByID('hdhdDelvPlace');

     MRPReturnStr = VPOEntry.GetMRPRef(jItemRef, PlaceID, Place).value;
      if (IsBlank(MRPReturnStr)) {
        alert('The specified MRP  Reference does not exist\nPlease select the MRP  Reference!');
        return;
    }
   

    //Set Blank For New Row
    SetValueByID('hdMRPRefID', '', ''); SetValueByID('hdMRPRefstring', '', '');
    //Set Blank For New Row
    

    arrIDs = MRPReturnStr.split("|");
    
   
    sMRPID = arrIDs[2];
    sMRPName = arrIDs[2];
    PODtlID = arrIDs[3];
    sMRPCostsheetID = arrIDs[0];
    sMRPCostsheetName = arrIDs[1];
    PActivityID = arrIDs[4];
    PActivityName = arrIDs[5];
    AddOnInfo = arrIDs[6];
    ItemID = arrIDs[7];
    ItemName = arrIDs[8];
    ColorID = arrIDs[9];
    ColorName = arrIDs[10];
    SizeGroupID = arrIDs[11];
    SizeGroupName = arrIDs[12];
    Qty = arrIDs[13];
    InputMaterial = arrIDs[20];
    OutpuMaterial = arrIDs[21];
    ItemDesrc = arrIDs[14];

    Rate = arrIDs[15];
    Capacity = arrIDs[16];
    CapacityUnit = arrIDs[17];
    PerUnitRate = arrIDs[18];
    TotalValue = arrIDs[19];
    

    MRPRef_Ref_DetailAdd(sMRPCostsheetID, PActivityID, PActivityName, ItemID, ItemName, ItemDesrc, ColorID, ColorName, SizeGroupID, SizeGroupName);
   
    // --- Check If Duplicate --------------
    for (i = MRPRef_Heading_Rows; i < MRPRef_Records; i++) {

        // Validate Duplicacy
       
        if (GetValueByID('hdMRPRef_CSID_' + i).trim() == sMRPCostsheetID.trim()) {
            MRPRef_SetIndex(i);
            return;
        }
    }


    VPO_MRPRef_AddNew(sMRPID, sMRPName, PODtlID, sMRPCostsheetID, sMRPCostsheetName, PActivityID, PActivityName, AddOnInfo, ItemName, ItemID, ColorName, SizeGroupName, Qty, Rate, Capacity, CapacityUnit, PerUnitRate, TotalValue, Rate, Capacity, InputMaterial, OutpuMaterial, 1);
    CalculateGoodsValue_31();
    // --- Focus on New Row ----------------
    MRPRef_SetIndex(MRPRef_Records - 1);
   // --- Focus on New Row ----------------
}
// ============= On Help Selected Row Add ========================================================BY DK







// ============= Add New Row in MRP Ref Table ====================================================BY DK
function VPO_MRPRef_AddNew(sMRPID, sMRPNo, sPOItemDtlID, sMRPCSID, sMRPCSNo, sMRPPActivityID, sMRPPActivityName, sMRPPActivityAddOn, ItemName, ItemID, sColor, sSizeGroup, sMRPQty, Rate, Capacity, CapacityUnit, RateCountPerUnit, TValue, MRPFix_Rate, MRPFix_Capacity, InputMaterial, OutpuMaterial, iSelected) {
    if (tblMRPRef_Table == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell,Input_Return,Output_Return;
    
    iRow = MRPRef_Records;
    objRow = tblMRPRef_Table.insertRow(iRow);
    MRPRef_Records++;
   
    objRow.setAttribute("id", "trVPOMRPRef_" + iRow + "");
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;

    for (i = 0; i < MRPRef_Cols; i++) {
        objCell = objRow.insertCell(i);

        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - MRPRef_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMRPRef_HdrID_" + (iRow) + "' id='hdMRPRef_HdrID_" + (iRow) + "' value='" + sMRPID + "' />";
                sHTML += "<input type='hidden' name='hdMRPRef_CSID_" + (iRow) + "' id='hdMRPRef_CSID_" + (iRow) + "' value='" + sMRPCSID + "' />";
                sHTML += "<input type='hidden' name='hdJWORate_" + (iRow) + "' id='hdJWORate_" + (iRow) + "' value='" + Rate + "' />";
                sHTML += "<input type='hidden' name='hdJWOCapacity_" + (iRow) + "' id='hdJWOCapacity_" + (iRow) + "' value='" + Capacity + "' />";
                sHTML += "<input type='hidden' name='hdMRPJWORate_" + (iRow) + "' id='hdMRPJWORate_" + (iRow) + "' value='" + MRPFix_Rate + "' />";
                sHTML += "<input type='hidden' name='hdMRPJWOCapacity_" + (iRow) + "' id='hdMRPJWOCapacity_" + (iRow) + "' value='" + MRPFix_Capacity + "' />";
                break;
            case 1:             // CheckBob
                sHTML = "<input type='checkbox' id='chkMRPRef_Chk_" + iRow + "' name='chkMRPRef_Chk_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:             // MRP No       

                sHTML = "<a class='questions Bold SmallCaps' name='txtMRPRefNo_" + iRow + "' id='txtMRPRefNo_" + iRow + "'  href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',1,'" + sMRPID + "') >"
                sHTML += "" + sMRPNo + "</a>"
                sHTML += "<input type='hidden' name='hdMRPRef_ItemID_" + (iRow) + "' id='hdMRPRef_ItemID_" + (iRow) + "' value='" + ItemID + "' />";
                     
             
                break;
            case 3:             // Production Activity                
                sHTML = "<input type='text' name='txtAActivity_Name_" + iRow + "' id='txtAActivity_Name_" + iRow + "' "
                + " maxlength='500' value='" + sMRPPActivityName + "' " + " "
                + " class='InputNoBorder questext2' readonly style='text-align:center;" + "; background-Color: transparent;' />";
                sHTML += "<input type='hidden' name='hdMRPRef_ActivityID_" + (iRow) + "' id='hdMRPRef_ActivityID_" + (iRow) + "' value='" + sMRPPActivityID + "' />";
                sHTML += "</br>";   // AddOn   
                sHTML += "<input type='text' name='txtAActivity_AddOn_" + iRow + "' id='txtAActivity_AddOn_" + iRow + "' "
                 + " maxlength='500' value='" + sMRPPActivityAddOn.trim() + "' " + " "
                 + " class='InputNoBorder questext2'  style='text-align:center;width:80px;background-Color: transparent;' PlaceHolder='AddOn Info' readonly />";
                break;


            case 4:             // Item No      

                sHTML = "<a class='questions Bold SmallCaps' name='txtItemName_" + iRow + "' id='txtItemName_" + iRow + "'  href=javascript:jsCallMasterForm('SET','" + ItemID + "') >"
                sHTML += "" + ItemName + "</a>"
                sHTML += "<input type='hidden' name='hdMRPRef_ItemID_" + (iRow) + "' id='hdMRPRef_ItemID_" + (iRow) + "' value='" + ItemID + "' />";
                break;

            case 25:             // Qty                
                sHTML = "<input type='text' name='txtMRP_Qty_" + iRow + "' id='txtMRP_Qty_" + iRow + "' "
                + " maxlength=10 value='" + sMRPQty + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:60px; text-align:center;" + "; background-Color: transparent;' />";
                break;
            case 5:             // Input Material
                Input_Return = ""
                sHTML = "<input type='hidden' name='hdMRP_InputDtl_" + iRow + "' id='hdMRP_InputDtl_" + iRow + "' value='" + InputMaterial + "' />";
                sHTML += "<table name='InputItem_tbl_" + iRow + "' id='InputItem_tbl_" + iRow + "'  cellspacing='0' cellpadding='1'  border='0' width='100%'>"
                Input_Return = VPO_MRPRef_InputMaterialAddRow(InputMaterial, iRow);
                sHTML += Input_Return;
                sHTML += "</table>"
                
                break;

            case 6:             // output Material
                sHTML = "<input type='hidden' name='hdMRP_OutputDtl_" + iRow + "' id='hdMRP_OutputDtl_" + iRow + "' value='" + OutpuMaterial + "' />";
                sHTML += "<table name='OutputItem_tbl_" + iRow + "' id='OutputItem_tbl_" + iRow + "'  cellspacing='0' cellpadding='1' border='0' width='100%'>"
                //sHTML += "<tr class='silver'><td width='20%' align='center'>S.No</td><td width='50%' align='center'>Item</td><td width='30%' colspan='2' align='center'>Qty</td></tr>"
                Output_Return = VPO_MRPRef_OutputMaterialAddRow(OutpuMaterial, iRow);
                sHTML += Output_Return;
                sHTML += "</table>"

                break;
            case 7:             //Capacity/day 
                sHTML = "<input type='text' name='txtMRP_Capacity_" + iRow + "' id='txtMRP_Capacity_" + iRow + "' "
                + " maxlength=10 value='" + Capacity + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:60px; text-align:center;" + "; background-Color: transparent;' onchange=javascript:JWO_ValueCalculate(" + iRow + ") />";
                break;
            case 8:             //Rate
                sHTML = "<input type='text' name='txtMRP_Rate_" + iRow + "' id='txtMRP_Rate_" + iRow + "' "
                + " maxlength=10 value='" + Rate + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:60px; text-align:center;background-Color: transparent;' onchange=javascript:JWO_ValueCalculate(" + iRow + ") />";
                sHTML += "<br><div name='DivMRPRate_" + iRow + "' id='DivMRPRate_" + iRow + "' style='color:red'></div>";
                break;
            case 9:             //Unit
                sHTML = "<input type='text' name='txtMRP_Unit_" + iRow + "' id='txtMRP_Unit_" + iRow + "' "
                + " maxlength=10 value='" + (CapacityUnit > 0 ? "hr" : "pc") + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:40px; text-align:center;" + "; background-Color: transparent;' />";
                sHTML += " <input type='hidden' name='hdMRP_CapacityUnit_" + iRow + "' id='hdMRP_CapacityUnit_" + iRow + "' value='" + CapacityUnit + "'  />";
                sHTML += " <input type='hidden' name='hdMRP_CountPerUnit_" + iRow + "' id='hdMRP_CountPerUnit_" + iRow + "' value='" + RateCountPerUnit + "'  />";
                sHTML += "<input type='text' name='txtMRP_Consumption_" + iRow + "' id='txtMRP_Consumption_" + iRow + "' maxlength=10 value='" + RateCountPerUnit + "'  class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:60px; text-align:center;background-Color: transparent;' onchange=javascript:JWO_ValueCalculate(" + iRow + ") />";
                break;
            case 10:             //Value
                sHTML = "<input type='text' name='txtMRP_Value_" + iRow + "' id='txtMRP_Value_" + iRow + "' "
                + " maxlength=10 value='" + TValue + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:60px; text-align:center;" + "; background-Color: transparent;'  />";
                break;
            default:
                continue;
                break;
        } // switch End

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";


        iWidth = ((i == 0 || i == 1 || i == 2 || i == 3 || i == 4 || i == 7 || i == 8 || i == 9) ? "1%" : "");
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : "center"));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }   // for    
    objRow.setAttribute("onclick", "MRPRef_SetIndex(" + iRow + ");"); 	//-- assign listindex --//    
}
// ============= Add New Row in MRP Ref Table ====================================================BY DK



// ============= Save Data MRP Ref========================================================================
function VPOMRPRef_Save() {
    var i, str = '', strFldSep = "!~|";

    for (i = MRPRef_Heading_Rows; i < MRPRef_Records; i++) {
        str += (IsBlank(str) ? "" : "|~!")
		    + GetValueByID('hdMRPRef_CSID_' + i) //MRP CostSheet ID =0
            + strFldSep + GetValueByID('hdMRPRef_HdrID_' + i) //MRP Hdr ID =1
            + strFldSep + GetValueByID('hdMRPRef_ActivityID_' + i) //MRP Production Activity ID =2
            + strFldSep + GetValueByID('txtAActivity_AddOn_' + i) //MRP Production Activity Add On =3
            + strFldSep + GetValueByID('hdMRPRef_ItemID_' + i) //MRP ItemID =4
		    + strFldSep + GetValueByID('txtMRP_Qty_' + i) //MRP Qty =5
            + strFldSep + GetValueByID('txtMRP_Rate_' + i) //MRP Rate =6
            + strFldSep + GetValueByID('txtMRP_Capacity_' + i) //MRP Capacity =7
            + strFldSep + GetValueByID('hdMRP_CapacityUnit_' + i) //MRP Capcaity Unit =8
            + strFldSep + GetValueByID('hdMRP_CountPerUnit_' + i) //MRP Rate Count Per Unit =9
            + strFldSep + GetValueByID('txtMRP_Value_' + i) //Total Value =10
            + strFldSep + GetValueByID('hdMRPJWORate_' + i) //MRP Rate =11
            + strFldSep + GetValueByID('hdMRPJWOCapacity_' + i) //MRP Capcaity =12
            + strFldSep + GetInputString(i) //MRP InputString =13
            + strFldSep + GetOutputString(i) //MRP InputString =13
		    + strFldSep + GetValueByID('chkMRPRef_Chk_' + i, 'nchk'); //=Checked=15

      

    }
  
    SetValueByID('hdMRPRef_Save', '', str);
    return false;

}

function GetInputString(Row) {
   var  s = "", sep = "~";
    var Input = GetValueByID('hdMRP_InputDtl_' + Row);
    var Tbl = GetObjectByID('InputItem_tbl_' + Row);
    if (Tbl == null) {return ""; }
    var Index = Tbl.rows.length;
    if (Index < 1) { return ""; }
    for (var r = 0; r < Index; r++) {
        s += (IsBlank(s) ? "" : ")(");
        s += "" + GetValueByID('hdItemMRPpRowID_I_' + Row + '_' + r);  //RowID--0
        s += sep + GetValueByID('hdMaterialID_' + Row + '_' + r);  //Item ID--1
        s += sep + GetValueByID('hdMaterialDescr_' + Row + '_' + r);  //Item Descr--2
        s += sep + GetValueByID('txtItemQty_I_' + Row + '_' + r);  //ItemQty--3
        s += sep + GetValueByID('hdItemUnitID_I_' + Row + '_' + r);  //UnitID--4
        s += sep + GetValueByID('txtInputItemQtyUnit_MRP_' + Row + '_' + r);  //UnitName--5
        s += sep + GetValueByID('hdNumvalID_' + Row + '_' + r);  //Numval--6
        s += sep + GetValueByID('hdIssuePlace_' + Row + '_' + r);  //IssuePlace ID--7
        s += sep + GetValueByID('txtIssuePlace_' + Row + '_' + r);  //IssuePlace--8


        s += sep + GetValueByID('hdMatIsColor_I_' + Row + '_' + r);  //Is Color--9
        s += sep + GetValueByID('hdMatIsSize_I_' + Row + '_' + r);  //Is Size--10
        s += sep + GetValueByID('hdMatColorID_I_' + Row + '_' + r);  //ColorID--11
        s += sep + GetValueByID('hdMatSizeID_I_' + Row + '_' + r);  //SizeID--12
        s += sep + getNumeric(GetValueByID('txtMatWidth_I_' + Row + '_' + r));  //MatWidth--13

    }

    return s;
}
function GetOutputString(Row) {
    var s = "", sep = "~";
    var Output = GetValueByID('hdMRP_OutputDtl_' + Row);
    var Tbl = GetObjectByID('OutputItem_tbl_' + Row);
    if (Tbl == null) { return ""; }
    var Index = Tbl.rows.length;
    if (Index < 1) { return ""; }
    for (var r = 0; r < Index; r++) {
        s += (IsBlank(s) ? "" : ")(");
        s += GetValueByID('hdItemMRPpRowID_O_' + Row + '_' + r);  //RowID--0
        s += sep + GetValueByID('hdMaterialID_O_' + Row + '_' + r);  //Item ID--1
        s += sep + GetValueByID('hdMaterialDesc_O_' + Row + '_' + r);  //Item Descr--2
        s += sep + GetValueByID('txtItemQty_O_' + Row + '_' + r);  //ItemQty--3
        s += sep + GetValueByID('hdMatUnitID_O_' + Row + '_' + r);  //UnitID--4
        s += sep + GetValueByID('hdMatUnitDS_O_' + Row + '_' + r);  //UnitName--5
        s += sep + GetValueByID('txtItemAddOn_O_' + Row + '_' + r);  //Add On--6
        s += sep + '';  //DelvPlace ID--7
        s += sep + '';   //DelvPlace--8

        s += sep + GetValueByID('hdMatIsColor_O_' + Row + '_' + r);  //IsColor--9
        s += sep + GetValueByID('hdMatIsSize_O_' + Row + '_' + r);  //IsSize--10
        s += sep + GetValueByID('hdMatColorID_O_' + Row + '_' + r);  //Add On--11
        s += sep + GetValueByID('hdMatSizeID_O_' + Row + '_' + r);  //Add On--12

        s += sep + '';   //DelvPlace--13
        s += sep + '';   //DelvPlace--14
        s += sep + GetValueByID('chk_GSMChk_' + Row + '_' + r, 'nchk');   //GSM Applicable--15
        s += sep + GetValueByID('txtGSM_O_' + Row + '_' + r);   //GSM Value--16
        s += sep + '';   //DelvPlace--17

    }

    return s;
}


// ============= Save Data MRP Ref========================================================================

// ============= MRP Ref Header Part Insert Update============================================By Deepak=================///////
// ============= MRP Ref Header Part Insert Update============================================By Deepak=================///////



// ============= Input Material Detail Insert & Update============================================By Deepak
var MRPRefInput_Table = null;
var MRPRefInput_Heading_Rows = 0;
var MRPRefInput_Cols = 0;
var MRPRefInput_Records = 0;
var MRPRefInput_ListIndex = -1;
var MRPRefInput_ItemData = new Array();

function VPO_MRPRef_InputMaterialAddRow(InputMaterial, RowID) {

    var i_In,i_CategoryID,i_ItemTypeID, i_Mainstr, iRow_In, sHTML_In, sMRPInputpRowID, MaterialID, MaterialDescr, MaterialQty, MaterialUnitName, MaterialUnitID, numval, IssuePlace = "", IssuePlaceID = "", DelvPlace = "", DelvPlaceID = "";
    var I_ColorID, I_ColorDS, I_SizeID, I_SizeDS,i_InHandStock=0,IssuedToStock=0,VPO_PROWID='',MRPT_QTY=0,MRP_REMQTY=0,IsColor=0,IsSize=0,MatWidth;
    var MRPInputMainstr = new Array();
  
    MRPInputMainstr = InputMaterial.split(")(");
    sHTML_In = "";
    for (i_Mainstr = 0; i_Mainstr < MRPInputMainstr.length-1; i_Mainstr++) {
        var MRPInputSubstr = new Array();
        MRPInputSubstr = MRPInputMainstr[i_Mainstr].split("~");
        if (MRPInputSubstr.length > 22) {
            sMRPInputpRowID = MRPInputSubstr[0];
            MaterialID = MRPInputSubstr[1];
            MaterialDescr = MRPInputSubstr[2];
            MaterialQty = getNumeric(MRPInputSubstr[3]);
            MaterialUnitName = MRPInputSubstr[5];
            MaterialUnitID = MRPInputSubstr[4];
            numval = getInteger(MRPInputSubstr[6]);
            IssuePlaceID = MRPInputSubstr[7];
            IssuePlace = MRPInputSubstr[8];
            i_ItemTypeID = MRPInputSubstr[9];
            i_CategoryID = MRPInputSubstr[10];

            I_ColorID = MRPInputSubstr[11];
            I_ColorDS = MRPInputSubstr[12];
            I_SizeID = MRPInputSubstr[13];
            I_SizeDS = MRPInputSubstr[14];
            i_InHandStock = getNumeric(MRPInputSubstr[15]);
            IssuedToStock = getNumeric(MRPInputSubstr[17]);
            VPO_PROWID = MRPInputSubstr[16];
            MRPT_QTY = getNumeric(MRPInputSubstr[20]);
            MRP_REMQTY = getNumeric(MRPInputSubstr[19]);

            IsColor = getInteger(MRPInputSubstr[21]);
            IsSize = getInteger(MRPInputSubstr[22]);
            MatWidth = getNumeric(MRPInputSubstr[23]);
        }
        var sTrxType = (MRPRef_VPOTypeID == "31" ? "24" : "26");
        var iRefOpen = (getNumeric(MaterialQty) > getNumeric(IssuedToStock) ? 1 : 2);
        //Material TR Insert

        sHTML_In += "<tr name='tr_Input_" + RowID + "_" + i_Mainstr + "' id='tr_Input_" + RowID + "_" + i_Mainstr + "'>"
        sHTML_In += "<td class='BorderBottom BorderRight' valign='top'>" //Input Material Sr. No.	
        sHTML_In += "&nbsp;<span class='questext2'>" + (i_Mainstr + 1) + ".</span>&nbsp;";
        sHTML_In += "<input type='hidden' name='hdItemMRPpRowID_I_" + RowID + "_" + i_Mainstr + "' id='hdItemMRPpRowID_I_" + RowID + "_" + i_Mainstr + "' value='" + sMRPInputpRowID + "' />";
        sHTML_In += "<input type='hidden' name='hdMaterialID_" + RowID + "_" + i_Mainstr + "' id='hdMaterialID_" + RowID + "_" + i_Mainstr + "' value='" + MaterialID + "' />";
        sHTML_In += "<input type='hidden' name='hdNumvalID_" + RowID + "_" + i_Mainstr + "' id='hdNumvalID_" + RowID + "_" + i_Mainstr + "' value='" + numval + "' />";
        sHTML_In += "<input type='hidden' name='hdMaterialDescr_" + RowID + "_" + i_Mainstr + "' id='hdMaterialDescr_" + RowID + "_" + i_Mainstr + "' value='" + MaterialDescr + "' />";
        sHTML_In += "<input type='hidden' name='hdMatColorID_I_" + RowID + "_" + i_Mainstr + "' id='hdMatColorID_I_" + RowID + "_" + i_Mainstr + "' value='" + I_ColorID + "' />";
        sHTML_In += "<input type='hidden' name='hdMatColorDS_I_" + RowID + "_" + i_Mainstr + "' id='hdMatColorDS_I_" + RowID + "_" + i_Mainstr + "' value='" + I_ColorDS + "' />";
        sHTML_In += "<input type='hidden' name='hdMatSizeID_I_" + RowID + "_" + i_Mainstr + "' id='hdMatSizeID_I_" + RowID + "_" + i_Mainstr + "' value='" + I_SizeID + "' />";
        sHTML_In += "<input type='hidden' name='hdMatSizeDS_I_" + RowID + "_" + i_Mainstr + "' id='hdMatSizeDS_I_" + RowID + "_" + i_Mainstr + "' value='" + I_SizeDS + "' />";
        sHTML_In += "<input type='hidden' name='hdMatIsColor_I_" + RowID + "_" + i_Mainstr + "' id='hdMatIsColor_I_" + RowID + "_" + i_Mainstr + "' value='" + IsColor + "' />";
        sHTML_In += "<input type='hidden' name='hdMatIsSize_I_" + RowID + "_" + i_Mainstr + "' id='hdMatIsSize_I_" + RowID + "_" + i_Mainstr + "' value='" + IsSize + "' />";
                sHTML_In += "<input type='hidden' name='hdMat_InHandStock_" + RowID + "_" + i_Mainstr + "' id='hdMat_InHandStock_" + RowID + "_" + i_Mainstr + "' value='" + i_InHandStock + "' />";
        sHTML_In += "</td>";  //Input Material Sr. No.	

        //Material Name
        sHTML_In += "<td class='BorderBottom BorderRight questext2' style='width:100px;background-Color: transparent;' valign='top'>"

        sHTML_In += "<a class='questions Bold SmallCaps' style='width:100px;' name='txtItemNameA_I_" + RowID + "_" + i_Mainstr + "' id='txtItemNameA_I_" + RowID + "_" + i_Mainstr + "'  "
        if (numval == 0) {
            sHTML_In += "href=javascript:jsCallMasterForm('MATERIALENT','" + i_ItemTypeID + "','" + i_CategoryID + "','" + MaterialID + "') title='Material Code' >"
        }
        else {
            sHTML_In += "href=javascript:jsCallMasterForm('SET','" + MaterialID + "') title='Item Code'>"
        }
        sHTML_In += " " + MaterialDescr + "</a>"
        sHTML_In += "<table cellspacing='0' cellpadding='0' border='0' width='100%'>";
        if (IsColor > 0 ) {
            sHTML_In += "<tr height='22'>";
            sHTML_In += "<td class='questext2' align='left'>Color:</td>";

            sHTML_In += "<td align='left'>";
            sHTML_In += "<input type='text' placeholder='Select Color' value='" + I_ColorDS + "' id='txtMatColorDS_I_" + RowID + "_" + i_Mainstr + "' name='txtMatColorDS_I_" + RowID + "_" + i_Mainstr + "' class='InputBorder questext2' style='width:100px;background-color:transparent;text-align:right' readonly />";
            sHTML_In += "</td>";

            sHTML_In += "<td align='left'>";
            if (MRPRef_IsEnabled < 1) {
                sHTML_In += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtMatColorDS_I_" + (RowID) + "_" + i_Mainstr + "','hdMatColorID_I_" + (RowID) + "_" + i_Mainstr + "') alt='Select Color' title='Select Color' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />";
            }
            sHTML_In += "</td>";
            
            sHTML_In += "</tr>";
        }
        if (IsSize > 0) {
            sHTML_In += "<tr height='22'>";
            if (numval == 0) {
                sHTML_In += "<td class='questext2' align='left'>Width:</td>";
                sHTML_In += "<td align='left'>";
                sHTML_In += "<input type='text' placeholder='Width' value='" + MatWidth + "' id='txtMatWidth_I_" + RowID + "_" + i_Mainstr + "' name='txtMatWidth_I_" + RowID + "_" + i_Mainstr + "' class='InputBorder questext2' style='width:100px;background-color:transparent;text-align:right' " + (MRPRef_IsEnabled > 0 || IsSize < 1 ? "readonly" : "") + " />";
                sHTML_In += "</td>";
                sHTML_In += "<td align='left'></td>";
            }
            else {
                sHTML_In += "<td class='questext2' align='left'>SizeGroup:</td>";
                sHTML_In += "<td align='left' colspan='2'>";
                sHTML_In += "<input type='text' placeholder='Size Group' value='" + I_SizeDS + "' id='txtSizeGroupDS_" + RowID + "_" + i_Mainstr + "' name='txtSizeGroupDS_" + RowID + "_" + i_Mainstr + "' class='InputNoBorder questext2' style='width:100px;background-color:transparent;text-align:right' readonly />";
                sHTML_In += "</td>";
            }
            sHTML_In += "</tr>";
        }
        sHTML_In += "<tr height='22'>";
        sHTML_In += "<td class='questext2' align='left'>IssuePlace:</td>";
        sHTML_In += "<td align='left'>";
        sHTML_In += "<input type='text' placeholder='Issue Place' value='" + IssuePlace + "' id='txtIssuePlace_" + RowID + "_" + i_Mainstr + "' name='txtIssuePlace_" + RowID + "_" + i_Mainstr + "' class='InputBorder questext2' style='width:100px;background-color:transparent;text-align:right' readonly />";
        sHTML_In += "<input type='hidden' name='hdIssuePlace_" + RowID + "_" + i_Mainstr + "' id='hdIssuePlace_" + RowID + "_" + i_Mainstr + "' value='" + IssuePlaceID + "' />";
        sHTML_In += "</td>";
        sHTML_In += "<td align='left'>";
        //sHTML_In += "<a class='questions' style='color:#FF5500;' href=javascript:CheckStockAval_Help(" + RowID + "," + i_Mainstr + ",'" + MaterialID + "'," + numval + ") >Check Stock</a>";
        if (MRPRef_IsEnabled < 1) {
            sHTML_In += "<img style='cursor: pointer' onclick=javascript:CheckStock_Help('31_" + numval + "','" + RowID + "_" + i_Mainstr + "',0) alt='Issue Place' title='Issue Place' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />";
        }
       // sHTML_In += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('793','" + "txtIssuePlace_" + RowID + "_" + i_Mainstr + "" + "','" + "hdIssuePlace_" + RowID + "_" + i_Mainstr + "" + "') alt='Issue Place' title='Issue Place' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />";
        sHTML_In += "</td>";
        sHTML_In += "</tr>";
        sHTML_In += "<tr>";
        sHTML_In += "<td align='right' colspan='3'>";
        sHTML_In += "<a class='questions Bold' href=javascript:PreviousProcessStock(" + RowID + "," + i_Mainstr + ")>Previous Processed Stock</a>";
        sHTML_In += "</td>";
        sHTML_In += "</tr>";
        sHTML_In += "<tr>";
        sHTML_In += "<td class='questext2' align='center' colspan='3'>";

        if (IssuePlaceID != "") {
            //sHTML_In += (MaterialQty <= i_InHandStock ? "<div style='color:green;'  id='STKDIV_" + RowID + "_" + i_Mainstr + "' name='STKDIV_" + RowID + "_" + i_Mainstr + "' >In Hand Stock:" + i_InHandStock + "</div>" : "<div style='color:red;'  id='STKDIV_" + RowID + "_" + i_Mainstr + "' name='STKDIV_" + RowID + "_" + i_Mainstr + "' >In Hand Stock:" + i_InHandStock + "</div>");
        }
        else {
            sHTML_In += "<div style='color:red;' id='STKDIV_" + RowID + "_" + i_Mainstr + "' name='STKDIV_" + RowID + "_" + i_Mainstr + "' >Select Issue Place</div>";
        }
        sHTML_In += "</td>";
        sHTML_In += "</tr>";

        sHTML_In += "</table>";
        sHTML_In += "</td>"
        //Material Name

        sHTML_In += "<td class='BorderBottom questext2' align='right'>"
//        sHTML_In += "<input type='text' name='txtItemQty_I_" + RowID + "_" + i_Mainstr + "' id='txtItemQty_I_" + RowID + "_" + i_Mainstr + "' "
//                + " maxlength=10 value='" + MaterialQty + "' " + " "
//                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:50px; text-align:right;" + "; background-Color: transparent;' /> ";
//        sHTML_In += "<span class='InputNoBorder questext2' style='textalign:left;background-Color: transparent;'>" + MaterialUnitName + "</span>";
//        sHTML_In += "<input type='text' name='txtInputItemQtyUnit_MRP_" + RowID + "_" + i_Mainstr + "' id='txtInputItemQtyUnit_MRP_" + RowID + "_" + i_Mainstr + "' "
//          + " value='" + MaterialUnitName + "' " + " "
//            + " class='InputNoBorder questext2' readonly" + " style='textalign:left;width:50px;background-Color: transparent;' Place='Unit' />";

//        sHTML_In += "<input type='hidden' name='hdItemUnitID_I_" + RowID + "_" + i_Mainstr + "' id='hdItemUnitID_I_" + RowID + "_" + i_Mainstr + "' value='" + MaterialUnitID + "' />";
//        sHTML_In += "<div id='DivStockAval_" + RowID + "_" + i_Mainstr + "' name='DivStockAval_" + RowID + "_" + i_Mainstr + "'></div>";


        sHTML_In += "<table cellspacing='0' cellpadding='0' border='0' width='100%'>";
        
        sHTML_In += "<tr height='22'>";
        sHTML_In += "<td class='questext2 BorderBottom' align='left'>Qty:</td>";
        sHTML_In += "<td class='questext2 BorderBottom' align='right'>";
        
        sHTML_In += "<input type='text' name='txtItemQty_I_" + RowID + "_" + i_Mainstr + "' id='txtItemQty_I_" + RowID + "_" + i_Mainstr + "' "
        sHTML_In += " maxlength=10 value='" + MaterialQty + "' " + " "
        sHTML_In += " class='InputBorder questext2' onblur='checkMoney(this, 0)' onchange=javascript:NotMoreThan(this,'" + RowID + "','" + i_Mainstr + "') style='width:50px; text-align:right;background-Color: transparent;' " + (MRPRef_IsEnabled < 1 || MRP_REMQTY > 0 ? "" : "readonly") + " /> ";
        
        sHTML_In += "</td>";
        sHTML_In += "<td class='questext2 BorderBottom' align='left'>";
        sHTML_In += "<input type='hidden' name='hdItemUnitID_I_" + RowID + "_" + i_Mainstr + "' id='hdItemUnitID_I_" + RowID + "_" + i_Mainstr + "' value='" + MaterialUnitID + "' />";
        sHTML_In += "<span class='InputNoBorder questext2' style='textalign:left;background-Color: transparent;'>" + MaterialUnitName + "</span>";
        sHTML_In += "</td>";
        sHTML_In += "</tr>";
        if (MRPRef_IsEnabled < 1) {
            sHTML_In += "<tr height='22'>";
            sHTML_In += "<td class='questext2 BorderBottom' align='left'>Max Remaining Qty:</td>";
            sHTML_In += "<td class='questext2 BorderBottom' align='right'>";
            sHTML_In += "<input type='text' name='txtRemaining_I_" + RowID + "_" + i_Mainstr + "' id='txtRemaining_I_" + RowID + "_" + i_Mainstr + "' "
            sHTML_In += " maxlength=10 value='" + MRP_REMQTY + "' " + " "
            sHTML_In += " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:50px; text-align:right;background-Color: transparent;' /> ";
            sHTML_In += "</td>";
            sHTML_In += "<td class='questext2 BorderBottom' align='left'>";
            sHTML_In += "<span class='InputNoBorder questext2' style='textalign:left;background-Color: transparent;'>" + MaterialUnitName + "</span>";
            sHTML_In += "</td>";
            sHTML_In += "</tr>";
        }
        else {
            sHTML_In += "<tr height='22'>";
            sHTML_In += "<td class='questext2 BorderBottom' align='left'>Total Qty:</td>";
            sHTML_In += "<td class='questext2 BorderBottom' align='right'>";
            sHTML_In += "<span class='InputNoBorder questext2' style='textalign:left;background-Color: transparent;'>" + MRPT_QTY + "</span>";
            sHTML_In += "</td>";
            sHTML_In += "<td class='questext2 BorderBottom' align='left'>";
            sHTML_In += "<span class='InputNoBorder questext2' style='textalign:left;background-Color: transparent;'>" + MaterialUnitName + "</span>";
            sHTML_In += "</td>";
            sHTML_In += "</tr>";
        }
        sHTML_In += "<tr height='22'>";
        sHTML_In += "<td class='questext2' align='left'>Issued Qty:</td>";
        sHTML_In += "<td class='questext2' align='center' colspan='2'>";
        if (numval == 0) {
            sHTML_In += "<a class='questext2 Bold SmallCaps' title='Issued Qty Challan Detail' onclick=javascript:jsCallMasterForm('STOCKNAV','302022000','','" + VPO_PROWID + "',0,'" + sTrxType + "'," + iRefOpen + ")  style='cursor: pointer'>" + IssuedToStock + "</a>";
         }
        else {
            sHTML_In += "<a class='questext2 Bold SmallCaps' title='Issued Qty Challan Detail' onclick=javascript:jsCallMasterForm('STOCKNAV','302021000','','" + VPO_PROWID + "',1,'" + sTrxType + "'," + iRefOpen + ")  style='cursor: pointer'>" + IssuedToStock + "</a>";
        }
        sHTML_In += "</td>";
        sHTML_In += "</tr>";
        sHTML_In += "</table>";
        sHTML_In += "<div id='DivStockAval_" + RowID + "_" + i_Mainstr + "' name='DivStockAval_" + RowID + "_" + i_Mainstr + "'></div>";

        sHTML_In += "</td>"

      

        sHTML_In += "</tr>"

        //Material TR Insert
    }
    

    
    


      return sHTML_In;
}

// ============= Input Material Detail Insert & Update============================================By Deepak





// ============= Output Material Detail Insert & Update============================================By Deepak

function VPO_MRPRef_OutputMaterialAddRow(OutputMaterial, RowID) {

    var IsColor, IsSize, i_O, Mainstr_O, iRefOpen = 1, sTrxType = "", IGSMApplicable = 0, sGSMValue = 0, iRow_O, sHTML_O, sMRPRecQty_O = 0, sMRPpRowID_O, MaterialID_O, MaterialDescr_O, MaterialQty_O, MaterialUnitName_O, MaterialUnitID_O, MaterialAddOn_O;
    var MRPMainstr_O = new Array();
    var VPO_PROWID = '', MRPT_QTY = 0, MRP_REMQTY=0;
    //MRPRef_IsEnabled
    var I_ColorID = "", I_ColorDS = "", I_SizeID = "", I_SizeDS="";
    MRPMainstr_O = OutputMaterial.split(")(");
    sHTML_Out = "";
    for (Mainstr_O = 0; Mainstr_O < MRPMainstr_O.length - 1; Mainstr_O++) {
        var MRPSubstr_O = new Array();
        MRPSubstr_O = MRPMainstr_O[Mainstr_O].split("~");
        
        if (MRPSubstr_O.length > 21) {
            sMRPpRowID_O = MRPSubstr_O[0];
            MaterialID_O = MRPSubstr_O[1];
            MaterialDescr_O = MRPSubstr_O[2];
            MaterialQty_O = MRPSubstr_O[3];
            MaterialUnitName_O = MRPSubstr_O[5];
            MaterialUnitID_O = MRPSubstr_O[4];
            MaterialAddOn_O = MRPSubstr_O[6];
            IGSMApplicable = getInteger(MRPSubstr_O[15]);
            sGSMValue = getNumeric(MRPSubstr_O[16]);
            sMRPRecQty_O = getNumeric(MRPSubstr_O[17]);
            VPO_PROWID = MRPSubstr_O[18];
            MRP_REMQTY = getNumeric(MRPSubstr_O[19]);
            MRPT_QTY = getNumeric(MRPSubstr_O[20]);

            I_ColorID = MRPSubstr_O[11];
            I_ColorDS = MRPSubstr_O[12];
            I_SizeID = MRPSubstr_O[13];
            I_SizeDS = MRPSubstr_O[14];
            IsColor = getInteger(MRPSubstr_O[21]);
            IsSize = getInteger(MRPSubstr_O[22]);
            
        }
        
        sTrxType = (MRPRef_VPOTypeID == "31" ? "14" : "31");
        iRefOpen = (getNumeric(MaterialQty_O) > getNumeric(sMRPRecQty_O) ? 1 : 2);
        sHTML_Out += "<tr name='tr_OutPut_" + RowID + "_" + Mainstr_O + "' id='tr_OutPut_" + RowID + "_" + Mainstr_O + "'>"

        sHTML_Out += "<td align='left' valign='Top' class='BorderBottom BorderRight'>" //Input Material Sr. No.	
        sHTML_Out += "&nbsp;<span class='questext2'>" + (Mainstr_O + 1) + ".</span>&nbsp;";
        sHTML_Out += "<input type='hidden' name='hdItemMRPpRowID_O_" + RowID + "_" + Mainstr_O + "' id='hdItemMRPpRowID_O_" + RowID + "_" + Mainstr_O + "' value='" + sMRPpRowID_O + "' />";
        sHTML_Out += "<input type='hidden' name='hdMaterialID_O_" + RowID + "_" + Mainstr_O + "' id='hdMaterialID_O_" + RowID + "_" + Mainstr_O + "' value='" + MaterialID_O + "' />";
        sHTML_Out += "<input type='hidden' name='hdMaterialDesc_O_" + RowID + "_" + Mainstr_O + "' id='hdMaterialDesc_O_" + RowID + "_" + Mainstr_O + "' value='" + MaterialDescr_O + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatUnitID_O_" + RowID + "_" + Mainstr_O + "' id='hdMatUnitID_O_" + RowID + "_" + Mainstr_O + "' value='" + MaterialUnitID_O + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatUnitDS_O_" + RowID + "_" + Mainstr_O + "' id='hdMatUnitDS_O_" + RowID + "_" + Mainstr_O + "' value='" + MaterialUnitName_O + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatIsColor_O_" + RowID + "_" + Mainstr_O + "' id='hdMatIsColor_O_" + RowID + "_" + Mainstr_O + "' value='" + IsColor + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatIsSize_O_" + RowID + "_" + Mainstr_O + "' id='hdMatIsSize_O_" + RowID + "_" + Mainstr_O + "' value='" + IsSize + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatColorID_O_" + RowID + "_" + Mainstr_O + "' id='hdMatColorID_O_" + RowID + "_" + Mainstr_O + "' value='" + I_ColorID + "' />";
        sHTML_Out += "<input type='hidden' name='hdMatSizeID_O_" + RowID + "_" + Mainstr_O + "' id='hdMatSizeID_O_" + RowID + "_" + Mainstr_O + "' value='" + I_SizeID + "' />";
        sHTML_Out += "</td>" //Input Material Sr. No.	

        //Material Name
        sHTML_Out += "<td nowrap  align='left' valign='Top' class='BorderBottom BorderRight questext2'>"

        sHTML_Out += "<a class='questions Bold SmallCaps' style='width:100px;' name='txtItemNameA_O_" + RowID + "_" + Mainstr_O + "' id='txtItemNameA_O_" + RowID + "_" + Mainstr_O + "'  href=javascript:jsCallMasterForm('SET','" + MaterialID_O + "') >"
        sHTML_Out += "" + MaterialDescr_O + "</a>"
        sHTML_Out += "</br>";   // AddOn

        sHTML_Out += "<table width='100%' cellspacing='0' cellpadding='0' border='0'>";
        
        sHTML_Out += "<tr height='20px'>";
        sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Add On:<td>";
        sHTML_Out += "<td align='left'  valign='Top' class='questext2 BorderBottom' colspan='2'>";
        sHTML_Out += "<input type='text' name='txtItemAddOn_O_" + RowID + "_" + Mainstr_O + "' id='txtItemAddOn_O_" + RowID + "_" + Mainstr_O + "' "
                 + " maxlength='500' value='" + MaterialAddOn_O.trim() + "' " + " "
                 + " class='InputBorder questext2' style='width:100px;text-align:center;" + "; background-Color: transparent;' PlaceHolder='AddOn Info' readonly/>";
        sHTML_Out += "</td>";
        sHTML_Out += "</tr>";

        if (IsColor > 0) {
            sHTML_Out += "<tr height='20px'>";
            sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Color:<td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom'>";
            sHTML_Out += "<input type='text' placeholder='Select Color' value='" + I_ColorDS + "' id='txtMatColorDS_O_" + RowID + "_" + Mainstr_O + "' name='txtMatColorDS_O_" + RowID + "_" + Mainstr_O + "' class='InputBorder questext2' style='width:100px;background-color:transparent;text-align:right' readonly />";
            sHTML_Out += "</td>";
            sHTML_Out += "<td align='left'>";
            if (MRPRef_IsEnabled < 1) {
                sHTML_Out += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtMatColorDS_O_" + RowID + "_" + Mainstr_O + "','hdMatColorID_O_" + RowID + "_" + Mainstr_O + "') alt='Select Color' title='Select Color' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />";
            }
            sHTML_Out += "</td>";
            sHTML_Out += "</tr>";
        }





        if (IsSize > 0) {
            sHTML_Out += "<tr height='20px'>";
            sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Size Group:<td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colpsan='2'>";
            sHTML_Out += "<input type='text' placeholder='Size Group' value='" + I_SizeDS + "' id='txtSizeGroupDS_O_" + RowID + "_" + Mainstr_O + "' name='txtSizeGroupDS_O_" + RowID + "_" + Mainstr_O + "' class='InputNoBorder questext2' style='width:100px;background-color:transparent;text-align:right' readonly />";
            sHTML_Out += "</td>";
            sHTML_Out += "</tr>";
        }

        sHTML_Out += "</table>";

       
        sHTML_Out += "</td>"
        //Material Name

        sHTML_Out += "<td align='right' valign='Top' class='BorderBottom'>"
        
        sHTML_Out += "<table width='100%' cellspacing='0' cellpadding='0' border='0'>";
        sHTML_Out += "<tr height='20px'>";
        sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Order Qty:<td>";
        sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
        sHTML_Out += "<input type='text' name='txtItemQty_O_" + RowID + "_" + Mainstr_O + "' id='txtItemQty_O_" + RowID + "_" + Mainstr_O + "' "
                + " maxlength=10 value='" + MaterialQty_O + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)'  onchange=javascript:JWO_ValueCalculate(" + RowID + ") style='width:50px; text-align:center;background-Color: transparent;' " + (MRPRef_IsEnabled < 1 || MRP_REMQTY > 0 ? "" : "readonly") + " /> ";
        sHTML_Out += "<input type='hidden' name='hdItemUnitID_O_" + RowID + "_" + Mainstr_O + "' id='hdItemUnitID_O_" + RowID + "_" + Mainstr_O + "' value='" + MaterialUnitID_O + "'  />";
        sHTML_Out += "</td>";
        sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
        sHTML_Out += "" + MaterialUnitName_O + "";
        sHTML_Out += "</td>";
        sHTML_Out += "</tr>";
        sHTML_Out += "<tr  height='2px' style='visibility:hidden;'>";
        sHTML_Out += "<td align='left' class='questext2 SmallCaps BorderBottom'>";
        sHTML_Out += "GSM:";
        sHTML_Out += "<td>";
        sHTML_Out += "<td align='center' class='BorderBottom' >";
        sHTML_Out += "<input type='text' name='txtGSM_O_" + RowID + "_" + Mainstr_O + "' id='txtGSM_O_" + RowID + "_" + Mainstr_O + "' maxlength=10 value='" + (IGSMApplicable < 1 ? "" : sGSMValue) + "' class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:70px; text-align:center;background-Color: transparent;' " + (IGSMApplicable < 1 ? "readonly disabled" : "") + " /> ";
        sHTML_Out += "</td><td>";
        sHTML_Out += "<td align='left' class='questext2 SmallCaps BorderBottom'>";
        sHTML_Out += "<input type='checkbox' id='chk_GSMChk_" + RowID + "_" + Mainstr_O + "' name='chk_GSMChk_" + RowID + "_" + Mainstr_O + "' value='1' " + (IGSMApplicable < 1 ? "" : "checked") + "  onchange=javascript:Mat_GSMApplicable(" + RowID + "," + Mainstr_O + ") />";
        sHTML_Out += "</td>";
        sHTML_Out += "</tr>";
        if (MRPRef_IsEnabled < 1) {
            sHTML_Out += "<tr height='20px'>";
            sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Max Remaining Qty:<td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
            sHTML_Out += "<input type='text' name='txtRemainingQty_O_" + RowID + "_" + Mainstr_O + "' id='txtRemainingQty_O_" + RowID + "_" + Mainstr_O + "' "
                + " maxlength=10 value='" + MRP_REMQTY + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:50px; text-align:center;background-Color: transparent;' /> ";
            sHTML_Out += "</td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
            sHTML_Out += "" + MaterialUnitName_O + "";
            sHTML_Out += "</td>";
            sHTML_Out += "</tr>";
        }
        else {
            
            sHTML_Out += "<tr height='20px'>";
            sHTML_Out += "<td align='left'  valign='Top' class='BorderBottom questext2 SmallCaps'>Total Qty:<td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
            sHTML_Out += "" + MRPT_QTY + "";
            sHTML_Out += "</td>";
            sHTML_Out += "<td align='center'  valign='Top' class='questext2 BorderBottom' colspan='1'>";
            sHTML_Out += "" + MaterialUnitName_O + "";
            sHTML_Out += "</td>";
            sHTML_Out += "</tr>";
        }
        sHTML_Out += "<tr  height='22px'>";
        sHTML_Out += "<td align='left' class='questext2 SmallCaps'>";
        if (MRPRef_IsEnabled > 0) {
            sHTML_Out += "Received Qty:";
        }
        sHTML_Out += "<td>";
        sHTML_Out += "<td align='center' >";
        if (MRPRef_IsEnabled > 0) {
            sHTML_Out += "<a class='questext2 Bold SmallCaps' title='Challan Detail' onclick=javascript:jsCallMasterForm('STOCKNAV','302021000','','" + VPO_PROWID + "',1,'" + sTrxType + "'," + iRefOpen + ")  style='cursor: pointer'>" + sMRPRecQty_O + "</a>";
        }
        sHTML_Out += "</td><td></td>";
        sHTML_Out += "</tr>";
        sHTML_Out += "</table>";
      
        sHTML_Out += "</td>"
        sHTML_Out += "</tr>"

       
    
    }
  
    return sHTML_Out;
 }

 // ============= Output Material Detail Insert & Update============================================By Deepak


 //JWO Calculation Start
 function JWO_ValueCalculate(iRow) {
     var TValue = 0, Qty_O = 0, T_Cal = 0, F = 0, MaxQty_O=0;
     //OutputItem_tbl_1
     var Consumption = getNumeric(GetValueByID('txtMRP_Consumption_' + iRow));
    
     var Rate = getNumeric(GetValueByID('txtMRP_Rate_' + iRow));
     var JWO_O_TBL = GetObjectByID('OutputItem_tbl_' + iRow);
     var JWO_O_TBL_TR_Index =JWO_O_TBL.rows.length;
     for (var O = 0; O < JWO_O_TBL_TR_Index; O++) {
          MaxQty_O = getNumeric(GetValueByID('txtRemainingQty_O_' + iRow + '_' + O));
          Qty_O = getNumeric(GetValueByID('txtItemQty_O_' + iRow + '_' + O));
          if (Qty_O > MaxQty_O) {
             Qty_O = MaxQty_O;
             F = 1;
         }
        
         SetValueByID('txtItemQty_O_' + iRow + '_' + O, '', roundfloat(Qty_O, 4));
         T_Cal = getNumeric(Rate) * getNumeric(Qty_O);
         TValue += T_Cal;
     }
     TValue = roundfloat(getNumeric(TValue), 2);
     SetValueByID('txtMRP_Value_' + iRow, '', TValue);
     CalculateGoodsValue_31();
     if (F > 0) { alert('Please enter output qty less than maximum remaining qty'); }
 }
 //JWO Calculation Start


 //Stock Availability Start//
 function CheckStockAval_Help(iRow_Main, iRow_Sub, Mat_ID, Mat_Type) {
     var Mat_ColorID, Mat_Size, TBL_W, TBL_W_TR_Index, CompanyID, StoreID, sReturnData, sValHeading = "",sMainArray,sSubArray,ColorID='',SizeID='';
     sValHeading = "S.No|Store|In Hand Stock";
     CompanyID = GetValueByID('cboCompany', 'vcbo');
     StoreID = GetValueByID('hdhdDelvPlaceID', '');
     //Mat_Type--0 Means Material,1 Means Item
     TBL_W = GetObjectByID('TBL_WORK');
     if (TBL_W == null) { return; }
     ColorID = GetValueByID('hdMatColorID_' + iRow_Main + '_' + iRow_Sub, '');
     SizeID = GetValueByID('hdMatSizeID_' + iRow_Main + '_' + iRow_Sub, '');

     TBL_W_TR_Index = TBL_W.rows.length;
   
     for (var x = TBL_W_TR_Index-1; x > 0; x--) {
         TBL_W.deleteRow(x);
     }

     Add_CheckStockAvalHeader(TBL_W, sValHeading, 0);
     if (Mat_Type > 0) {
         sReturnData = VPOEntry.GetStockDetail(1, CompanyID, Mat_ID, ColorID, SizeID, StoreID).value;
     }
     else {
         sReturnData = VPOEntry.GetStockDetail(0, CompanyID, Mat_ID, ColorID, '', StoreID).value;
     }

     
     if (sReturnData == "") {return; }
     sMainArray = sReturnData.split("|");
    
     for (var L = 0; L < sMainArray.length; L++) {
         sSubArray = sMainArray[L].split("~");
         if (sSubArray.length < 3) { continue; }
         Add_CheckStockAvalRow(TBL_W,iRow_Main,iRow_Sub, 3, sSubArray[0], sSubArray[1], sSubArray[2]);
     }

     jsC1Window_ShowWithOutUrl("C1Window2", "", "Available Stock", 1, false, false, 550, 300);
 }
 function Add_CheckStockAvalRow(TBL_H,MainRow,SubRow, Col_H,StoreID,StoreDS,StockQty) {
     var Tr_index_H, objCell_H, objRow_H, sHTML_H,iFlag=0;
     Tr_index_H = TBL_H.rows.length;
     objRow_H = TBL_H.insertRow(Tr_index_H);
     objRow_H.setAttribute("H_ID", Tr_index_H); 	//-- assign listindex --//
     objRow_H.style.backgroundColor = TABLE_UNSELECTED_COLOR;
     objRow_H.style.color = TABLE_UNSELECTED_FORECOLOR;
     objRow_H.setAttribute('height', '22');
     iFlag = (getNumeric(StockQty) > 0 ? 0 : 1);
     for (var H = 0; H < Col_H; H++) {
         objCell_H = objRow_H.insertCell(H);

         switch (H) {
             case 0: // Sr. No.
                 sHTML_H = "<span class='questext2' >" + Tr_index_H + ".&nbsp;</span>";
                 sHTML_H += "<input id='hdStoreID_" + Tr_index_H + "' name='hdStoreID_" + Tr_index_H + "' type='hidden' value='" + StoreID + "' />";
                 sHTML_H += "<input id='hdStoreDS_" + Tr_index_H + "' name='hdStoreDS_" + Tr_index_H + "' type='hidden' value='" + StoreDS + "' />";
                 sHTML_H += "<input id='hdStoreQty_" + Tr_index_H + "' name='hdStoreQty_" + Tr_index_H + "' type='hidden' value='" + StockQty + "' />";
                 break;
             case 1: // Store Name
                 sHTML_H = "<a id='AncStoreDS_" + Tr_index_H + "' name='AncStoreDS_" + Tr_index_H + "' " + (iFlag < 1 ? " class='questions' " : "class='questions' ") + "  href=javascript:StoreHelpSelected(" + MainRow + "," + SubRow + ",'" + StoreID + "'," + StockQty + "," + Tr_index_H + ") >" + StoreDS + "</a>";
                 break;
             case 2: // Qty
                 sHTML_H = "<a id='AncStoreQty_" + Tr_index_H + "' name='AncStoreQty_" + Tr_index_H + "'  " + (iFlag < 1 ? " class='questions' " : " class='questions' ") + "  href=javascript:StoreHelpSelected(" + MainRow + "," + SubRow + ",'" + StoreID + "'," + StockQty + "," + Tr_index_H + ")  >" + StockQty + "</a>";
               
                 break;
             default:
                 sHTML_H = "";
                 break;
         }

         objCell_H.innerHTML = sHTML_H;
         jsTableSetCellFormat(objCell_H, "lighter", "xx-small", ((H == 1) ? "left" : "center"), ((H == 3) ? "middle" : "top"), "");
         jsTableSetCellBorder(objCell_H, 1, 1, 1, 1);
     }

 }
 function StoreHelpSelected(iRow_Main, iRow_Sub, sStoreID, sStoreQty, TR_H_Index) {
     var sStoreDS,STKDIV,Mat_Qty=0;
     STKDIV = GetObjectByID('STKDIV_' + iRow_Main + '_' + iRow_Sub);
     Mat_Qty = GetValueByID('txtItemQty_I_' + iRow_Main + '_' + iRow_Sub);
     sStoreDS = GetValueByID('hdStoreDS_' + TR_H_Index, '');
     SetValueByID('txtIssuePlace_' + iRow_Main + '_' + iRow_Sub, '', sStoreDS);
     SetValueByID('hdIssuePlace_' + iRow_Main + '_' + iRow_Sub, '', sStoreID);
     SetValueByID('hdMat_InHandStock_' + iRow_Main + '_' + iRow_Sub, '', sStoreQty);
     STKDIV.innerHTML = "In Hand Stock:" + sStoreQty + "";
     STKDIV.style.color = (getNumeric(Mat_Qty) <= getNumeric(sStoreQty) ? 'green' : 'red');
     jsC1Window_Hide("C1Window2");
 }
 function Add_CheckStockAvalHeader(TblObj, sVal, Type) {
     var i, iWidth, objRow, objCell, aCells, ColLenght;
     // --- Focus on New Row ----------------
     objRow = TblObj.rows[0];
     if (objRow == undefined) {
         objRow = TblObj.insertRow(0);
     }
     objRow.setAttribute('height', '22');

     jsTableClearRows(objRow);

     aCells = sVal.split("|");
     ColLenght = aCells.length;

     for (i = 0; i < ColLenght; i++) {

         objCell = objRow.insertCell(i);
         objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";
         iWidth = ((i == 4) ? "10%" : "1%"); 
         jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
         jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 1, 1);
     }

     objRow.style.backgroundColor = TABLE_HEADING_COLOR;
     objRow.style.color = TABLE_HEADING_FORECOLOR;
 }

 //Stock Availability End//



 function Mat_GSMApplicable(TRIndex, RowID) {
     var oObj = GetObjectByID('txtGSM_O_' + TRIndex + '_' + RowID);
     if (getInteger(GetValueByID('chk_GSMChk_' + TRIndex + '_' + RowID, 'nchk')) == 1) {
         oObj.disabled = false;
         oObj.readOnly = false;
         //oObj.style.color = "white";
     }
     else {
         oObj.disabled = true;
         oObj.readOnly = true;
         //oObj.style.color = "Gray";
         SetValueByID('txtGSM_O_' + TRIndex + '_' + RowID, '', '');
     }
 }

 function NotMoreThan(Obj,iRow, Mainstring) {

     var Max = getNumeric(GetValueByID('txtRemaining_I_' + iRow + '_' + Mainstring));
     var IssueMax = getNumeric(GetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring));

     if (IssueMax > Max) {
         SetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring, '', Max);
         alert('Please enter issue qty less than maximum issue qty.');
         return;
     }
     else {
         SetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring, '', IssueMax);
         return;
     }
 }

 function NotMoreThan_O(Obj, iRow, Mainstring) {

     var Max = getNumeric(GetValueByID('txtRemaining_I_' + iRow + '_' + Mainstring));
     var IssueMax = getNumeric(GetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring));

     if (IssueMax > Max) {
         SetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring, '', Max);
         alert('Please enter issue qty less than maximum issue qty.');
         return;
     }
     else {
         SetValueByID('txtItemQty_I_' + iRow + '_' + Mainstring, '', IssueMax);
         return;
     }
 }
 function PreviousProcessStock(MainRow, TR_Index) {
     var RMatID = GetValueByID('hdMaterialID_' + MainRow + "_" + TR_Index);
     var STOREID = GetValueByID('hdIssuePlace_' + MainRow + "_" + TR_Index);
     var CompanyID = GetValueByID('hdCompanyID');
     var IsColor = getInteger(GetValueByID('hdMatIsColor_I_' + MainRow + "_" + TR_Index));
     var IsWidth = getInteger(GetValueByID('hdMatIsSize_I_' + MainRow + "_" + TR_Index));
     var WidthDS = GetValueByID('hdMatSizeID_I_' + MainRow + "_" + TR_Index);
     var ColorID = GetValueByID('hdMatColorID_I_' + MainRow + "_" + TR_Index);
     if (IsColor < 1) { ColorID = ""; }
     if (IsWidth < 1) { WidthDS = ""; }
     jsC1Window_Show(jRootPath + '/Inventory/Vendor PO/PreviousStock.aspx?HelpType=VPOPR&OptionID=302044000&RMATID=' + RMatID + '&COLORID=' + ColorID + '&SIZEID=' + WidthDS + '&COMPANYID=' + CompanyID + '&STOREID=' + STOREID + '', 'Previous Process Stock', 1, false, false, 720, 350);
 }