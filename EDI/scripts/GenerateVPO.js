var GenerateVPO_tbl = null;
var sMaterialTypeString = "";
var array = [];
var GenerateVPO_RowIndex = 0;
var MaterialList_tbl = null;
function GenerateVPO(sMaterialType) {
    var Popup=document.getElementById("Div_VPO");
    GenerateVPO_tbl = GetObjectByID('Generate_VPO');
    MaterialList_tbl = GetObjectByID('Material_Table');
    //Tbl_Mat_
    // Popup.style.display = "block";
    sMaterialTypeString = sMaterialType;
    Delete_TblRow();
    Put_Heading();

    if (Show_VPOList1()) {
        jsC1Window_ShowWithOutUrl("c1WinControl", "", "Generate Supplier PO", 1, false, false, 650, 350);
     }
 
}

function CloseVPO() {
    document.getElementById("Div_VPO").style.display = "none";
}

function Put_Heading() {
    var ObjCell, iWidth, ObjRow1;

   
    ObjRow1 = GenerateVPO_tbl.rows[0];

    

    if (ObjRow1 == undefined) {
        ObjRow1 = GenerateVPO_tbl.insertRow(0);
        ObjRow1.setAttribute("height", "22px");
        ObjRow1.setAttribute("class", "GroupHead");
        for (i = 0; i < 8; i++) {
            ObjCell = ObjRow1.insertCell(i);
            ObjCell.noWrap = "nowrap";
            switch (i) {
               case 0:
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                    break;
                case 1:
                    ObjCell.innerHTML = "S.No";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                    break;
                case 2:
                    ObjCell.innerHTML = "Material Code";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                    break;
                case 3:
                    ObjCell.innerHTML = "Material Type";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                    break;
                case 4:
                    ObjCell.innerHTML = "Rate";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                    break;
                case 5:
                   
                    ObjCell.innerHTML = "Ordered Generated";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("colspan", 1);
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver BorderRightSilver");
                    break;
                case 6:
                    ObjCell.innerHTML = "Remaining Qty";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("colspan", 1);
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver BorderRightSilver");
                    break;
                case 7:
                    ObjCell.innerHTML = "Status";
                    ObjCell.setAttribute("align", "center");
                    ObjCell.setAttribute("colspan", 1);
                    ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver BorderRightSilver");
                    break;
            }
          
        }
      
    }
    GenerateVPO_RowIndex = 1;
}

function Show_VPOList1() {
    var UniqueArray = [];
    var MatArr,Mat_TableType,Tbl_str,MatType="";
    MatArr = sMaterialTypeString.split("~");
    if (MatArr.length < 1) {return false; }

    var IsColor=0, IsSize = 0,sWidth,sColorID,IsVPO;

    for (var Mat = 0; Mat < MatArr.length; Mat++) {
        MatType = MatArr[Mat];
        Mat_TableType = GetObjectByID('Tbl_Mat_' + MatType);

      
        //Table Wise Counting Start
        var TLoop = 1, RowIndex = Mat_TableType.rows.length;
        if (RowIndex < 1) { continue; }
        for (TLoop = 1; TLoop < RowIndex; TLoop++) {
            var S_Name = GetValueByID("txtSupplierRef_" + MatType + "_" + TLoop);
            var S_ID = GetValueByID("hdSupplierRef_" + MatType + "_" + TLoop);
            var M_ID = GetValueByID("hdItemTypeID_" + MatType + "_" + TLoop);
            var M_Descr = GetValueByID("hdComponentDescr_" + MatType + "_" + TLoop);
            var M_No = GetValueByID("hdItemNo_" + MatType + "_" + TLoop);
            var M_Unit = GetValueByID("hdUnitID_" + MatType + "_" + TLoop);
            var M_UnitName = GetValueByID("hdUnitDs_" + MatType + "_" + TLoop);
            var RM_ID = GetValueByID("hdRMaterial_" + MatType + "_" + TLoop);
            var RM_No = GetValueByID("txtRMaterial_" + MatType + "_" + TLoop);
            IsVPO = getNumeric(GetValueByID("hdIsVPO_" + MatType + "_" + TLoop));
            IsColor = GetValueByID("hdIsColor_" + MatType + "_" + TLoop);
            IsSize = GetValueByID("hdIsSize_" + MatType + "_" + TLoop);

            sColorID = GetValueByID("hdColorID_" + MatType + "_" + TLoop);
            sWidth = GetValueByID("txtMaterialWidth_" + MatType + "_" + TLoop);

            var CSID = GetValueByID("hdRowID_" + MatType + "_" + TLoop);
            var BuyOrMake = GetValueByID("hdBuy_" + MatType + "_" + TLoop);

            var M_Qty = GetValueByID("txtTotalQty_" + MatType + "_" + TLoop);
            var RM_Qty = GetValueByID("txtRMaterialQty_" + MatType + "_" + TLoop);
            var Rate = GetValueByID("txtRate_" + MatType + "_" + TLoop);

            if (BuyOrMake == 0) {
                InsertRowInMaterialList_New(CSID, M_ID, M_Descr, "Material", M_Qty, Rate, 0, M_ID, "", M_Unit, IsColor, IsSize, sColorID, sWidth, S_ID, S_Name, IsVPO);
               
            }
            else {
                var RMat_Table = GetObjectByID('TBL_RMAT_' + MatType + '_' + TLoop);
                var RMat_Tr_Index = RMat_Table.rows.length;
                for (var R = 1; R < RMat_Tr_Index; R++) {
                    var RMat_ID = GetValueByID("hdRMatID_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_RowID = GetValueByID("hdRMatRowID_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_Name = GetValueByID("hdRMatDescr_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_RQty = GetValueByID("txtRMatReqQty_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_Rate = GetValueByID("txtRMatRate_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_CUnitID = GetValueByID("RM_hdUnit_" + MatType + "_" + TLoop + "_" + R);

                    var RMat_IsColor = GetValueByID("hdRMatIsColor_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_IsSize = GetValueByID("hdRMatIsSize_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_sColorID = GetValueByID("hdRMColorID_" + MatType + "_" + TLoop + "_" + R);
                    var RMat_sWidth = GetValueByID("txtRMWidth_" + MatType + "_" + TLoop + "_" + R);

                    var RMIsVPO = getNumeric(GetValueByID("hdRMIsVPO_" + MatType + "_" + TLoop + "_" + R));

                    InsertRowInMaterialList_New(CSID, M_ID, RMat_Name, "Raw Material(" + M_Descr + ")", RMat_RQty, RMat_Rate, 1, RMat_ID, RMat_RowID, RMat_CUnitID, RMat_IsColor, RMat_IsSize, RMat_sColorID, RMat_sWidth, S_ID, S_Name, RMIsVPO);
                    
                } 
                
            }
           
         }
        //Table Wise Counting End
       
    }

    return true;
}
function GenerateOrder() {
    var Str="";
    var Row_Index = GenerateVPO_tbl.rows.length;
    for (var i = 1; i < Row_Index; i++) {

        if (GetValueByID('chkMain_' + i, 'chk')) {
           
            var Mat_Type = getInteger(GetValueByID('hdMatType_' + i));
            var CSID = GetValueByID('hdCS_' + i);
            var Mat_ID = GetValueByID('hdMatID_' + i);
            var RMat_RowID = GetValueByID('hdRMatRowID_' + i);
            var RMat_ID = GetValueByID('hdRMatID_' + i);
            var SupplierID = GetValueByID('hdSupplierID_' + i);
            var CUnitID = GetValueByID('hdCUnitID_' + i);
            
            var Rate = GetValueByID('hdRate_' + i);
            var Qty = GetValueByID('hdQty_' + i);
            if (Str != "") { Str += "|"; }
            Str += Mat_Type; //0
            Str += "~" + CSID; //1
          //  Str += "~" + Mat_ID; //2
           // Str += "~" + RMat_ID; //3
            Str += "~" + RMat_RowID; //4
          //  Str += "~" + Rate; //5
          //  Str += "~" + Qty; //6
           // Str += "~" + CUnitID; //7
            //Str += "~" + SupplierID; //8

        }

    }
    if (Str == "") { alert('Please Select at least one material!');return false; }


    window.open(jRootPath + '/Inventory/Vendor PO/VPOEntry.aspx?OptionID=302041000&VPOID=01&VPOMode=1&VPOMainID=32&pRowID=&CSID=' + Str + '');

    jsC1Window_Hide("c1WinControl");

    return true;
}


function Delete_TblRow() {
    if (GenerateVPO_tbl != null) {
        var Tr_index = GenerateVPO_tbl.rows.length;

        for (var del = Tr_index; del > 0; del--) {
           
            var row = GenerateVPO_tbl.rows[Tr_index];
            GenerateVPO_tbl.deleteRow(row);
            Tr_index--;
        }

        GenerateVPO_RowIndex = 0;
        array.length = 0;
    }

}

function InsertRowInMaterialList_New(CSID, Mat_ID, MatName, MatType, MatQty, MatRate, Mat_Type, RM_ID, RM_RowID, CUnitID,IsColor,IsSize,sColorID,sWidth, SupplierID, SupplierName,IsVPO) {
    var ObjRow, ObjCell, ObjCell1, ObjRow_M, MNo = 0, Chkstr = "", Anchor = "",sHTML="",IsEnable=0;
    var RemainQty = roundfloat(getNumeric(MatQty) - getNumeric(IsVPO),4);
 
    if (RemainQty == 0 || RemainQty < 0) { IsEnable = 1; }

    var Row_Index = GenerateVPO_tbl.rows.length;
    ObjRow = GenerateVPO_tbl.insertRow(Row_Index);

    for (var j = 0; j < 8; j++) {
        ObjCell = ObjRow.insertCell(j);
      
        switch (j) {
            case 0:
                sHTML = "<span>" + (Row_Index) + ".</span>";
                sHTML += "<input type='hidden' id='hdCS_" + Row_Index + "' name='hdCS_" + Row_Index + "' value='" + CSID + "' />";
                sHTML += "<input type='hidden' id='hdMatID_" + Row_Index + "' name='hdMatID_" + Row_Index + "' value='" + Mat_ID + "' />";
                sHTML += "<input type='hidden' id='hdMatType_" + Row_Index + "' name='hdMatType_" + Row_Index + "' value='" + Mat_Type + "' />";

                sHTML += "<input type='hidden' id='hdRate_" + Row_Index + "' name='hdRate_" + Row_Index + "' value='" + MatRate + "' />";
                sHTML += "<input type='hidden' id='hdQty_" + Row_Index + "' name='hdQty_" + Row_Index + "' value='" + RemainQty + "' />";
                sHTML += "<input type='hidden' id='hdCUnitID_" + Row_Index + "' name='hdCUnitID_" + Row_Index + "' value='" + CUnitID + "' />";
         

                sHTML += "<input type='hidden' id='hdIsColor_" + Row_Index + "' name='hdIsColor_" + Row_Index + "' value='" + IsColor + "' />";
                sHTML += "<input type='hidden' id='hdIsSize_" + Row_Index + "' name='hdIsSize_" + Row_Index + "' value='" + IsSize + "' />";
                sHTML += "<input type='hidden' id='hdColorID_" + Row_Index + "' name='hdColorID_" + Row_Index + "' value='" + sColorID + "' />";
                sHTML += "<input type='hidden' id='hdsWidth_" + Row_Index + "' name='hdsWidth_" + Row_Index + "' value='" + sWidth + "' />";

                sHTML += "<input type='hidden' id='hdRMatRowID_" + Row_Index + "' name='hdRMatRowID_" + Row_Index + "' value='" + RM_RowID + "' />";
                sHTML += "<input type='hidden' id='hdRMatID_" + Row_Index + "' name='hdRMatID_" + Row_Index + "' value='" + RM_ID + "' />";
                sHTML += "<input type='hidden' id='hdSupplierID_" + Row_Index + "' name='hdSupplierID_" + Row_Index + "' value='" + SupplierID + "' />";
               
                break;
            case 1:
                sHTML = "<input type='checkbox' id='chkMain_" + Row_Index + "' name='chkMain_" + Row_Index + "' value='' " + (IsEnable > 0 ? "disabled" : "") + " />";
                break;
            case 2:
                sHTML = MatName;
                break;
            case 3:
                sHTML = MatType;
                break;
            case 4:
                sHTML = MatRate;
                break;
            case 5:
                sHTML = IsVPO;
                break;
            case 6:
                sHTML = RemainQty;
                break;
            case 7:
                sHTML = "" + (IsEnable>0 ? "<span style='color:#EF5518;'>SPO Generated</span>" : "") + "";
                break;
        }
        ObjCell.innerHTML = sHTML;
        ObjCell.noWrap = "nowrap";
        ObjCell.setAttribute("class", "questext2 BorderBottomSilver BorderLeftSilver");

    }
    
}




function AllchkboxSelected(obj) {
    var ChkValue = "", ChkArray=new Array();

    ChkValue = obj.value;
    ChkArray = ChkValue.split("|");
    if (obj.checked) {
      
        for (var L = 0; L < ChkArray.length; L++) {
            SetValueByID(ChkArray[L], 'chk', true);
        }

    }
    else {

        for (var L = 0; L < ChkArray.length; L++) {
            SetValueByID(ChkArray[L], 'chk', false);
        }


    }
}

function GeneratePO(Row_ID,MainChk, S_ID, S_Name) {
    var sCS = "", schkArray = "",sCSID="",sVPOstr="";
    var chkarray =new Array();
    schkArray = GetValueByID(MainChk);
   
    chkarray = schkArray.split("|");
    if (chkarray.length > 0) {

        for (var M = 0; M < chkarray.length; M++) {
            var chksub = GetObjectByID(chkarray[M]);
            if (chksub.checked) {
               
                if (sCSID != "") { sCSID += "^" + GetValueByID(chkarray[M]); }
                else { sCSID = GetValueByID(chkarray[M]); }
            }

        }

        if (sCSID != "") {

            sVPOstr = GetValueByID(S_ID) + "|" + GetValueByID(S_Name) + "|" + sCSID;
            window.open(jRootPath + '/Inventory/Vendor PO/VPOEntry.aspx?OptionID=302041000&VPOID=01&VPOMode=1&VPOMainID=32&pRowID=&CSID=' + sVPOstr + '');  
            //alert(sVPOstr);
        }
        else {
            alert('Please Select at least one material!');
            return false;
        }

    }
    else {
        alert('Material does not exists!');
        return false;
    }
    //getNumeric

    return true;
}
//Generate_VPO