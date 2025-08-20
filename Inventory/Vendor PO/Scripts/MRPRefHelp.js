//var Struct = {MaterialID,ColorID,Width,Qty,CUnit,PUnit,CSID};
var array = []; // empty array
var TrTbl_RowIndex = 0;
function OnAllCheckBoxSelect(chkSub, type, Obj, HdCount) {
    var iLength = 0;
    var i, oObj, sVal;
    iLength = getInteger(GetValueByID(HdCount));
    SetArrayNValueByID(chkSub, 'chk', Obj, HdCount, true);

    for (i = 0; i < iLength; i++) {
        sVal = chkSub; 
        sVal += "_" + i;
        oObj = GetObjectByID(sVal);
        if (oObj.value != "") {

            if (oObj.checked) {

                DT_ArrayCollection_AddUpdate(oObj);
            }
            else {
              
                DT_ArrayCollection_Delete(oObj);
               
            }
          
        }

    }

     ViewList_BindArray();
}



function OnSingleCheckBoxSelect(obj) {
          
      if (obj.checked) {
         
          DT_ArrayCollection_AddUpdate(obj);
      }
      else {

          DT_ArrayCollection_Delete(obj);

      }

      ViewList_BindArray();
}

function DT_ArrayCollection_AddUpdate(ArrayList) {
    var sArray = new Array();
    var sValue = "", i, Flag = -1, OldQTY = 0, OldChk = "", OldCSID = "", iMatType=0;
    sArray = (ArrayList.value).split("|");
    for (i = 0; i < array.length; i++) {
        iMatType = getInteger(sArray[0]);
        if (iMatType > 0) {

            if (array[i]['MRP_CSID'].trim() == sArray[1] && array[i]['MRP_RWRowID'].trim() == sArray[2]) {
                Flag = i;
                break;
            }
        
         }
        else {

            if (array[i]['MRP_CSID'].trim() == sArray[1]) {
                Flag = i;
                break;
            }
        
        }
        if (array[i]['MaterialID'] == sArray[0] && array[i]['ColorID'] == sArray[6]) {
            
            Flag = i;
            break; 
        }
    }


    if (Flag == -1) {

        array.push({ Mat_Type: sArray[0], MRP_CSID: sArray[1], MRP_RWRowID: sArray[2], MaterialID: sArray[3], MaterialName: sArray[4], MaterialNo: sArray[5], Mat_IsColor: sArray[6], Mat_IsSize: sArray[7], Mat_IsDate: sArray[8], ColorID: sArray[9], ColorName: sArray[10], Width: sArray[11], Qty: sArray[12], CUnitID: sArray[13], CUnitName: sArray[14], PUnitID: sArray[15], Mat_Rate: sArray[16], MRPID: sArray[17], PODtlID: sArray[18] });
        
    }
   
    return true;
}


//Delete Material Method-----------------------------------By Deepak
function DT_ArrayCollection_Delete(ArrayList) {
    var sArray = new Array();
    var sDelArr = new Array();
    var sMaterialID = "", sColorID = "", i, QTY = 0, NewQTY = 0, OldCSID = "", c = 0,iMatType = 0, MRP_RWRowID = "", MRP_CSID="";
    sArray = (ArrayList.value).split("|");

    iMatType = getInteger(sArray[0]);
    MRP_CSID = sArray[1];
    MRP_RWRowID = sArray[2];
    sMaterialID = sArray[3];
    sColorID = sArray[9];

    for (i = 0; i < array.length; i++) {

        if (iMatType > 0) {

            if (array[i]['MRP_CSID'].trim() == MRP_CSID && array[i]['MRP_RWRowID'].trim() == MRP_RWRowID) {
                array.splice(i, 1);
                break;
            }

        }
        else {

            if (array[i]['MRP_CSID'].trim() == MRP_CSID) {
                array.splice(i, 1);
                break;
            }

        }




    }
    
    return true;
}

//Delete Material Method-----------------------------------By Deepak




function ViewList_BindArray() {
    var View_Tbl,Tr_index=0,i;
    View_Tbl = GetObjectByID("SelectData_Tbl");
    if (View_Tbl == null) return;


    var Tr_index = View_Tbl.rows.length;


    for (i = Tr_index; i > 0; i--) {
       var row = View_Tbl.rows[Tr_index];
       View_Tbl.deleteRow(row);
       Tr_index--;
   }



   // Heading
  var ObjRow_Heading = View_Tbl.rows[0];
  var ObjCell_Heading;

  if (ObjRow_Heading == undefined) {
      ObjRow_Heading = View_Tbl.insertRow(0);
      ObjRow_Heading.setAttribute("height", "22px");
      ObjRow_Heading.setAttribute("class", "GroupHead");
      for (i = 0; i < 4; i++) {
          ObjCell_Heading = ObjRow_Heading.insertCell(i);
          ObjCell_Heading.noWrap = "nowrap";
          switch (i) {
              case 0:
                  ObjCell_Heading.innerHTML = "S.No";
                  ObjCell_Heading.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                  break;
              case 1:
                  ObjCell_Heading.innerHTML = "Material Code";
                  ObjCell_Heading.setAttribute("align", "center");
                  ObjCell_Heading.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                  break;
              case 2:
                  ObjCell_Heading.innerHTML = "Color";
                  ObjCell_Heading.setAttribute("align", "center");
                  ObjCell_Heading.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
                  break;
              case 3:
                  ObjCell_Heading.innerHTML = "Qty";
                  ObjCell_Heading.setAttribute("align", "center");
                  ObjCell_Heading.setAttribute("colspan", 2);
                  ObjCell_Heading.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver BorderRightSilver");
                  break;
          }

      } 
  }
         TrTbl_RowIndex = 1;
   // Heading


         for (i = 0; i < array.length; i++) {

         var newRow = View_Tbl.rows[TrTbl_RowIndex];
         if (newRow == undefined) {
             newRow = View_Tbl.insertRow(TrTbl_RowIndex);
         }
        var cell_0 = newRow.insertCell(0);
        cell_0.noWrap = "nowrap";
        cell_0.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
        cell_0.innerHTML = "&nbsp;<span class='questext2'>" + getNumeric(i + 1) + ".</span>&nbsp;";
        var cell_1 = newRow.insertCell(1);
        cell_1.noWrap = "nowrap";
        cell_1.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
        cell_1.innerHTML = "&nbsp;<span class='questext2'>" + array[i]['MaterialName'] + "</span>&nbsp;";
        
        var cell_2 = newRow.insertCell(2);
        cell_2.noWrap = "nowrap";
        cell_2.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
        cell_2.innerHTML = "&nbsp;<span class='questext2'>" + array[i]['ColorName'] + "</span>&nbsp;";

        var cell_3 = newRow.insertCell(3);
        cell_3.noWrap = "nowrap";
        cell_3.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
        cell_3.innerHTML = "&nbsp;<span class='questext2'>" + getNumeric(array[i]['Qty']) + "</span>&nbsp;";

        var cell_4 = newRow.insertCell(4);
        cell_4.noWrap = "nowrap";
        cell_4.setAttribute("class", "Bold BorderBottomSilver BorderLeftSilver");
        cell_4.innerHTML = "&nbsp;<span class='questext2'>" + (array[i]['CUnitName']) + "</span>&nbsp;";

        TrTbl_RowIndex = TrTbl_RowIndex + 1;
        
    }

}

function CloseMat_List() {
    document.getElementById("Mat_List").style.display = "none";
}

function ViewMat_List() {

    //document.getElementById("Mat_List").style.display = "block";
    jsC1Window_ShowWithOutUrl("C1Window2", "", "Material List", 0, false, false, 400, 200);
  
}
//Click To Add Material in VPO----------------------------------Deepak 20 Nov

function OnMultipleSelect_VPOMRP_01() {
    var ReturnStr = "";
    if (array.length <= 0) {
        alert("Please Select at least on Material!");
        return false;
    }


    for (i = 0; i < array.length; i++) {


        
        

        if (array[i]['MaterialID'].trim() != "") {

            ReturnStr += (ReturnStr != "" ? "[!!]" : "");

            ReturnStr += array[i]['Mat_Type'].trim() + "|"; //Mat_Type---0
            ReturnStr += array[i]['MRP_CSID'].trim() + "|"; //Mat_Type---1
            ReturnStr += array[i]['MRP_RWRowID'].trim() + "|"; //Mat_Type---2

            ReturnStr += array[i]['MaterialID'].trim() + "|"; //MaterialID---3
            ReturnStr += array[i]['MaterialName'].trim() + "|"; //MaterialName---4
            ReturnStr += array[i]['MaterialNo'].trim() + "|"; //MaterialNo---5
            ReturnStr += array[i]['Mat_IsColor'].trim() + "|"; //IsColor---6
            ReturnStr += array[i]['Mat_IsSize'].trim() + "|"; //IsSize---7
            ReturnStr += array[i]['Mat_IsDate'].trim() + "|"; //IsDate---8

            ReturnStr += array[i]['ColorID'].trim() + "|"; //ColorID---9
            ReturnStr += array[i]['ColorName'].trim() + "|"; //ColorName---10
            
            ReturnStr += array[i]['Width'].trim() + "|"; //Width---11
            ReturnStr += getNumeric(array[i]['Qty']) + "|"; //Qty---12

            ReturnStr += array[i]['CUnitID'].trim() + "|"; //CUnitID---13
            ReturnStr += array[i]['CUnitName'].trim() + "|"; //CUnitName---14
            ReturnStr += array[i]['PUnitID'].trim() + "|"; //PUnit---15
            ReturnStr += getNumeric(array[i]['Mat_Rate']) + "|"; //Qty---16
            ReturnStr += array[i]['MRPID'].trim() + "|"; //MRPID---17
            ReturnStr += array[i]['PODtlID'].trim(); //MRPID---18

           
        }
        else {
            alert("Material Detail not Exists in List!");
            return false;
            break;
        }
    }
   
    SelectMe(ReturnStr, "MRP_01");
    return true;

}



function OnSelectSingle_VPOMRP_01(MaterialObj) {

    var sMatArray = new Array();
    var ReturnArray = "";
    sMatArray = MaterialObj.split("|");
   
    if (sMatArray.length > 0) {
        if (sMatArray[3] != "") {

            ReturnArray = sMatArray[0] + "|"; //Mat_Type---0
            ReturnArray += sMatArray[1] + "|"; //CSID---1
            ReturnArray += sMatArray[2] + "|"; //RW_RowID---2

            ReturnArray += sMatArray[3] + "|"; //MaterialID---3
            ReturnArray += sMatArray[4] + "|"; //MaterialName---4
            ReturnArray += sMatArray[5] + "|"; //MaterialNo---5
            ReturnArray += sMatArray[6] + "|"; //IsColor---6
            ReturnArray += sMatArray[7] + "|"; //IsSize---7
            ReturnArray += sMatArray[8] + "|"; //IsDate---8

            ReturnArray += sMatArray[9] + "|"; //ColorID---9
            ReturnArray += sMatArray[10] + "|"; //ColorName---10

            ReturnArray += sMatArray[11] + "|"; //Width---11
            ReturnArray += getNumeric(sMatArray[12]) + "|"; //Qty---12

            ReturnArray += sMatArray[13] + "|"; //CUnitID---13
            ReturnArray += sMatArray[14] + "|"; //CUnitName---14
            ReturnArray += sMatArray[15] + "|"; //PUnit---15
            ReturnArray += sMatArray[16] + "|"; //Rate---16
            ReturnArray += sMatArray[17] + "|"; //MRPID---17
            ReturnArray += sMatArray[18]; //MRPID---18

            SelectMe(ReturnArray, "MRP_01");
        }
        else {
            alert("Material Name Not Exists!");
        }


    }

}


//Click To Add Material in VPO----------------------------------Deepak 20 Nov


//Click To Add Material in VPO_11----------------------------------Deepak 22 Nov
function OnSelect_VPOMRP_11(MRP_CSID) {
    //var  sUrl = "", sParam = "";
    //sUrl = "/Inventory/Vendor PO/VPOItemEntry.aspx";
    SelectMe(MRP_CSID, "MRP_11")
    //parent.location = 'VPOItemEntry.aspx?OptionID=' + OptionID + '&mode=1&VPOID=11&VPOCapID=34&VPORowID=' + VPORowID + '&pRowDtlID=&CSID=' + MRP_CSID + '&PLoad=1';
    //return;
   // sParam = "OptionID=" + OptionID + "&mode=1&VPOID=11&VPOCapID=34&VPORowID=" + VPORowID + "&pRowDtlID=&CSID=" + MRP_CSID + "&PLoad=1";
    //OpenFormParamEx(jRootPath + sUrl, sParam, '', '', 2);
}
function MultipleOnSelect_VPOMRP_11(obj,MRP_CSID) {
    var sArray,str='';
    var HD_TD = GetValueByID('hdVPO_11');

    if (obj.checked) {
       

        if (HD_TD == '' || HD_TD == "") { HD_TD = MRP_CSID; }
        else {
            HD_TD = HD_TD + '|' + MRP_CSID;
        }
     
        SetValueByID('hdVPO_11', '', HD_TD);
       // alert(HD_TD);
     }
    else {
        
        if (HD_TD != '' || HD_TD != "") {
            sArray = HD_TD.split('|');
            
            for (var h = 0; h < sArray.length; h++) {
                if (sArray[h] != MRP_CSID) {
                    str += (str == '' || str == "" ? '' : '|');
                    str = str + sArray[h];
                }
            }

        }
      //  alert(str);
        SetValueByID('hdVPO_11', '', str);
    }
   
   
    
   
}
function OnMultipleSelect_VPOMRP_11() {
    var HD_TD = GetValueByID('hdVPO_11');
    if (HD_TD == '' || HD_TD == "" || HD_TD == undefined) { alert('Please select any MRP ref first!'); return; }

    SelectMe(HD_TD, "MRP_11")

}
function MultipleOnSelect_VPOMRP_01_1() {
    var sValue = "";
    var TBL_OBJ = GetObjectByID('TBL_01_1');
    var Tbl_Index = TBL_OBJ.rows.length;
    for (var i = 1; i < Tbl_Index; i++) {
        if (getInteger(GetValueByID('chkMain_' + i, 'nchk')) > 0) {
            sValue += (IsBlank(sValue) ? "" : "~")
            sValue += GetValueByID('chkMain_' + i, '')
           
        }
    }

    if (IsBlank(sValue)) {
        alert('Select any Record!');
     }
    else {
        SelectMe(sValue, "MRP_01_1");
     }



}
function CHKALL() {
    var TBL_OBJ = GetObjectByID('TBL_01_1');
    var Tbl_Index = TBL_OBJ.rows.length;

    for (var i = 1; i < Tbl_Index; i++) {

        var CHK = GetObjectByID('chkMain_' + i);

        if (getInteger(GetValueByID('chkMain', 'nchk')) > 0) {
            CHK.checked = true;
        }
        else {
            CHK.checked = false;
        }
    }
}
//Click To Add Material in VPO_11----------------------------------Deepak 22 Nov