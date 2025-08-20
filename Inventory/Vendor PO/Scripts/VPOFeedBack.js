/*FeedBack Common Function*/
function VPO_select(POItemRowID, PActivityID, MRPCostSheetID, pRowID, OPtionID) {
    window.open('VPOFeedBack.aspx?OptionID=' + OPtionID + '&POItemRowID=' + POItemRowID + '&PActivityID=' + PActivityID + '&MRPCostSheetID=' + MRPCostSheetID + '&imode=1&VPOpRowID=' + pRowID + '', "_self");
}
/*FeedBack Common Function*/



/*Entry Level Function*/

var VPOFeedBack_Table = null;
var VPOFeedBack_Col = 6;
var VPOFeedBack_RowIndex = 0;



var VPOFeedBack_Inp_DataArray =new Array();
var VPOFeedBack_Out_DataArray = new Array();

var sColName = new Array();
var sVal = "S.No||Date|Add On Info|Input|Output";

function VPOFeedBack_Heading() {
    var sColName,i,Tbl_Cell,Tbl_Row,Tbl_CellWidth;
    VPOFeedBack_Table = GetObjectByID("VPOFeedBackDynamic_Tbl");
    if (VPOFeedBack_Table == null) return;

    
   
    Tbl_Row = VPOFeedBack_Table.rows[VPOFeedBack_RowIndex];
    jsTableClearRows(Tbl_Row);

    if (Tbl_Row == undefined) {
       
        Tbl_Row = VPOFeedBack_Table.insertRow(VPOFeedBack_RowIndex);
       
       
    }

    VPOFeedBack_RowIndex += 1;
     
    
    sColName = sVal.split("|");
   
    for (i = 0; i < sColName.length; i++) {

        Tbl_Cell = Tbl_Row.insertCell(i);
        Tbl_Cell.innerHTML = sColName[i];
        Tbl_CellWidth = ((i==4 || i==5)? "30%":"10%");
        jsTableSetCellFormat(Tbl_Cell, "bold", "xx-small", "center", "middle", Tbl_CellWidth);
        jsTableSetCellBorder(Tbl_Cell, 0, 1, 0, 1);

        }

    Tbl_Row.style.backgroundColor = TABLE_HEADING_COLOR;
    Tbl_Row.style.color = TABLE_HEADING_FORECOLOR;
}

function VPOAddFeedBack_OnClick() {
    var sInputMainstr = "", sOutputMainstr="";
    sInputMainstr = VPOFeedBack.VPOInputMaterial(document.Form1.hdVPOpROWID.value, document.Form1.hdMRPRefID.value).value;
    sOutputMainstr = VPOFeedBack.VPOOutputMaterial(document.Form1.hdVPOpROWID.value, document.Form1.hdMRPRefID.value).value;
    VPOFeedBack_AddNewRow("N", "", "", sInputMainstr, sOutputMainstr, 1);
}

function VPOFeedBack_AddNewRow(pRowID,sDate,AddOnInfo,InputList,OutputList,iSelected) {
    VPOFeedBack_Table = GetObjectByID("VPOFeedBackDynamic_Tbl");
    if (VPOFeedBack_Table == null) return;

  
    var sHTML, sColName, i, Tbl_Cell, Tbl_Row, Tbl_CellWidth, sAlign,sInputDtl,sOutputDtl,Delete=0;
    Tbl_Row = VPOFeedBack_Table.rows[VPOFeedBack_RowIndex];
    Delete = getNumeric(GetValueByID("hdDeletePer"));
    if (Tbl_Row == undefined) {
        Tbl_Row = VPOFeedBack_Table.insertRow(VPOFeedBack_RowIndex);
        }

    
    Tbl_Row.setAttribute("id", "trVPOFeedBack_" + (VPOFeedBack_RowIndex) + "");
    Tbl_Row.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    Tbl_Row.style.color = TABLE_UNSELECTED_FORECOLOR;

     for (i = 0; i < VPOFeedBack_Col; i++) {
        Tbl_Cell = Tbl_Row.insertCell(i);

        switch (i) {

            case 0:
                sHTML = "&nbsp;<span class='questext2'>" + VPOFeedBack_RowIndex + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdFeedBackRowID_" + VPOFeedBack_RowIndex + "' id='hdFeedBackRowID_" + VPOFeedBack_RowIndex + "'  value='" + pRowID + "'/>";
                break;
            case 1:
                sHTML = "<input type='checkbox' id='chkFeedBack_Chk_" + VPOFeedBack_RowIndex + "' name='chkFeedBack_Chk_" + VPOFeedBack_RowIndex + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "  " + ((Delete < 1) ? "disabled" : "") + " />";
                break;
            case 2:
                sHTML = VPOFeedBack.VPODateHTML(VPOFeedBack_RowIndex, sDate, pRowID).value;
                break;
            case 3:
                sHTML = "<input type='text' name='txtFeedBack_AddOn_" + VPOFeedBack_RowIndex + "' id='txtFeedBack_AddOn_" + VPOFeedBack_RowIndex + "' "
                 + " maxlength='500' value='" + AddOnInfo + "' " + " "
                 + " class='InputBorder questext2' style='text-align:center;width:100px;" + "; background-Color: transparent;' />";
                break;
            case 4:
                sHTML = "<table Id='FeedBack_Input_tbl_" + VPOFeedBack_RowIndex + "' name='FeedBack_Input_tbl_" + VPOFeedBack_RowIndex + "' Width='100%' cellspacing='0' cellpadding='1'  border='0'>"
                sInputDtl = "";
                VPOFeedBack_Inp_DataArray[VPOFeedBack_RowIndex] = "";
                sInputDtl = VPOFeedBackInputData(VPOFeedBack_RowIndex, InputList);
                if (sInputDtl != "") {
                    sHTML += "<tr class='silver' height='20'>"
                    sHTML += "<td class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>S.No</td><td  class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>Item Name</td><td  class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>Issued Qty</td><td  class='BorderBottom BorderTop questext2' align='Center'>Max Qty</td>"
                    sHTML += "</tr>"
                }
                
                sHTML += sInputDtl;
                sHTML += "</table>"
                break;
            case 5:
                sHTML = "<table Id='FeedBack_Output_tbl_" + VPOFeedBack_RowIndex + "' name='FeedBack_Output_tbl_" + VPOFeedBack_RowIndex + "' Width='100%' cellspacing='0' cellpadding='1'  border='0'>"
                sOutputDtl = "";
                VPOFeedBack_Out_DataArray[VPOFeedBack_RowIndex] = "";
                sOutputDtl = VPOFeedBackOutputData(VPOFeedBack_RowIndex, OutputList);
                if (sOutputDtl != "") {
                    sHTML += "<tr class='silver' height='20'>"
                    sHTML += "<td class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>S.No</td><td  class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>Item Name</td><td  class='BorderBottom BorderTop BorderRightSilver questext2' align='Center'>Ordered Qty</td><td  class='BorderBottom BorderTop questext2' align='Center'>Max Qty</td>"
                    sHTML += "</tr>"
                }

                sHTML += sOutputDtl;
                sHTML += "</table>"
                break;
            default:
                break;
        
        }

        Tbl_Cell.innerHTML = sHTML;

        Tbl_Cell.noWrap = "nowrap";


         sAlign = ((i == 0) ? "center" : ((i == 5 || i==4) ? "left" : "center"));
         jsTableSetCellFormat(Tbl_Cell, "lighter", "xx-small", sAlign, ((i == 5 || i==4) ? "Top" : "middle"), Tbl_CellWidth);
         jsTableSetCellBorder(Tbl_Cell, ((i == 0) ? 1 : 0), 1, 0, 1);

     }

     Tbl_Row.setAttribute("onclick", "VPOFeedBack_SetIndex(" + VPOFeedBack_RowIndex + ");");
     VPOFeedBack_RowIndex += 1;
 }




 function VPOFeedBack_SetIndex(iNewIndex) {
    
     jsTableSelectRow(VPOFeedBack_Table, iNewIndex, 1);

 }


 function VPOFeedBackInputData(MaintblTr_No, sInputMainstr) {
     var sHTML_Inp, i_Main, i_Sub,DataSaveInArray="",IssueAnchor="";
     sHTML_Inp = "";
  
     var InpMainArray = new Array();
     var InpSubArray = new Array();


     if (sInputMainstr == "") return "";
   
   
     InpMainArray = sInputMainstr.split("|");
     for (i_Main = 0; i_Main < InpMainArray.length; i_Main++) {

        
         DataSaveInArray += "hdVPOpRowID_Inp_" + MaintblTr_No + "_" + i_Main + "~"
         DataSaveInArray += "txtFeedBackEntryQty_" + MaintblTr_No + "_" + i_Main + ""
         DataSaveInArray += "|";
             InpSubArray = InpMainArray[i_Main].split("~");
             sHTML_Inp += "<tr id='VPI_Inp_tr_" + MaintblTr_No + "_" + i_Main + "'>";
             sHTML_Inp += "<td class='BorderBottom BorderRightSilver'>"
             sHTML_Inp += "&nbsp;<span class='questext2'>" + (i_Main + 1) + ".</span>&nbsp;";
             sHTML_Inp += "</td>"
             sHTML_Inp += "<td style='width:170px' align='left' valign='top' class='BorderBottom BorderRightSilver questext2'>"
             sHTML_Inp += "<a class='questions Bold SmallCaps' style='width:170px;' name='txtMaterialName_" + MaintblTr_No + "_" + i_Main + "' id='txtMaterialName_" + MaintblTr_No + "_" + i_Main + "' "
             if (InpSubArray[7] == 0) {
                 sHTML_Inp += "href=javascript:jsCallMasterForm('MATERIALENT','','','" + InpSubArray[1] + "') >"
                 IssueAnchor = "<a href=javascript:IssueToStock('txtFeedBackEntryQty_" + MaintblTr_No + "_" + i_Main + "','hdMaterialID_" + MaintblTr_No + "_" + i_Main + "','"+InpSubArray[5]+"','302022000') class='AncHomePage XXSmall'>Issue</a>";
             }
             else {
                 sHTML_Inp += "href=javascript:jsCallMasterForm('SET','" + InpSubArray[1] + "') >"
                 IssueAnchor = "<a href=javascript:IssueToStock('txtFeedBackEntryQty_" + MaintblTr_No + "_" + i_Main + "','hdMaterialID_" + MaintblTr_No + "_" + i_Main + "','"+InpSubArray[5]+"','302021000') class='AncHomePage XXSmall'>Issue</a>";
             }
             sHTML_Inp += " " + InpSubArray[2] + "</a>"
             
             sHTML_Inp += "<input type='hidden' name='hdMaterialID_" + MaintblTr_No + "_" + i_Main + "' id='hdMaterialID_" + MaintblTr_No + "_" + i_Main + "' value='" + InpSubArray[1] + "' />";
             sHTML_Inp += "<input type='hidden' name='hdVPOpRowID_Inp_" + MaintblTr_No + "_" + i_Main + "' id='hdVPOpRowID_Inp_" + MaintblTr_No + "_" + i_Main + "' value='" + InpSubArray[0] + "' />";
             sHTML_Inp += "</td>"

             sHTML_Inp += "<td  align='left' valign='top' class='BorderBottom BorderRightSilver questext2' style='width:60px'>"

            
             sHTML_Inp += "<input type='text' onblur='CountIssueQty(this," + MaintblTr_No + " ," + i_Main + ")' onchange='CountIssueQty(this," + MaintblTr_No + " ," + i_Main + ")' name='txtFeedBackEntryQty_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackEntryQty_" + MaintblTr_No + "_" + i_Main + "' value='" + InpSubArray[3] + "' class='InputNoBorder questext2' style='textalign:right;width:45px;background-Color: transparent;' />";
           
             sHTML_Inp += IssueAnchor;
             sHTML_Inp += "</td>"
             sHTML_Inp += "<td  align='left' valign='top' class='BorderBottom questext2'>"
             sHTML_Inp += "<input type='text' onblur='checkMoney(this, 0)' name='txtFeedBackQty_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackQty_" + MaintblTr_No + "_" + i_Main + "' "
                + " maxlength=10 value='" + InpSubArray[4] + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:50px; text-align:right;background-Color: transparent;' /> ";

             sHTML_Inp += "<input type='text' name='txtFeedBackQtyUnit_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackQtyUnit_" + MaintblTr_No + "_" + i_Main + "' "
            + " value='" + InpSubArray[6] + "' " + " "
            + " class='InputNoBorder questext2' readonly style='textalign:left;width:50px;background-Color: transparent;' />";

            

             sHTML_Inp += "</td>"

             sHTML_Inp += "</tr>";
            
       
     }
         VPOFeedBack_Inp_DataArray[MaintblTr_No] = DataSaveInArray;
         return sHTML_Inp;

     }

     function IssueToStock(obj,MaterialID,CUnit,OptionID) {
         var ReceiptQty, sParam = "", sArray = "",VendorID="",VendorName="";

         ReceiptQty = getNumeric(GetValueByID(obj));
         MaterialID = GetValueByID(MaterialID);
      
       
         sArray = document.Form1.hdVPOpROWID.value + "^" + MaterialID + "^" + ReceiptQty + "^" + CUnit + "^^^";
         if (ReceiptQty > 0) {
             jsCallMasterForm('STOCKTRANX', '', OptionID, '26','', sArray);
             return true;
         }
         else {
             alert('Please Enter Issue QTY first.');
             return false;
         }
         

         return true;
     }


     function VPOFeedBackOutputData(MaintblTr_No, sOutputMainstr) {
         var sHTML_Out, i_Main, i_Sub, DataSaveOutArray = "", ReceiptAnchor="";
         sHTML_Out = "";
        
         var OutMainArray = new Array();
         var OutSubArray = new Array();
      
         if (sOutputMainstr == "") return "";
         OutMainArray = sOutputMainstr.split("|");
         
         for (i_Main = 0; i_Main < OutMainArray.length; i_Main++) {

             DataSaveOutArray += "hdpRowIDVPO_Out_" + MaintblTr_No + "_" + i_Main + "~"
             DataSaveOutArray += "txtFeedBackEntryQty_O_" + MaintblTr_No + "_" + i_Main + ""
             DataSaveOutArray += "|";

             OutSubArray = OutMainArray[i_Main].split("~");
             sHTML_Out += "<tr id='VPI_Inp_tr_" + MaintblTr_No + "_" + i_Main + "'>";
             sHTML_Out += "<td class='BorderBottom BorderRightSilver'>"
             sHTML_Out += "&nbsp;<span class='questext2'>" + (i_Main + 1) + ".</span>&nbsp;";
             sHTML_Out += "</td>"
             sHTML_Out += "<td style='width:170px' align='left' valign='top' class='BorderBottom questext2 BorderRightSilver'>"
             sHTML_Out += "<a class='questions Bold SmallCaps' style='width:170px;' name='txtItemName_" + MaintblTr_No + "_" + i_Main + "' id='txtItemName_" + MaintblTr_No + "_" + i_Main + "' "
             sHTML_Out += "href=javascript:jsCallMasterForm('SET','" + OutSubArray[1] + "') >"
             sHTML_Out += " " + OutSubArray[2] + "</a>"
             sHTML_Out += "<input type='hidden' name='hdItemID_" + MaintblTr_No + "_" + i_Main + "' id='hdItemID_" + MaintblTr_No + "_" + i_Main + "' value='" + OutSubArray[1] + "' />";
             sHTML_Out += "<input type='hidden' name='hdpRowIDVPO_Out_" + MaintblTr_No + "_" + i_Main + "' id='hdpRowIDVPO_Out_" + MaintblTr_No + "_" + i_Main + "' value='" + OutSubArray[0] + "' />";
             sHTML_Out += "</br>"
             sHTML_Out += "<input type='text' name='txtItemAddOn_" + MaintblTr_No + "_" + i_Main + "' id='txtItemAddOn_" + MaintblTr_No + "_" + i_Main + "' value='" + OutSubArray[7] + "' class='InputBorder questext2' readonly  style='textalign:left;width:150px;background-Color: transparent;' />";
             sHTML_Out += "</td>"

             sHTML_Out += "<td  align='left' valign='middle' class='BorderBottom questext2 BorderRightSilver'>"

             sHTML_Out += "<input type='text' onblur='CountOrderQty(this," + MaintblTr_No + " ," + i_Main + ")' name='txtFeedBackEntryQty_O_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackEntryQty_O_" + MaintblTr_No + "_" + i_Main + "' value='" + OutSubArray[3] + "' class='InputNoBorder questext2' style='textalign:right;width:50px;background-Color: transparent;' />";
             sHTML_Out += "<a href=javascript:ReceiptToStock('txtFeedBackEntryQty_O_" + MaintblTr_No + "_" + i_Main + "','hdItemID_" + MaintblTr_No + "_" + i_Main + "','"+ OutSubArray[5]+"') class='AncHomePage XXSmall'>Receipt</a>";
             sHTML_Out += "</td>"
             sHTML_Out += "<td  align='left' valign='middle' class='BorderBottom questext2'>"

             sHTML_Out += "<input type='text' onblur='checkMoney(this, 0)' name='txtFeedBackQty_O_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackQty_O_" + MaintblTr_No + "_" + i_Main + "' "
                + " maxlength='10' value='" + OutSubArray[4] + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:50px; text-align:right;background-Color: transparent;' /> ";

             sHTML_Out += "<input type='text' name='txtFeedBackQtyUnit_O_" + MaintblTr_No + "_" + i_Main + "' id='txtFeedBackQtyUnit_O_" + MaintblTr_No + "_" + i_Main + "' "
            + " value='" + OutSubArray[6] + "' " + " "
            + " class='InputNoBorder questext2' readonly style='textalign:left;width:50px;background-Color: transparent;' />";

             
             sHTML_Out += "</td>"

             sHTML_Out += "</tr>";


         }
         VPOFeedBack_Out_DataArray[MaintblTr_No] = DataSaveOutArray;
         return sHTML_Out;
     }

     function ReceiptToStock(obj, MaterialID,Unit) {
         var ReceiptQty=0, sArray="";

         ReceiptQty = getNumeric(GetValueByID(obj));
        
         sArray = document.Form1.hdVPOpROWID.value + "^" + MaterialID + "^" + ReceiptQty + "^" + Unit + "^^^";
         if (ReceiptQty > 0) {
             jsCallMasterForm('STOCKTRANX', '', '302021000', '31','', sArray);
             return true;
         }
         else {
             alert('Please Enter Receive QTY first.');
             return false;
         }
        
       
         return true;
     }

     function CountIssueQtyLess(MaintblTr_No, i_Main,MainQty) {
         var I_Count, Qty, AlreadyEnterQty, CurrentEnter, RemainQty;
         VPOFeedBack_Table = GetObjectByID("VPOFeedBackDynamic_Tbl");
         if (VPOFeedBack_Table == null) return;
         AlreadyEnterQty = 0;
         RemainQty = 0;
      
         EnterQty = 0;
         for (I_Count = 1; I_Count < VPOFeedBack_RowIndex; I_Count++) {
             if (VPOFeedBack_Table.rows[I_Count] == null) continue;
              AlreadyEnterQty += getNumeric(GetValueByID('txtFeedBackEntryQty_' + I_Count + '_' + i_Main));
             }

          RemainQty = MainQty - AlreadyEnterQty;
          if (RemainQty<=0) {
              return false;
          }
          return true;
      }

     function CountIssueQty(Obj, MaintblTr_No, i_Main) {
         var I_Count, Qty, AlreadyEnterQty, MainQty,CurrentEnter,RemainQty;
         checkMoney(Obj, 0);
         VPOFeedBack_Table = GetObjectByID("VPOFeedBackDynamic_Tbl");
         if (VPOFeedBack_Table == null) return;
         AlreadyEnterQty = 0;
         RemainQty = 0;
         MainQty = 0;
         EnterQty = 0;
         CurrentEnter = getNumeric(GetValueByID('txtFeedBackEntryQty_' + MaintblTr_No + '_' + i_Main));
         MainQty = getNumeric(GetValueByID('txtFeedBackQty_' + MaintblTr_No + '_' + i_Main));
         for (I_Count = 1; I_Count <= VPOFeedBack_RowIndex; I_Count++) {
             if (VPOFeedBack_Table.rows[I_Count] == null) continue;
             if (I_Count != MaintblTr_No) {
                 AlreadyEnterQty += getNumeric(GetValueByID('txtFeedBackEntryQty_' + I_Count + '_' + i_Main));
             }

         }

         RemainQty = MainQty - AlreadyEnterQty;
         if (CurrentEnter > RemainQty) {
             SetValueByID('txtFeedBackEntryQty_' + MaintblTr_No + '_' + i_Main, '', RemainQty);
             alert("Please Enter less then or Equal Remaining Issue Qty!");

         }

     }



     function CountOrderQty(Obj, MaintblTr_No, i_Main) {
         var I_Count, Qty, AlreadyEnterQty, MainQty, CurrentEnter, RemainQty;
         checkMoney(Obj, 0);
         VPOFeedBack_Table = GetObjectByID("VPOFeedBackDynamic_Tbl");
         if (VPOFeedBack_Table == null) return;
         AlreadyEnterQty = 0;
         RemainQty = 0;
         MainQty = 0;
         EnterQty = 0;
         CurrentEnter = getNumeric(GetValueByID('txtFeedBackEntryQty_O_' + MaintblTr_No + '_' + i_Main));
         MainQty = getNumeric(GetValueByID('txtFeedBackQty_O_' + MaintblTr_No + '_' + i_Main));

         for (I_Count = 1; I_Count <= VPOFeedBack_RowIndex; I_Count++) {
             if (VPOFeedBack_Table.rows[I_Count] == null) continue;
             if (I_Count != MaintblTr_No) {
                 AlreadyEnterQty += getNumeric(GetValueByID('txtFeedBackEntryQty_O_' + I_Count + '_' + i_Main));
             }

         }
       
         RemainQty = MainQty - AlreadyEnterQty;
         if (CurrentEnter > RemainQty) {
             SetValueByID('txtFeedBackEntryQty_O_' + MaintblTr_No + '_' + i_Main, '', RemainQty);
             alert("Please Enter less then or Equal Remaining Ordered Qty!");

         }

     }


     function VPOFeedBack_Save() {
         var i, str = '', strFldSep = "~";
         for (i = 1; i <= (VPOFeedBack_RowIndex-1); i++) {
             str += (IsBlank(str) ? "" : "|")
		    + GetValueByID('hdFeedBackRowID_' + i) //MRP CostSheet ID =0
            + strFldSep + GetValueByID('txtFeedBackDate_' + i) //FeedBack Date ID =1
            + strFldSep + GetValueByID('txtFeedBack_AddOn_' + i) //Add On Info=2
            + strFldSep + GetInputData(i) //FeetBack Input =3
            + strFldSep + GetOutputData(i) //FeetBack Output =4
		    + strFldSep + GetValueByID('chkFeedBack_Chk_' + i, 'nchk'); //=5

             if (GetValueByID('txtFeedBackDate_' + i) == "" && GetValueByID('chkFeedBack_Chk_' + i, 'nchk')) {
                 str = "";
                 alert('Please Enter FeedBack Date!');
                 return false;
                 
             }
            

         }
        
         SetValueByID('hdInsertUpdateFeedBack', '', str);
         return true;

     }

     function GetInputData(RIndex) {
         var sInp = "", sArray = "",I_Loop;
         var Array_M = new Array();
         var Array_S = new Array();

         sArray = VPOFeedBack_Inp_DataArray[RIndex];
        
         if (sArray == "") return "";
          Array_M = sArray.split("|");

         
          for (I_Loop = 0; I_Loop < Array_M.length; I_Loop++) {
              var sID = "", sQty = "";
              if (Array_M[I_Loop] != "") {
                  
                  Array_S = Array_M[I_Loop].split("~");
                  sID = Array_S[0];
                  sQty = Array_S[1];

                  sInp += GetValueByID(sID);
                  sInp += "^"
                  sInp += GetValueByID(sQty);

                  sInp += "$";
              }
            
             
             
           

          }
        
         return sInp;
     }

     function GetOutputData(RIndex) {
         var sOut = "", sArray = "";
         var Array_M = new Array();
         var Array_S = new Array();

         sArray = VPOFeedBack_Out_DataArray[RIndex];
        

         if (sArray == "") return "";
         Array_M = sArray.split("|");
         
         for (I_Loop = 0; I_Loop < Array_M.length; I_Loop++) { 
          var sID = "", sQty = "";
          if (Array_M[I_Loop] != "") {

              Array_S = Array_M[I_Loop].split("~");
              sID = Array_S[0];
              sQty = Array_S[1];

              sOut += GetValueByID(sID);
              sOut += "^"
              sOut += GetValueByID(sQty);

              sOut += "$";
          
          }
         
         }
         return sOut;
     }