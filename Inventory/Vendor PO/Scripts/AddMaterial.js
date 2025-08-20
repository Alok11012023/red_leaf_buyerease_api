//Material Help==================================> Based On VPOTypeID---By Deepak

function OpenMaterialHelp(OptionID, txtText, txtID, sItemTypeID, sItemCatgID) {

    var sURL, sParam, sSearchOn;
    //301068000
   
    sParam = "OptionID=" + OptionID + "&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=&ItemCatgID=&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}
function AddNewMaterial_HelpSelected(VPOTypeID) {
    var jMaterialID = "", jMaterialstring, ArrayList;
    var Mat_ID, Mat_Name, Cat_ID, Cat_Name, CUnitID, PurchUnitID, IsColor, IsWidth, IsExDate, Rate = 0,C_UnitName,sMat_TypeID="",sMat_CatID="";
    jMaterialID = GetValueByID('hdMaterialID');
    if (jMaterialID == "" ) return;
    ArrayList = jMaterialID.split('|');
    jMaterialstring = VPOEntry.GetNewMataterial_Detail(ArrayList[0], 0).value;
    if (jMaterialstring == undefined) return;
    if (jMaterialstring != "") {
        arrIDs = jMaterialstring.split('|');
        if (arrIDs.length > 11) {
            Mat_ID = arrIDs[0];
            Cat_ID = arrIDs[1];
            Cat_Name = arrIDs[2];
            CUnitID = arrIDs[3];
            PurchUnitID = arrIDs[4];
            IsColor = arrIDs[5];
            IsWidth = arrIDs[6];
            IsExDate = arrIDs[7];
            Rate = arrIDs[9];
            Mat_Name = arrIDs[10];
            C_UnitName = arrIDs[11];
            sMat_TypeID = arrIDs[12];
            if (tblMaterial_01_Table==null) {return;}

            for (i = Material_01_Heading_Rows; i < Material_01_Records; i++) {
                var sMat_ID = "",ColorID="", ColorApp = 0;
                sMat_ID = GetValueByID('hdMat_ID_' + i);
                ColorApp = GetValueByID('hdMatCol_App_' + i);

                if (sMat_ID.trim() == Mat_ID && IsColor == 0) {
                    return;

                }

            }

            AddMaterial_01_AddNew("N", Mat_ID, "", sMat_TypeID, Cat_ID, Mat_Name, "", IsColor, IsWidth, "", "", "", 0, CUnitID, C_UnitName, PurchUnitID, Rate, 0, 0, "", "", "", 0, "", 0, 0,0, 0, 1);
            SetValueByID('hdMaterialID', '');
        }
        else {
            return;
        }
    }
    else {
        alert('Material Detail not found!');
    }
}
//Material Help==================================> Based On VPOTypeID---By Deepak


var tblMaterial_01_Table = null;
var Material_01_Heading_Rows = 0;
var Material_01_Cols = 0;
var Material_01_Records = 0;
var Material_01_ListIndex = -1;
var Material_01_IsEnableMode = 0;
function Material_01_setVars(iMode, iScreenType,IsEnableMode) {
    var sVal;
    tblMaterial_01_Table = GetObjectByID('VPOTable_Tbl_01');
    // ------- Add Material Heading ---------------------------------------------
    sVal = "S.No.||Particulars|Color|Width|Consumption Qty|Ordered Qty|Price|Total Amount|Received Qty|Delivery Place|Target Date|MRP Ref";
    Material_01_Cols = 13;
    Material_01_PutHeading(sVal);
    Material_01_IsEnableMode = IsEnableMode;
    // ------- Add Material Heading ---------------------------------------------
}

// ============= Set TR Index Number Row ========================================================BY DK
function Material_01_SetIndex(iNewIndex) {
    if (iNewIndex >= Material_01_Records) return;
    if (iNewIndex == Material_01_ListIndex) return;
    Material_01_ListIndex = iNewIndex;
    jsTableSelectRow(tblMaterial_01_Table, iNewIndex, Material_01_Heading_Rows);

}
// ============= Set TR Index Number Row ========================================================BY DK

// ============= Heading Row Add =================================================================BY Deepak
function Material_01_PutHeading(sHeading) {
    if (tblMaterial_01_Table == null) return;

    var i, iWidth, objRow, objCell, aCells;

    jsTableClearRows(objRow);

    objRow = tblMaterial_01_Table.rows[Material_01_Heading_Rows];
    if (objRow == undefined) {
        objRow = tblMaterial_01_Table.insertRow(Material_01_Records);
        Material_01_Records++;
    }
    Material_01_Heading_Rows++;

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);

        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 5 || i == 6) ? "8%" : "Auto");        
        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);        
        jsTableSetCellBorder(objCell, (i==0?1:0), 1, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}
// ============= Heading Row Add =================================================================BY DK



//---------------------------On Material Selected Help Selected------------------------------------------------------By DK
//---------------------------On Material Selected Help Selected------------------------------------------------------By DK



//---------------------------On MRP Help Selected------------------------------------------------------By DK
function OnMRPHelpSelected() {
    var loop = 0, Flag = 0, ReturnValue = "", Msg = "", NewMRPString = "", TotalMRPRate = 0, AjaxMethod = "", CUnitName = "", CUnitID = "", PUnitID = "",OQty = 0, Rate = 0, TAmt = 0,MRPHeaderID = "";
    var iMat_Type = 0, CSID = "", MRP_RWRowID = "", Mat_ID = "", Mat_Name = "", Mat_No = "", IsColor = 0, IsSize = 0, IsDate = 0, Mat_ColorID = "", Mat_ColorDs = "", Mat_Width = "",PoItemDtlID="";
    var RtnMultiple = new Array();
    var ReturnArray = new Array();
    var AjaxArray = new Array();
    
    ReturnValue = GetValueByID('hdMRPRefStr_01');

    RtnMultiple = ReturnValue.split("[!!]");

   

    if (RtnMultiple.length <= 0) {
        return false;
    }

    for (loop = 0; loop < RtnMultiple.length; loop++) {
        ReturnArray = RtnMultiple[loop].split("|");
       
     
        if (ReturnArray.length > 18) {
            iMat_Type = getInteger(ReturnArray[0]);
            CSID = ReturnArray[1];
            MRP_RWRowID = ReturnArray[2];
            MRP_RWRowID = iMat_Type < 1 ? "" : MRP_RWRowID;


            Mat_ID = ReturnArray[3];
            Mat_Name = ReturnArray[4];
            Mat_No = ReturnArray[5];
            IsColor = getInteger(ReturnArray[6]);
            IsSize = getInteger(ReturnArray[7]);
            IsDate = getInteger(ReturnArray[8]);


            Mat_ColorID = ReturnArray[9]; 
            Mat_ColorDs = ReturnArray[10];
            Mat_Width = ReturnArray[11];

            Mat_ColorID = IsColor > 0 ? Mat_ColorID : "";

            OQty = getNumeric(ReturnArray[12]); //QTY TextBox

            CUnitID = ReturnArray[13]; //CUnit ID
            CUnitName = ReturnArray[14]; //CUnitName
            PUnitID = ReturnArray[15]; //P Unit ID

            Rate = getNumeric(ReturnArray[16]); //Mat Rate

            MRPHeaderID = ReturnArray[17]; //MRP Header ID
            PoItemDtlID = ReturnArray[18]; //MRP Header ID
            NewMRPString = iMat_Type + "^" + CSID + "^" + MRP_RWRowID + "^" + OQty + "^" + Rate + "^" + MRPHeaderID + "^" + PoItemDtlID + "^" + OQty;
        
        }
        //Ajax Method Data
      
        for (i = Material_01_Heading_Rows; i < Material_01_Records; i++) {
            var sMat_ID = "", sMat_ColorID = "", sOldMRP = "", sOldQty = 0, oloop = 0,O_IsColor=0,RefAddFlag=0;
            sMat_ID = GetValueByID('hdMat_ID_' + i);
            sMat_ColorID = GetValueByID('hdMatColor_ID_' + i);
            O_IsColor = getInteger(GetValueByID('hdMatCol_App_' + i));
            sMat_ColorID = O_IsColor > 0 ? sMat_ColorID : "";
           
            if (sMat_ID.trim() == Mat_ID.trim() && sMat_ColorID.trim() == Mat_ColorID.trim() && IsColor == O_IsColor) {
                Flag = 1;


                var TBL_MRP = GetObjectByID('MRPRef_' + i);
              
                var MRP_TR = TBL_MRP.rows.length;
               
               //MRP Ref Checked Start
                for (var M = 0; M < MRP_TR; M++) {
                    var O_MatType = getInteger(GetValueByID('hdMRPRefType_' + i + '_' + M));
                    var O_CSID = GetValueByID('hdCostSheetID_' + i + '_' + M);
                    var O_RW_RowID = GetValueByID('hdMRPRMatRowID_' + i + '_' + M);

                    if (iMat_Type > 0) {
                        if (O_MatType > 0 && O_RW_RowID == MRP_RWRowID) {
                            Msg = "Material MRP Ref already exits in the list.";
                            RefAddFlag = 1;
                            break;
                        }
                    }
                    else {
                        if (O_MatType < 1 && CSID == O_CSID) {
                            Msg = "Material MRP Ref already exits in the list.";
                            RefAddFlag = 1;
                            break;
                        }

                    }
                } //MRP Ref Checked End

                if (RefAddFlag < 1) {
                    AddNewMRPRef("01", iMat_Type, i, CSID, MRP_RWRowID, MRPHeaderID, '', OQty, Rate, PoItemDtlID, 1, OQty);
                
                }


            }



        }
        
      
        if (Flag == 0) {
            AddMaterial_01_AddNew("N", Mat_ID, Mat_No,"","", Mat_Name, "", IsColor, IsSize, Mat_ColorID, Mat_ColorDs, Mat_Width, OQty, CUnitID, CUnitName, PUnitID, Rate, TAmt, 0, "", "", "", 0, NewMRPString, 1, OQty,Rate,0, 1);
        }


    }

    if (Msg!="") {
        alert(Msg);
    }
}
//---------------------------On MRP Help Selected------------------------------------------------------By DK



// ============= Add New Row in Add Material Table ====================================================BY DK
function AddMaterial_01_AddNew(spRowID, sMatID, sMatNo,sMatTypeID,sMat_CatID, sMatName, AddOn, sMatColorApp, sMatWidthApp, sMatColorID, sMatColorName, sWidth, sOrderQty, sCUnitID, sCUnit, sPUnit, sPrice, sTotalAmt, sRQty, sDelvDate, sDelvPlaceID, sDelvPlace, sStoreAndPUnit,sMRPRef,IsMRPRef,TotalMRPQTY,TotalMRPRate,FixedMatRate, iSelected) {
    if (tblMaterial_01_Table == null) return;
    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell,DropDownName="",iRefOpen=1;
    
    iRow = Material_01_Records;
    objRow = tblMaterial_01_Table.insertRow(iRow);
    Material_01_Records++;

    objRow.setAttribute("id", "trAddMaterial_01_" + iRow + "");
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    iRefOpen = (sOrderQty > sRQty ? 1 : 2);
    for (i = 0; i < Material_01_Cols; i++) {
        objCell = objRow.insertCell(i);
       
        switch (i) {
            case 0: 	        // Sr. No. And pRowID
                sHTML = "&nbsp;<span class='questext2'>" + (iRow - Material_01_Heading_Rows + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdMatpRowID_" + (iRow) + "' id='hdMatpRowID_" + (iRow) + "' value='" + spRowID + "' />";
                break;
            case 1:             // CheckBob
                sHTML = "<input type='checkbox' id='chkMat_Chk_" + iRow + "' name='chkMat_Chk_" + iRow + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "  onchange='javascript:TotalAmt(" + iRow + ")' " + (Material_01_IsEnableMode > 0 ? "disabled" : "") + " />";
                break;
            case 2:             // Mat Name And Mat ID       
                sHTML = "<a class='questions Bold SmallCaps' style='width:100px;' name='txtMatName_" + iRow + "' id='txtMatName_" + iRow + "'  href=javascript:jsCallMasterForm('MATERIALENT','" + sMatTypeID + "','" + sMat_CatID + "','" + sMatID + "') >"
                sHTML += "" + sMatName + "</a>"
                sHTML += "<input type='hidden' name='hdMat_ID_" + (iRow) + "' id='hdMat_ID_" + (iRow) + "' value='" + sMatID + "' />";
                sHTML += "<input type='hidden' name='hdMatCol_App_" + (iRow) + "' id='hdMatCol_App_" + (iRow) + "' value='" + sMatColorApp + "' />";
                sHTML += "<input type='hidden' name='hdMatWidth_App_" + (iRow) + "' id='hdMatWidth_App_" + (iRow) + "' value='" + sMatWidthApp + "' />";
                sHTML += "<br><input type='text' name='hdMat_AddOn_" + (iRow) + "' id='hdMat_AddOn_" + (iRow) + "' value='" + AddOn + "' MaxLingth='100' class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' " + (Material_01_IsEnableMode > 0 ? "readonly" : "") + " />";
                sHTML += "<input type='hidden' name='hdMRPRef_" + (iRow) + "' id='hdMRPRef_" + (iRow) + "' value='" + sMRPRef + "' />";
                sHTML += "<input type='hidden' name='hdIsMRPRef_" + (iRow) + "' id='hdIsMRPRef_" + (iRow) + "' value='" + IsMRPRef + "' />";
                sHTML += "<input type='hidden' name='hdTotalMRPQTY_" + (iRow) + "' id='hdTotalMRPQTY_" + (iRow) + "' value='" + TotalMRPQTY + "' />";
                sHTML += "<input type='hidden' name='hdTotalMRPRate_" + (iRow) + "' id='hdTotalMRPRate_" + (iRow) + "' value='" + TotalMRPRate + "' />";
                sHTML += "<input type='hidden' name='hdSPOOrderQty_" + (iRow) + "' id='hdSPOOrderQty_" + (iRow) + "' value='" + sOrderQty + "' />";
                sHTML += "<input type='hidden' name='hdSPOPrice_" + (iRow) + "' id='hdSPOPrice_" + (iRow) + "' value='" + sPrice + "' />";
                sHTML += "<input type='hidden' name='hdFixedMatRate_" + (iRow) + "' id='hdFixedMatRate_" + (iRow) + "' value='" + FixedMatRate + "' />";
                sHTML += "<br>";
                sHTML += "<a class='questions Bold' href=javascript:CheckStock_Help('01','" + iRow + "',1) style='color:#EF5518;' >Check Stock</a>";
                break;

            case 3:             // Color Name And ID     
                sHTML = "<input type='text' name='txtMatColor_" + (iRow) + "' id='txtMatColor_" + (iRow) + "' value='" + sMatColorName + "'  readonly class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;'  onfocus=javascript:ColorConfict(" + iRow + ") />";
               
                sHTML += "<input type='hidden' name='hdMatColor_ID_" + (iRow) + "' id='hdMatColor_ID_" + (iRow) + "' value='" + sMatColorID + "' />";
                if (sMatColorApp > 0 && (IsMRPRef < 1) && Material_01_IsEnableMode < 1) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtMatColor_" + (iRow) + "','hdMatColor_ID_" + (iRow) + "') alt='Add Unit Conversion' Title='Select Color'  src='../../sysImages/file.gif' name='ImgColorHelp_" + iRow + "' id='ImgColorHelp_" + iRow + "' />";
                }
                break;

            case 4:             // Width 
                sHTML = "<input type='text' name='hdMatWidth_" + iRow + "' id='hdMatWidth_" + iRow + "' "
                + " maxlength=10 value='" + (sMatWidthApp > 0 ? sWidth: "") + "' "
                + "    " + (sMatWidthApp > 0 ? "class='InputBorder questext2'" : "readonly   class='InputNoBorder questext2' ") + "  style='width:70px; text-align:center;background-Color: transparent;' " + (Material_01_IsEnableMode > 0 ? "readonly" : "") + "  onblur=javascript:Mat_WidthValid('hdMatWidth_" + iRow + "'," + sMatWidthApp + ") />";
                break;
            case 5:             // CUnit And CUintID 
                sHTML = "<input type='text' name='hdCQty_" + iRow + "' id='hdCQty_" + iRow + "' "
                + " maxlength=10 value='" + 0 + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:70px; text-align:center;" + "; background-Color: transparent;' />";
                sHTML += "<img style='cursor: pointer' onclick=javascript:jsCallMasterForm('UNIT_CONVER','301095000','50') alt='Add Unit Conversion' Title='Add Unit Conversion'  src='../../sysImages/question.gif' name='UCImg_" + iRow + "' id='UCImg_" + iRow + "' />";

                sHTML += "<input type='text' name='hdCUnit_" + iRow + "' id='hdCUnit_" + iRow + "' "
                + " maxlength=10 value='" + sCUnit + "' " + " "
                + " class='InputNoBorder questext2' readonly style='width:70px; text-align:center;background-Color: transparent;' />";
                sHTML += "<input type='hidden' name='hdCUnitID_" + (iRow) + "' id='hdCUnitID_" + (iRow) + "' value='" + sCUnitID + "' />";
                break;
            case 6:             // Order Qty 

                var sChangePUnit = "";
                sChangePUnit = "UnitConversion(0,'cboPUnit_" + iRow + "','hdPUnitID_" + iRow + "'," + iRow + ");"

                sHTML = "<input type='text' name='hdMatOQty_" + iRow + "' id='hdMatOQty_" + iRow + "' "
                + " maxlength=10 value='" + sOrderQty + "' " + " "
                + " class='InputBorder questext2' onblur='checkMoney(this, 0)' onchange=" + sChangePUnit + " style='width:60px; text-align:center;background-Color: transparent;' " + (Material_01_IsEnableMode > 0 ? "readonly" : "") + " />&nbsp;";

                sHTML += "<select id='cboPUnit_" + iRow + "' name='cboPUnit_" + iRow + "' "
                sHTML += " onchange=" + sChangePUnit + " "
                sHTML += " class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' " + (Material_01_IsEnableMode > 0 ? "disabled" : "") + " ></select>"
                sHTML += " <input type='hidden' id='hdPUnitID_" + iRow + "' name='hdPUnitID_" + iRow + "'  value='" + (sPUnit) + "'  />";
                break;
            case 7:             //Mat Price 
                sHTML = "<input type='text' name='hdMatPrice_" + iRow + "' id='hdMatPrice_" + iRow + "' "
                + " maxlength=10 value='" + sPrice + "' " + " "
                + " class='InputBorder questext2' onblur='TotalAmt(" + iRow + ")' onchange='TotalAmt(" + iRow + ")'  style='width:70px; text-align:center;" + "; background-Color: transparent;' " + (Material_01_IsEnableMode > 0 ? "readonly" : "") + " />";
                break;
            case 8:             //Mat Total Amt 
               
                sHTML = "<input type='text' name='hdMatTotalAmt_" + iRow + "' id='hdMatTotalAmt_" + iRow + "' "
                + " maxlength=10 value='" + sTotalAmt + "' " + " "
                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:70px; text-align:center; background-Color: transparent;' />";
                break;

            case 9:             //Mat Rec Qty
                //                sHTML = "<input type='text' name='hdsRQty_" + iRow + "' id='hdsRQty_" + iRow + "' "
                //                + " maxlength=10 value='" + sRQty + "' " + " "
                //                + " class='InputNoBorder questext2' readonly onblur='checkMoney(this, 0)' style='width:70px; text-align:center;" + "; background-Color: transparent;' />";
                sHTML = "";
               // if (Material_01_IsEnableMode > 0) {
                    sHTML = "<a title='Challan Detail' class='questext2' onclick=javascript:jsCallMasterForm('STOCKNAV','302022000','" + spRowID + "','',0,'11'," + iRefOpen + ")  style='cursor: pointer'>" + sRQty + "</a>";
               // }

                break;
            case 10:             //Mat DelvPlace
                sHTML = "<input type='text' name='hdDelvPlace_" + iRow + "' id='hdDelvPlace_" + iRow + "' "
                + " maxlength=10 value='" + sDelvPlace + "' " + " "
                + " class='InputNoBorder questext2' readonly  style='width:80px; text-align:center;" + "; background-Color: transparent;' />";
                sHTML += "<input type='hidden' name='hdDelvPlaceID_" + iRow + "' id='hdDelvPlaceID_" + iRow + "' "
                + " maxlength=10 value='" + sDelvPlaceID + "' " + " "
                + " class='InputNoBorder questext2' readonly  />";
                if (Material_01_IsEnableMode < 1) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('793','hdDelvPlace_" + (iRow) + "','hdDelvPlaceID_" + (iRow) + "','','numval2=1') alt='Delivery Place' Title='Select Delivery Place'  src='../../sysImages/file.gif' name='ImgDPlace_" + iRow + "' id='ImgDPlace_" + iRow + "' />";
                }
                break;

            case 11:             //Mat DelvDate
                sHTML = JSGetC1DateTextHTML('txtDelvDate_' + iRow, 'hdDelvDate_' + iRow, sDelvDate, '', Material_01_IsEnableMode < 1);
                break;
            case 12:             //MRP Ref
                sHTML = "<img style='cursor: pointer' onclick=javascript:VPO_MRPRefHelp('" + iRow + "','hdMRPRefName_" + (iRow) + "','hdMRPRefID_" + (iRow) + "','btnMRPRef_" + (iRow) + "') alt='MRP Ref' Title='Add MRP Ref'  src='../../sysImages/help.gif' name='ImgColorHelp_" + iRow + "' id='ImgColorHelp_" + iRow + "' /><br>";
                sHTML += "<input type='hidden' id='hdMRPRefID_" + iRow + "' name='hdMRPRefID_" + iRow + "' value='' />";
                sHTML += "<input type='hidden' id='hdMRPRefName_" + iRow + "' name='hdMRPRefName_" + iRow + "' value='' />";
                sHTML += "<input type='button' id='btnMRPRef_" + iRow + "' name='btnMRPRef_" + iRow + "' style='height:0px;width:0px;visibility:hidden;' onclick='MatMRPRef_HelpSelected(" + iRow + ")' />";
                if (IsMRPRef > 0) {
                    sHTML += "<table border='0' cellspacing='0' cellpadding='0' name='MRPRef_" + iRow + "' id='MRPRef_" + iRow + "' width='100%' >";
                    sHTML += "</table>";
                }
                else {

                    sHTML += "<table border='0' cellspacing='0' cellpadding='0' name='MRPRef_" + iRow + "' id='MRPRef_" + iRow + "' width='100%'>";
                    sHTML += "</table>";
                    sHTML += "<div class='Bold' style='text-align:center;'>Item Price:" + FixedMatRate + "</div>";
                }


                break;
            default:
                continue;
                break;

                
        } // switch End

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";




        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : ((i == 12) ? "right" : "center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }

    BindMRPRef(sMRPRef, iRow);
    FillComboFromArray('cboPUnit_' + iRow, UnitArray, 'hdPUnitID_' + iRow, '--Same As Unit--');

    UnitConversion(0, 'cboPUnit_' + iRow, 'hdPUnitID_' + iRow, iRow);

    objRow.setAttribute("onclick", "Material_01_SetIndex(" + iRow + ");"); 	//-- assign listindex --//    
}

// ============= Add New Row in Add Material Table ====================================================BY DK
function Mat_WidthValid(obj,IsWidth) {
    var ObjByID = GetObjectByID(obj);
    if (IsWidth > 0) {
        var iWidth = getNumeric(GetValueByID(obj));
        SetValueByID(obj, '', iWidth);
    }
    else {
        SetValueByID(obj, '', '');
    }
}

// ============= Save Material Data========================================================================
function VPOMaterialData_Save() {
    var i, str = '', strFldSep = "|";

    for (i = Material_01_Heading_Rows; i < Material_01_Records; i++) {
        str += (IsBlank(str) ? "" : "[!!]")
		    + GetValueByID('hdMatpRowID_' + i) //pRowID----0
            + strFldSep + GetValueByID('hdMat_ID_' + i) //MaterialID----1
            + strFldSep + GetValueByID('hdMat_AddOn_' + i) //AddOn----2
            + strFldSep + GetValueByID('hdMatColor_ID_' + i) //MaterialColor----3
            + strFldSep + GetValueByID('hdMatWidth_' + i) //MaterialWidth----4
		    + strFldSep + GetValueByID('hdCUnitID_' + i) //CUnitID----5
            + strFldSep + GetValueByID('hdPUnitID_' + i) //PUnitID----6
            + strFldSep + GetValueByID('hdMatOQty_' + i) //QTY----7
            + strFldSep + GetValueByID('hdMatPrice_' + i) //Price----8
            + strFldSep + GetValueByID('hdMatTotalAmt_' + i) //TAmt----9
            + strFldSep + GetValueByID('hdDelvPlaceID_' + i) //DPlaceID----10
            + strFldSep + GetValueByID('hdDelvDate_' + i) //DDate----11
            + strFldSep + GetMRPRefstring(i) //MRP Ref----12
		    + strFldSep + GetValueByID('chkMat_Chk_' + i, 'nchk'); //=ChkBox----13
    }

    SetValueByID('hdVPOSave', '', str);
    return true;

}
// ============= Save Material Data========================================================================


//----------------------------------Unit Conversion-------------------------------------------------------
function UnitConversion(Type, cboId, HdID,Row) {
   // alert(GetValueByID(HdID));
    SetComboBoxByID(cboId, HdID, '');
    // alert(GetValueByID(HdID));
    UnitConversion1(Type, Row);
    TotalAmt(Row);
}

function TotalAmt(Row) {
    //SetValueByID('hdMatTotalAmt_' + Row, '', getNumeric(GetValueByID('hdMatOQty_' + Row)) * getNumeric(GetValueByID('hdMatPrice_' + Row)));
    CalculateGoodsValue();
}

function UnitConversion1(Type,Row) {

    var PUnit = "", CUnit = "", CQTY = 0, PQTY = 0, sConstr = "", numval = 0, ConsumQTY = 0, MRPOrderQty=0;
    var UnitArray = new Array();
    PUnit = GetValueByID('hdPUnitID_' + Row);
    CUnit = GetValueByID('hdCUnitID_' + Row);
    var IsMRPRef = getInteger(GetValueByID('hdIsMRPRef_' + Row));
  
    SetValueByID('hdMatOQty_' + Row, '', roundfloat(GetValueByID('hdMatOQty_' + Row), 4));
    SetValueByID('hdCQty_' + Row, '', roundfloat(GetValueByID('hdCQty_' + Row), 4));

    PQTY = getNumeric(roundfloat(GetValueByID('hdMatOQty_' + Row), 4));
    CQTY = getNumeric(roundfloat(GetValueByID('hdCQty_' + Row),4));

    if (IsMRPRef > 0 && Material_01_IsEnableMode<1) {
        MRPOrderQty = getNumeric(GetValueByID('hdTotalMRPQTY_' + Row));
//        if (PQTY < MRPOrderQty) {
//            alert('Ordered Qty could not less then MRP Qty');
//            SetValueByID('hdMatOQty_' + Row, '', roundfloat(MRPOrderQty, 4));
//            PQTY = MRPOrderQty;
//        }
        TotalOrderedQtyTOMRPRefQty(Row);
    }

    if (PUnit == CUnit) {
        if (Type == 0) {
            SetValueByID('hdCQty_' + Row, '', PQTY);
        }
        else {
            SetValueByID('hdMatOQty_' + Row, '', PQTY);
        }
        document.getElementById("UCImg_" + Row).style.visibility = "hidden";
    }
    else {
        sConstr = VPOEntry.GetUnitConversion(PUnit, CUnit).value;
        if (sConstr != "") {


            UnitArray = sConstr.split("|");
            if (UnitArray.length > 1) {
                numval = getNumeric(UnitArray[1]);
                //Main Method
                if (Type == 0) {
                    //In This Part Find Consum Qty
                    if (UnitArray[0] == "F") {
                        ConsumQTY = PQTY * numval;
                    }
                    else {
                        ConsumQTY = PQTY / numval;
                    }
                    //In This Part Find Consum Qty
                    SetValueByID('hdCQty_' + Row, '', roundfloat(ConsumQTY, 4));
                }
                else {
                    //In This Part Find Pur Qty
                    if (UnitArray[0] == "F") {

                        ConsumQTY = CQTY / numval;
                    }
                    else {
                        ConsumQTY = CQTY * numval;
                    }
                    //In This Part Find Pur Qty
                    SetValueByID('hdMatOQty_' + Row, '', roundfloat(ConsumQTY,4));
                }
                //Main Method

            }
            document.getElementById("UCImg_" + Row).style.visibility = "hidden";
          
        }
        else {
            if (Type == 0) {
                SetValueByID('hdCQty_' + Row, '', roundfloat(ConsumQTY,4));
            }
            else {
                SetValueByID('hdMatOQty_' + Row, '', roundfloat(ConsumQTY,4));
            }

            SetValueByID('hdCQty_' + Row, '', '');
           
            document.getElementById("UCImg_" + Row).style.visibility = "visible";
           
        }


    }

   

}


//----------------------------------Unit Conversion-------------------------------------------------------

//---------------------------------MRP Ref Start-----------------------------------------------------------
function BindMRPRef(MRPString, iRow) {
    var HTML = '';
    var SplitStr = MRPString.split("!");
    var lasIndex = SplitStr.length;
    for (var k = 0; k < SplitStr.length; k++) {
        HTML += "<tr>";
        var SubSplit = SplitStr[k].split("^");
        if (SubSplit.length > 3) {
            AddNewMRPRef("01", SubSplit[0], iRow, SubSplit[1], SubSplit[2], SubSplit[5], '', SubSplit[3], SubSplit[4], SubSplit[6], 1, getNumeric(SubSplit[7]));
            
        }

    }

    return HTML;
}


function VPO_MRPRefHelp(RowID, txtFeild, hdFeild, btnFeild) {
    var jSearchOn = '', jMaterial = '', jRawMaterial = '', Process = '', sVendorID="",ColorApp=0;
    jMaterial = GetValueByID('hdMat_ID_' + RowID);
    sMat_ColorID = GetValueByID('hdMatColor_ID_' + RowID);
    ColorApp = getInteger(GetValueByID('hdMatCol_App_' + RowID));
    sVendorID = GetValueByID('hdVendorID');
    if (ColorApp > 0) { jSearchOn = "MaterialID='" + jMaterial + "' And ColorID='" + sMat_ColorID + "'  "; }
    else {jSearchOn = "MaterialID='" + jMaterial + "' ";}

   // jsOpenHelp('1006', txtFeild, hdFeild, btnFeild, jSearchOn);

    var sParamList = "HelpType=MRP_VPO01_1&OptionID=302041000&IdField=" + txtFeild + "&TextField=" + hdFeild + "&ButtonOnSelction=" + btnFeild + "&Search=" + jSearchOn + " ";

    jsCallMasterForm('VPO_MRPHelp1', sParamList);
    
}
function MatMRPRef_HelpSelected(RowID) {
    var TblObj = GetObjectByID('MRPRef_' + RowID);
    var Main_MRPRefID = GetValueByID('hdMRPRefID_' + RowID);
    //var ReturnValue = VPOEntry.GetMRPRefDetails(MRPRefID).value;
    var Tbl_Index = TblObj.rows.length;
    var ArrayID, sMRPCSpRowID = "", sMRPNO = "", sMRPCSAddOn = "", sMRPOrderQty, sMRPRate = 0, iMatType = 0, sMRP_RMatRowID = "", sPOItemDtlID = "";

    var MainArrayList = Main_MRPRefID.split("~");


    for (var u = 0; u < MainArrayList.length; u++) {

        var MRPRefID = MainArrayList[u];
        ArrayID = MRPRefID.split("|");
        if (ArrayID.length > 4) {

            iMatType = ArrayID[0];
            sMRPCSpRowID = ArrayID[1];
            sMRP_RMatRowID = ArrayID[2];
            sMRPOrderQty = getNumeric(ArrayID[7]);
            sMRPRate = getNumeric(ArrayID[4]);
            sMRPNO = ArrayID[5];
            sPOItemDtlID = ArrayID[6];
            sMRPCSAddOn = "";
        }


        //--- Check If Duplicate --------------
        for (var i = 0; i < Tbl_Index; i++) {

            if (GetValueByID('hdCostSheetID_' + RowID + '_' + i) == sMRPCSpRowID) {
                alert('MRP Ref already add!');
                return;
            }

        }
        // --- Check If Duplicate --------------
        AddNewMRPRef("01", iMatType, RowID, sMRPCSpRowID, sMRP_RMatRowID, sMRPNO, sMRPCSAddOn, sMRPOrderQty, sMRPRate, sPOItemDtlID, 1, sMRPOrderQty);
        CalculateOrderQty_WithMRP(RowID, sMRPOrderQty, 0, "chk");
    }

}
function AddNewMRPRef(VPOTypeID, IsMatType, RowID, sMRPCSpRowID, sMRPCS_RMatRowID, sMRPNO, sMRPCSAddOn, sMRPOrderQty, sMRPRate, PoItemDtlID, IsSelected, sRefOrderQty) {
    var TblObj = GetObjectByID('MRPRef_' + RowID);
    if (TblObj == null) {return false; }
    var Tbl_Index = TblObj.rows.length;
    var NewCell,sHTML="", NewRow = TblObj.insertRow(Tbl_Index);
   
    NewRow.style.backgroundColor = "lightgray";
   
    for (var i = 0; i < 4; i++) {
        NewCell = NewRow.insertCell(i);
        switch (i) {
            case 0:
                sHTML = "<td valign='top' class='questext2 BorderTop'>" + (Tbl_Index+1) + ".</td>";
                sHTML += "<input type='hidden' id='hdMRPRefType_" + RowID + "_" + Tbl_Index + "' name='hdMRPRefType_" + RowID + "_" + Tbl_Index + "' value='" + IsMatType + "' />";
                sHTML += "<input type='hidden' id='hdMRPRMatRowID_" + RowID + "_" + Tbl_Index + "' name='hdMRPRMatRowID_" + RowID + "_" + Tbl_Index + "' value='" + sMRPCS_RMatRowID + "' />";
                break;
            case 1:
                sHTML = "<input onclick=javascript:CalculateOrderQty_WithMRP(" + RowID + "," + sMRPOrderQty + ",1,'chkMRPRef_" + RowID + "_" + Tbl_Index + "')  id='chkMRPRef_" + RowID + "_" + Tbl_Index + "' name='chkMRPRef_" + RowID + "_" + Tbl_Index + "' value='" + IsSelected + "' checked type='checkbox' />";
                break;
            case 2:
                sHTML = "<input type='hidden' id='hdCostSheetID_" + RowID + "_" + Tbl_Index + "' name='hdCostSheetID_" + RowID + "_" + Tbl_Index + "' value='" + sMRPCSpRowID + "' />";
                sHTML += "<input type='hidden' id='hdMRPNo_" + RowID + "_" + Tbl_Index + "' name='hdMRPNo_" + RowID + "_" + Tbl_Index + "' value='" + sMRPNO + "' />";
                sHTML += "<a class='questions SmallCaps' name='txtMRPRefNo_" + RowID + "_" + Tbl_Index + "' id='txtMRPRefNo_" + RowID + "_" + Tbl_Index + "'  href=javascript:jsCallMasterForm('MRP','302031000','" + PoItemDtlID + "',1,'" + sMRPNO + "') >"
                sHTML += "" + sMRPNO + "</a>"
                break;
            case 3:
                sHTML = "MRP Qty<input class='InputNoBorder questext2' type='text' value='" + getNumeric(sMRPOrderQty) + "' style='width:60px; text-align:center;background-Color: transparent;' readonly id='txtMRPRefQty_" + RowID + "_" + Tbl_Index + "' name='txtMRPRefQty_" + RowID + "_" + Tbl_Index + "' /><br>";
                sHTML += "Ref Qty<input class='InputBorder questext2' type='text' value='" + getNumeric(sRefOrderQty) + "' style='width:60px; text-align:center;background-Color: transparent;'  id='txtARefQty_" + RowID + "_" + Tbl_Index + "' name='txtARefQty_" + RowID + "_" + Tbl_Index + "' onchange=javascript:MRPRefQtyCalculation(" + RowID + ") /><br>";
                sHTML += "Rate<input class='InputNoBorder questext2' type='text' value='" + getNumeric(sMRPRate) + "' style='width:60px; text-align:center;background-Color: transparent;margin-top:2px;' readonly  id='txtMRPRefRate_" + RowID + "_" + Tbl_Index + "' name='txtMRPRefRate_" + RowID + "_" + Tbl_Index + "' />";
                break;
            default:
                break;
         }
        NewCell.innerHTML = sHTML;
        NewCell.noWrap = "nowrap";
        jsTableSetCellFormat(NewCell, "", "questext2", ((i == 3) ? "right" : "left"), "top", "");
        jsTableSetCellBorder(NewCell, 0, 0, 1, 0);
        NewCell.css = "questext2";
     }
}
function GetMRPRefstring(RowID) {
    var str = "";
    var TblObj = GetObjectByID('MRPRef_' + RowID);
    if (TblObj == null) { return ""; }
    var Tbl_Index = TblObj.rows.length;
    for (var i = 0; i < Tbl_Index; i++) {

        str += (IsBlank(str) ? "" : "!")
                + GetValueByID('hdMRPRefType_' + RowID + '_' + i) //0
                + "^" + GetValueByID('hdCostSheetID_' + RowID + '_' + i) //1
                + "^" + GetValueByID('hdMRPRMatRowID_' + RowID + '_' + i) //2
                + "^" + GetValueByID('txtMRPRefQty_' + RowID + '_' + i) //3
                + "^" + GetValueByID('txtMRPRefRate_' + RowID + '_' + i) //4
                + "^" + GetValueByID('chkMRPRef_' + RowID + '_' + i, 'nchk') //5
                + "^" + GetValueByID('hdMRPNo_' + RowID + '_' + i) //6
                + "^" + GetValueByID('txtARefQty_' + RowID + '_' + i) //7
                + "^" + "RowID"; //8
       

     }
    return str;
 }
function CalculateOrderQty_WithMRP(RowID,Qty,Type,chk) {
    var TotalOrderQty = getNumeric(GetValueByID('hdMatOQty_' + RowID));
    
    if (Type > 0) {

        if (getInteger(GetValueByID(chk, 'nchk')) > 0) {

            TotalOrderQty = getNumeric(TotalOrderQty) + getNumeric(Qty);
        }
        else {
            TotalOrderQty = getNumeric(TotalOrderQty) - getNumeric(Qty);
        
        }
    
    }
    else {
       TotalOrderQty = getNumeric(TotalOrderQty) + getNumeric(Qty);
   }
   
   if (TotalOrderQty < 0) {TotalOrderQty = 0; }
    SetValueByID('hdMatOQty_' + RowID, '', TotalOrderQty);
    UnitConversion1(0, RowID);
    TotalAmt(RowID);

}

function ColorConfict(iRowID) {

    var i = 1;
    if (tblMaterial_01_Table == null) { return; }
    var MatID_Select = GetValueByID('hdMat_ID_' + iRowID);

    var ColorID_Select = GetValueByID('hdMatColor_ID_' + iRowID);

    var ColorApp_Select = getInteger(GetValueByID('hdMatCol_App_' + iRowID));
    if (ColorID_Select == "") { return; }
    for (i = Material_01_Heading_Rows; i < Material_01_Records; i++) {
        if (i == iRowID) { continue; }
        var sMat_ID = "", ColorID = "", ColorApp = 0;
        sMat_ID = GetValueByID('hdMat_ID_' + i);
        ColorApp = getInteger(GetValueByID('hdMatCol_App_' + i));
        ColorID = GetValueByID('hdMatColor_ID_' + i);
        if (ColorID == "" || ColorApp < 1) { continue; }
        if (sMat_ID == MatID_Select && ColorID == ColorID_Select) {
            SetValueByID('hdMatColor_ID_' + iRowID, '', '');
            SetValueByID('txtMatColor_' + iRowID, '', '');
            alert('Select different color because color already exists in the list!'); break;
        }



    }
}

function MRPRefQtyCalculation(RowID) {
    var TotalOrderedQty = 0,TotalRefQty=0,Valid=0;
    var VPO_MRPTBL = GetObjectByID('MRPRef_' + RowID);
    if (VPO_MRPTBL == null) { return false; }
    TotalOrderedQty = getNumeric(GetValueByID('hdMatOQty_' + RowID));
    var MRP_TRIndex = VPO_MRPTBL.rows.length;
    for (var R = 0; R < MRP_TRIndex; R++) {
        var TMRPQTY = getNumeric(GetValueByID('txtMRPRefQty_' + RowID + '_' + R));
        var TRefQTY = getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + R));
        if (getInteger(GetValueByID('chkMRPRef_' + RowID + '_' + R, 'nchk')) > 0) {

        // following validation commented by Mohit on 05 Dec 2015 on request of Toram - (allow user to enter ref qty. more than MRP Qty)
//            if (TMRPQTY < TRefQTY) {

//                Valid = 1;
//                SetValueByID('txtARefQty_' + RowID + '_' + R, '', roundfloat(TMRPQTY, 4));
//                TotalRefQty += TMRPQTY;
//            }
//            else {
//                TotalRefQty += TRefQTY;
//            }
           TotalRefQty += TRefQTY;
        }
    }
    SetValueByID('hdMatOQty_' + RowID, '', roundfloat(TotalRefQty, 4));
    SetValueByID('hdTotalMRPQTY_' + RowID, '', roundfloat(TotalRefQty, 4));
    // following validation commented by Mohit on 05 Dec 2015 on request of Toram - (allow user to enter ref qty. more than MRP Qty)

//    if (Valid == 1) {    
//        alert('MRP Ref Qty could not greater than MRP Total Qty!');
//        return false;
//    }
//    else {
//        return true;
    //    }
return true;
}

function TotalOrderedQtyTOMRPRefQty(RowID) {
    var MRPRefQty = 0;
    var TotalOrderedQty = getNumeric(GetValueByID('hdMatOQty_' + RowID));
    var VPO_MRPTBL = GetObjectByID('MRPRef_' + RowID);

    if (VPO_MRPTBL == null) { return false; }
    var MRP_TRIndex = VPO_MRPTBL.rows.length;
  
    for (var R = 0; R < MRP_TRIndex; R++) {
        var TMRPQTY = getNumeric(GetValueByID('txtMRPRefQty_' + RowID + '_' + R));
        var TRefQTY = getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + R));
        if (TotalOrderedQty < 0 || TotalOrderedQty == 0) { SetValueByID('txtARefQty_' + RowID + '_' + R, '', 0); continue; }
        if (getInteger(GetValueByID('chkMRPRef_' + RowID + '_' + R, 'nchk')) > 0) {
            if (TRefQTY > getNumeric(TotalOrderedQty)) {
                SetValueByID('txtARefQty_' + RowID + '_' + R, '', roundfloat(TotalOrderedQty, 4));
            }
            else {
                TotalOrderedQty = getNumeric(TotalOrderedQty) - getNumeric(TRefQTY);
            }

            MRPRefQty += getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + R));
        }


    }
    SetValueByID('hdTotalMRPQTY_' + RowID, '', roundfloat(MRPRefQty, 4));
}
//---------------------------------MRP Ref End------------------------------------------------------------


