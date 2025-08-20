
var VPOTypeTbl_Name = "VPOTable_Tbl_11";
var VPOTypeTbl_Obj;
var VPOTypeTbl_11_IsEnableMode = 0;
var sVal = "S.No.||Particulars|Ordered Qty|Issue Material|Received Qty|MRP Ref";
function Mat_WidthValid(obj, IsWidth) {
    var ObjByID = GetObjectByID(obj);
    if (IsWidth > 0) {
        var iWidth = getInteger(GetValueByID(obj));
        SetValueByID(obj, '', iWidth);
    }
    else {
        SetValueByID(obj, '', '');
    }
}
function ValidateDuplicate_Color_Size(RowID) {
    if (VPOTypeTbl_Obj == null) return;
    var MatID = GetValueByID('hd_Mat_ID_' + RowID);
    var isColor = GetValueByID('hd_Mat_IsColor_' + RowID);
    var isWidth = GetValueByID('hd_Mat_IsWidth_' + RowID);
    var ColorID = GetValueByID('hd_Mat_ColorID_' + RowID);
    var Matwidth = GetValueByID('txtMat_Width_' + RowID);    
    var isSame = true;

    var TR_index = VPOTypeTbl_Obj.rows.length;
    for(var i = 0; i < TR_index; i++) {
        if (i == RowID) continue;

        var sMat_ID = "", ColorApp = 0, WidthApp = 0;
        sMat_ID = GetValueByID('hd_Mat_ID_' + i);

        if (sMat_ID.trim() == MatID){
            if (isColor == 1)
                if (ColorID != GetValueByID('hd_Mat_ColorID_' + i))
                    isSame = false;                
           
            if (isWidth == 1)
                if (Matwidth != GetValueByID('txtMat_Width_' + i))
                    isSame = false;                
            
            if (isSame) {
                if (isWidth)
                    SetValueByID('txtMat_Width_' + RowID, '', '');
                if (isColor == 1) {
                    SetValueByID('hd_Mat_ColorID_' + RowID, '', '');
                    SetValueByID('txtMat_Color_' + RowID,'','');
                }
                alert('Please enter different' + (isColor ? ' color' : '') + (isWidth ? (isColor ? ' and' : '') + ' size' : '') + '.');
                SetAttributeByID('txtMat_Width_' + RowID,'','focus','');
            }
        }           
    }
}

function OpenMaterialHelp(OptionID, txtText, txtID, sItemTypeID, sItemCatgID) {
    var sURL, sParam, sSearchOn;
    OptionID = "301068000";
    //301068000
    sParam = "OptionID=" + OptionID + "&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=&ItemCatgID=&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}

function VPO_setVars_11(iMode, iScreenType, IsEnableMode) {
    VPOTypeTbl_Obj = GetObjectByID(VPOTypeTbl_Name);
    VPOTypeTbl_11_IsEnableMode = IsEnableMode;
    VPO_PutHeading_11(sVal);
}
function VPO_PutHeading_11(sHeading) {
    if (VPOTypeTbl_Obj == null) return;

    var i, iWidth, objRow, objCell, aCells;
    
    var TR_index = VPOTypeTbl_Obj.rows.length;
    objRow = VPOTypeTbl_Obj.insertRow(TR_index);
    objRow.setAttribute("height", "22");
   
    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {

       
        objCell = objRow.insertCell(i);

        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 0 || i == 1) ? "1%" : ((i == 4 || i == 15) ? "20%" : "1%"));



        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}
function AddMat_HelpSelected_11(VPOTypeID) {
    var jMaterialID = GetValueByID('hdMaterialID');
    ArrayList = jMaterialID.split('|');
    var jMaterialstring = VPOEntry.GetNewMataterial_Detail(ArrayList[0],0).value;
    if (jMaterialstring == "") { return; }

    var Mat_RWDetail = VPOEntry.GetNewMataterial_Detail(ArrayList[0], 1).value;

    var Mat_ID, Mat_Name, Cat_ID, Cat_Name, CUnitID, PurchUnitID, IsColor,IsGSM=0,GSMValue='', IsWidth, IsExDate, Rate = 0, C_UnitName;
    arrIDs = jMaterialstring.split('|');
    if (arrIDs.length < 11) { return; }

   

    Mat_ID = arrIDs[0];
    Cat_ID = arrIDs[1];
    Cat_Name = arrIDs[2];
    CUnitID = arrIDs[3];
    PurchUnitID = arrIDs[4];
    IsColor = arrIDs[5];
    IsWidth = arrIDs[6];
    IsExDate = arrIDs[7];
    Mat_Name = arrIDs[10];
    C_UnitName = arrIDs[11];
    IsGSM = getInteger(arrIDs[13]);
    var TR_index = VPOTypeTbl_Obj.rows.length;
    for (var i = 0; i < TR_index; i++) {
        var sMat_ID = "", ColorApp = 0;
        sMat_ID = GetValueByID('hd_Mat_ID_' + i);
        ColorApp = GetValueByID('hd_Mat_IsColor_' + i);
        if (sMat_ID.trim() == Mat_ID && ColorApp == IsColor && IsBlank(GetValueByID('txtMat_Color_' + i))) {
            return;
        }
    }

    VPO_AddMaterial_11("", Mat_ID, "", Mat_Name, Cat_ID, Cat_Name, "", CUnitID, PurchUnitID, IsColor, IsWidth, "", "", "", 0, 0, "", "", "", 0, GSMValue, IsGSM, Mat_RWDetail, 0, "", 1);
}

function VPO_AddMaterial_11(sRow_ID, Mat_ID, Mat_No, Mat_Name, Cat_ID, Cat_Name, AddOn, CUnitID, PUnitID, IsColor, IsWidth, sColorID, sColorDs, sWidth, OrderQty, TotalValue, sDelvPlaceDs, sDelvPlaceID, sDelvDate, iRecQty, sGSMValue, IGSMApplicable, sRWString, IsMRPRef, sMRPRef, iSelected) {
    if (VPOTypeTbl_Obj == null) return;
    var i, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell, iRefOpen = 1;
    var TR_index = VPOTypeTbl_Obj.rows.length;
    objRow = VPOTypeTbl_Obj.insertRow(TR_index);
    objRow.setAttribute("ID", "TR_VPO_11_" + TR_index + "");
    objRow.setAttribute("height", "22");
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    iRefOpen = (OrderQty > iRecQty ? 1 : 2);
    for (i = 0; i < 7; i++) {
        objCell = objRow.insertCell(i);
        
        switch (i) {//Switch Case Start
            case 0:
                sHTML = "&nbsp;<span class='questext2'>" + (TR_index) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hd_PROWID_" + (TR_index) + "' id='hd_PROWID_" + (TR_index) + "' value='" + sRow_ID + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_ID_" + (TR_index) + "' id='hd_Mat_ID_" + (TR_index) + "' value='" + Mat_ID + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_IsColor_" + (TR_index) + "' id='hd_Mat_IsColor_" + (TR_index) + "' value='" + IsColor + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_IsWidth_" + (TR_index) + "' id='hd_Mat_IsWidth_" + (TR_index) + "' value='" + IsWidth + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_ColorID_" + (TR_index) + "' id='hd_Mat_ColorID_" + (TR_index) + "' value='" + sColorID + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_DelvPlaceID_" + (TR_index) + "' id='hd_Mat_DelvPlaceID_" + (TR_index) + "' value='" + sDelvPlaceID + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_CUnitID_" + (TR_index) + "' id='hd_Mat_CUnitID_" + (TR_index) + "' value='" + CUnitID + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_PUnitID_" + (TR_index) + "' id='hd_Mat_PUnitID_" + (TR_index) + "' value='" + PUnitID + "' />";
                sHTML += "<input type='hidden' name='hd_IsMRPRef_" + (TR_index) + "' id='hd_IsMRPRef_" + (TR_index) + "' value='" + IsMRPRef + "' />";
                sHTML += "<input type='hidden' name='hd_Mat_IsGSM_" + (TR_index) + "' id='hd_Mat_IsGSM_" + (TR_index) + "' value='" + IGSMApplicable + "' />";
                break;
            case 1:
                sHTML = "<input type='checkbox' id='chkMat_Chk_" + TR_index + "' name='chkMat_Chk_" + TR_index + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + "  onchange=javascript:Mat_TotalCalculation(" + TR_index + ") />";
                break;
            case 2:
                sHTML = "<a class='questions Bold SmallCaps' title='" + Mat_No + "'  name='aMatName_" + TR_index + "' id='aMatName_" + TR_index + "'   >" + Mat_Name + "</a>";
                sHTML += "<br><table>";
                sHTML += "<tr>";
                sHTML += "<td>Add On:</td>";
                sHTML += "<td><input type='text' name='txtMat_AddOn_" + (TR_index) + "' id='txtMat_AddOn_" + (TR_index) + "' value='" + AddOn + "' MaxLength='50'  class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' /></td><td></td>";
                sHTML += "</tr>";
                sHTML += "<tr " + (IsColor > 0 ? "" : "style='display:none;'") + ">";
                sHTML += "<td>Color:</td>";
                sHTML += "<td><input type='text' name='txtMat_Color_" + (TR_index) + "' id='txtMat_Color_" + (TR_index) + "' value='" + sColorDs + "' onblur=javascript:ValidateDuplicate_Color_Size(" + TR_index + ")  readonly class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' /></td>";
                sHTML += "<td>";
                if (IsColor > 0) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtMat_Color_" + (TR_index) + "','hd_Mat_ColorID_" + (TR_index) + "') alt='Add Unit Conversion' Title='Select Color'  src='../../sysImages/file.gif' name='ImgMat_ColorHelp_" + TR_index + "' id='ImgMat_ColorHelp_" + TR_index + "' />";
                }
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "<tr " + (IsWidth > 0 ? "" : "style='display:none;'") + ">";
                sHTML += "<td>Width:</td>";
                sHTML += "<td><input type='text'  maxlength='10' name='txtMat_Width_" + (TR_index) + "' id='txtMat_Width_" + (TR_index) + "' value='" + (IsWidth > 0 ? sWidth : "") + "' onblur=javascript:Mat_WidthValid('txtMat_Width_" + TR_index + "'," + IsWidth + ") class='InputBorder questext2' onchange=javascript:ValidateDuplicate_Color_Size(" + TR_index + ") style='width:100px; text-align:center;background-Color: transparent;'  " + (IsWidth > 0 ? "" : "readonly") + " /></td><td></td>";
                sHTML += "</tr>";

                if (IGSMApplicable > 0) {
                    sHTML += "<tr height='24px'>";
                    sHTML += "<td>GSM:</td><td clspan='1'>";
                    sHTML += "<input type='text'  maxlength='10' onblur='checkMoney(this, 0)' name='txtMat_GSM_" + (TR_index) + "' id='txtMat_GSM_" + (TR_index) + "' value='" + (IGSMApplicable < 1 ? "" : sGSMValue) + "' class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;'  " + (IGSMApplicable < 1 ? "readonly disabled" : "") + " />";
                    sHTML += "</td>";
                    sHTML += "<td>";
                    //sHTML += "<input type='checkbox' id='chkMat_GSMChk_" + TR_index + "' name='chkMat_GSMChk_" + TR_index + "' value='1' " + (IGSMApplicable < 1 ? "" : "checked") + "  onchange=javascript:Mat_GSMApplicable(" + TR_index + ") />";
                    sHTML += "</td>";
                    sHTML += "</tr>";
                }

                sHTML += "<tr>";
                sHTML += "<td>Unit:</td><td colspan='2'>";
                sHTML += "<select id='cboMat_CUnit_" + TR_index + "' name='cboMat_CUnit_" + TR_index + "' "
                sHTML += " class='InputBorder questext2' style='width:85%;font-size:x-small;' ></select>"
                sHTML += "</td></tr>";

                sHTML += "<tr>";
                sHTML += "<td>Delv Place:</td>";
                sHTML += "<td><input type='text' name='txtMat_DelvPlace_" + (TR_index) + "' id='txtMat_DelvPlace_" + (TR_index) + "' value='" + sDelvPlaceDs + "'  readonly class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' /></td>";
                sHTML += "<td><img style='cursor: pointer' onclick=javascript:jsOpenHelp('793','txtMat_DelvPlace_" + (TR_index) + "','hd_Mat_DelvPlaceID_" + (TR_index) + "','','numval2=1') alt='Delivery Place' Title='Select Delivery Place'  src='../../sysImages/file.gif' name='ImgMat_DPlace_" + TR_index + "' id='ImgMat_DPlace_" + TR_index + "' /></td>";
                sHTML += "<td>";
                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += "<td>Delv Date:</td><td colspan='2'>";
                sHTML += JSGetC1DateTextHTML('txtMat_DelvDate_' + TR_index, 'hdMat_DelvDate_' + TR_index, sDelvDate);
                sHTML += "</td></tr>";

                sHTML += "<tr>";
                sHTML += "<td colspan='3' align='center'>";
                sHTML += "<a class='questions Bold' href=javascript:CheckStock_Help('11_D'," + TR_index + ",1) style='color:#EF5518;' >Check Stock</a>";
                sHTML += "</td></tr>";
                sHTML += "</table>";
                break;
            case 3:
                sHTML = "<input type='text' name='txtMat_OrderQty_" + (TR_index) + "' id='txtMat_OrderQty_" + (TR_index) + "' value='" + OrderQty + "'  class='InputBorder questext2' style='width:60px; text-align:center;background-Color: transparent;' onchange=javascript:Mat_TotalCalculation(" + TR_index + ") />";
              
                break;
            case 4:
                sHTML = "<table width='100%' cellspacing='0' cellpadding='0' border='0'><tr><td align='right'>";
                sHTML += "<input type='hidden' name='hdRMat_Save_" + (TR_index) + "' id='hdRMat_Save_" + (TR_index) + "' value='' />";
                sHTML += "<input type='hidden' name='hdRMat_HelpID_" + (TR_index) + "' id='hdRMat_HelpID_" + (TR_index) + "' value='' />";
                sHTML += "<input type='text' name='hdRMat_HelpDs_" + (TR_index) + "' id='hdRMat_HelpDs_" + (TR_index) + "' value='' style='height:0px;width:0px;' class='InputNoBorder' onfocus=javascript:RMatHelpSelected(" + TR_index + ") />";
                sHTML += "<input type='text' name='txtMat_TotalValue_" + (TR_index) + "' id='txtMat_TotalValue_" + (TR_index) + "' value='" + TotalValue + "'  class='InputNoBorder questext2' style='width:60px; text-align:center;background-Color: transparent;' readonly/>";
                sHTML += "<img style='cursor: pointer' onclick=javascript:OpenMaterialHelp('301068000','hdRMat_HelpDs_" + (TR_index) + "','hdRMat_HelpID_" + (TR_index) + "','') alt='Select Raw Material' Title='Select Raw Material'  src='../../sysImages/help.gif' name='ImgRMat_Help_" + TR_index + "' id='ImgRMat_Help_" + TR_index + "' />";
                sHTML += "</td></tr>";
                sHTML += "<tr><td align='left' valign='top'>";
                sHTML += "<table width='100%' id='TBL_RMat_" + TR_index + "' name='TBL_RMat_" + TR_index + "' cellspacing='0' cellpadding='0' border='0'>";
                sHTML += "<tr height='24' class='silver'><td align='center' class='BorderRightSilver BorderTopSilver' width='1%'>S.No</td><td align='center' class='BorderRightSilver BorderTopSilver' width='1%'></td><td align='center' class='BorderRightSilver BorderTopSilver'>Raw Material</td><td align='center' class='BorderRightSilver BorderTopSilver' >Qty</td><td align='center' class='BorderRightSilver BorderTopSilver' >Issued Qty</td><td align='center' class='BorderRightSilver BorderTopSilver'>Process</td></tr></table>";
                sHTML += "<tr><td></td></tr>";
                sHTML += "</td></tr></table>";
                break;
            case 5:
                sHTML = "";
                if (VPOTypeTbl_11_IsEnableMode > 0) {
                    sHTML = "<a class='questext2' Title='Challan Detail' onclick=javascript:jsCallMasterForm('STOCKNAV','302022000','" + sRow_ID + "','',0,'13'," + iRefOpen + ")  style='cursor: pointer'>" + iRecQty + "</a>";
                }
             
                break;
            case 6:
                // sHTML = "<div style='text-align:right;'><img style='cursor: pointer' onclick=javascript:jsOpenHelp('1012','hdRMat_MRPRefDS_" + (TR_index) + "','hdRMat_MRPRefID_" + (TR_index) + "') alt='Select Raw Material' Title='Select Color'  src='../../sysImages/help.gif' name='ImgMRPRef_Help_" + TR_index + "' id='ImgMRPRef_Help_" + TR_index + "' /></div>";
                //sHTML += "<input type='hidden' name='hdRMat_MRPRefID_" + (TR_index) + "' id='hdRMat_MRPRefID_" + (TR_index) + "' value='' />";
                //sHTML += "<input type='hidden' name='hdRMat_MRPRefDS_" + (TR_index) + "' id='hdRMat_MRPRefDS_" + (TR_index) + "' value='' />";
                sHTML = "<table id='TBL_MRPREF_" + TR_index + "' name='TBL_MRPREF_" + TR_index + "' cellspacing='0' cellpadding='0' width='100%' border='0' " + ">";
                sHTML += "</table>";

                break;
            default:
                sHTML = "";
                break;
        } //Switch Case End

        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";

        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : ((i == 12) ? "right" : "center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);

        jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);



    }

    FillComboFromArray('cboMat_CUnit_' + TR_index, UnitArray, 'hd_Mat_CUnitID_' + TR_index, "");

    RWStringBind(TR_index, sRWString);
    
    MRPRef_Bind(TR_index, sMRPRef);
    if (sRow_ID == "") {Mat_TotalCalculation(TR_index); }
}



function VPO_Save_11() {
    if (VPOTypeTbl_Obj == null) {return true; }
    var TR_index = VPOTypeTbl_Obj.rows.length;
    var i, str = '', strFldSep = "|";
    for (i = 1; i < TR_index; i++) {
        str += (IsBlank(str) ? "" : "[!!]")
            + GetValueByID('chkMat_Chk_' + i, 'nchk') //=IsSelected---0
		    + strFldSep + GetValueByID('hd_PROWID_' + i) //Row ID----1
            + strFldSep + GetValueByID('hd_Mat_ID_' + i) //MaterialID----2
            + strFldSep + GetValueByID('txtMat_AddOn_' + i) //AddOn----3
            + strFldSep + GetValueByID('hd_Mat_IsColor_' + i) //Is Color----4
            + strFldSep + GetValueByID('hd_Mat_IsWidth_' + i) //IsWidth-----5
            + strFldSep + GetValueByID('hd_Mat_ColorID_' + i) //ColorID-----6
		    + strFldSep + GetValueByID('txtMat_Width_' + i) //Width---------7
            + strFldSep + GetValueByID('cboMat_CUnit_' + i, 'vcbo') //CUnitID-----8
            + strFldSep + GetValueByID('hd_Mat_PUnitID_' + i) //PUnit-------9
            + strFldSep + GetValueByID('txtMat_OrderQty_' + i) //Order Qty--10
            + strFldSep + GetValueByID('hd_Mat_DelvPlaceID_' + i) //DelvID---11
            + strFldSep + GetValueByID('txtMat_DelvDate_' + i) //DelvDate---12
            + strFldSep + "0" //Mat Rate---13
            + strFldSep + GetValueByID('txtMat_TotalValue_' + i) //Total Amount---14
            + strFldSep + GetValueByID('hd_Mat_IsGSM_' + i) // GSM Is IsSelected---15
            + strFldSep + getNumeric(GetValueByID('txtMat_GSM_' + i)) //GSM Value---------16
            + strFldSep + i; //Ref---17 Ref
           RMat_Save(i);
        var MRPRef=MRPRef_Save(i);
        str += strFldSep + MRPRef; //Ref 18
    }
    SetValueByID('hdVPOSave', '', str);
    
    return true;
}


//Raw Material Start
function RWStringBind(iRow, RWString) {
    if (RWString == "") { return; }
    arrIDs = RWString.split('|');
    if (arrIDs.length < 1) { return; }
    for (var M = 0; M < arrIDs.length; M++) {
        if (arrIDs[M] == "") { continue; }
        var SubArray = arrIDs[M].split('~');
        if (SubArray.lenght < 20) { continue; }

        AddNew_RawMaterial(iRow, SubArray[1], SubArray[2], SubArray[3], SubArray[5], SubArray[6], SubArray[7], SubArray[8], SubArray[9], SubArray[10], SubArray[11], SubArray[12], SubArray[13], SubArray[14], SubArray[15], SubArray[16], SubArray[17], SubArray[18], SubArray[19], SubArray[20], SubArray[21], SubArray[22], SubArray[23], 1, SubArray[4]);
    }

}
function RMatHelpSelected(iRow) {
    var jMaterialID = GetValueByID('hdRMat_HelpID_' + iRow);
    var sRowID = "",RMat_ID="",RMat_No="",RMat_Name="",RMat_CatID,RMat_CatDs,RMat_IsColor=0,RMat_IsWidth=0,RMat_ColorID="",RMat_ColorDs="",RMat_Width="",CUnitID="",PUnitID="",QTYCalType=0,QtyCalValue=0,TQty=0,IssueQty=0;
    ArrayList = jMaterialID.split('|');
    var jMaterialstring = VPOEntry.GetRawMaterialDetail(ArrayList[0],0).value;
    if (jMaterialstring == "") { return; }
    arrIDs = jMaterialstring.split('|');
    if (arrIDs.length < 16) { return; }
    sRowID = arrIDs[0];
    RMat_ID = arrIDs[1];
    RMat_Name = arrIDs[2];
    RMat_No = arrIDs[3];
    RMat_CatID = arrIDs[4];
    RMat_CatDs = arrIDs[5];
    RMat_IsColor = arrIDs[6];
    RMat_IsWidth = arrIDs[7];

    RMat_ColorID = arrIDs[8];
    RMat_ColorDs = arrIDs[9];
    RMat_Width = arrIDs[10];

    CUnitID = arrIDs[11];
    PUnitID = arrIDs[12];

    QTYCalType = arrIDs[13];
    QtyCalValue = arrIDs[14];
    TQty = arrIDs[15];
    IssueQty = arrIDs[16];
    var RM_TBLObj = GetObjectByID('TBL_RMat_' + iRow);
    if (RM_TBLObj == null) { return; }
    var RM_TR_index = RM_TBLObj.rows.length;
    for (var R = 1; R < RM_TR_index; R++) {
        var ORMat_ID = GetValueByID('hd_RMat_ID_' + iRow + '_' + R);
        if (ORMat_ID == RMat_ID) { return; }
       
    }

    AddNew_RawMaterial(iRow, sRowID, RMat_ID, RMat_Name, RMat_CatID, RMat_CatDs, RMat_IsColor, RMat_IsWidth, RMat_ColorID, RMat_ColorDs, RMat_Width, CUnitID, PUnitID, QTYCalType, QtyCalValue, TQty, IssueQty, "", "", "", 0, 0, "", 1, RMat_No);
    Mat_TotalCalculation(iRow); 
}
function AddNew_RawMaterial(Main_iRow, Row_ID, R_Mat_ID, R_Mat_Name, R_Mat_CatID, R_Mat_CatDs, R_IsColor, R_IsWidth, R_Mat_ColorID, R_Mat_ColorDs, R_Mat_Width, R_Mat_CUnitID, R_Mat_PUnitID, QtyCalType, QtyCalValue, TQty, IssueQty, IssuePlaceID, IssuePlaceDs, IssueDate, StockQty, IssuedToStockQty, sRMAT_PRList, iSelected, RMat_No) {
    var sHTML = "";
    var RM_TBLObj = GetObjectByID('TBL_RMat_' + Main_iRow);
    if (RM_TBLObj == null) {return; }
    var RM_TR_index = RM_TBLObj.rows.length;
    var RM_objRow = RM_TBLObj.insertRow(RM_TR_index);
    var ObjString = Main_iRow + "_" + RM_TR_index;
    var iRefOpen = (getNumeric(IssueQty) > getNumeric(IssuedToStockQty) ? 1 : 2);
    for (i = 0; i < 6; i++) {
        var RM_objCell = RM_objRow.insertCell(i);
        switch (i) { //Switch Start
            case 0:
                sHTML = "&nbsp;<span class='questext2'>" + (RM_TR_index) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hd_RMat_RowID_" + (ObjString) + "' id='hd_RMat_RowID_" + (ObjString) + "' value='" + Row_ID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_ID_" + (ObjString) + "' id='hd_RMat_ID_" + (ObjString) + "' value='" + R_Mat_ID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_CatID_" + (ObjString) + "' id='hd_RMat_CatID_" + (ObjString) + "' value='" + R_Mat_CatID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_IsColor_" + (ObjString) + "' id='hd_RMat_IsColor_" + (ObjString) + "' value='" + R_IsColor + "' />";
             
                    sHTML += "<input type='hidden' name='hd_RMat_IsWidth_" + (ObjString) + "' id='hd_RMat_IsWidth_" + (ObjString) + "' value='" + R_IsWidth + "' />";
             
                sHTML += "<input type='hidden' name='hd_RMat_ColorID_" + (ObjString) + "' id='hd_RMat_ColorID_" + (ObjString) + "' value='" + R_Mat_ColorID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_CUnitID_" + (ObjString) + "' id='hd_RMat_CUnitID_" + (ObjString) + "' value='" + R_Mat_CUnitID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_IssuePlaceID_" + (ObjString) + "' id='hd_RMat_IssuePlaceID_" + (ObjString) + "' value='" + IssuePlaceID + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_AvblStock_" + (ObjString) + "' id='hd_RMat_AvblStock_" + (ObjString) + "' value='" + StockQty + "' />";
                sHTML += "<input type='hidden' name='hd_RMat_IssueQty_" + (ObjString) + "' id='hd_RMat_IssueQty_" + (ObjString) + "' value='" + IssueQty + "' />";
                break;
            case 1:
                sHTML = "<input type='checkbox' id='chkRMat_Chk_" + ObjString + "' name='chkRMat_Chk_" + ObjString + "' onclick=javascript:Mat_TotalCalculation(" + Main_iRow + ") "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + "  />";
                break;
            case 2:
                sHTML = "<a class='questions Bold SmallCaps' title='" + RMat_No + "' name='aRMatName_" + ObjString + "' id='aRMatName_" + ObjString + "'   >" + R_Mat_Name + "</a>";
                sHTML += "<br><table>";
                sHTML += "<tr " + (R_IsColor > 0 ? "" : "style='display:none;'") + ">";
                sHTML += "<td>Color:</td>";
                sHTML += "<td><input type='text' name='txtRMat_Color_" + (ObjString) + "' id='txtRMat_Color_" + (ObjString) + "' value='" + R_Mat_ColorDs + "'  readonly class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' /></td>";
                sHTML += "<td>";
                if (R_IsColor > 0) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txtRMat_Color_" + (ObjString) + "','hd_RMat_ColorID_" + (ObjString) + "') alt='Add Unit Conversion' Title='Select Color'  src='../../sysImages/file.gif' name='ImgMat_ColorHelp_" + ObjString + "' id='ImgMat_ColorHelp_" + ObjString + "' />";
                }
                sHTML += "</td>";
                sHTML += "</tr>";

                sHTML += "<tr " + (R_IsWidth > 0 ? "" : "style='display:none;'") + ">";
                sHTML += "<td>Width:</td>";
                sHTML += "<td><input type='text'  maxlength='10' name='txtMat_Width_" + (ObjString) + "' id='txtMat_Width_" + (ObjString) + "' value='" + (R_IsWidth > 0 ? R_Mat_Width : "") + "'  class='InputBorder questext2'  onblur=javascript:Mat_WidthValid('txtMat_Width_" + ObjString + "'," + R_IsWidth + ")  style='width:100px; text-align:center;background-Color: transparent;'  " + (R_IsWidth > 0 ? "" : "readonly") + " /></td><td></td>";
                sHTML += "</tr>";
                sHTML += "<tr><td align='left' valign='top'>Unit:</td>";
                sHTML += "<td>";
                sHTML += "<select id='cboRMat_CUnit_" + ObjString + "' name='cboRMat_CUnit_" + ObjString + "' "
                sHTML += " class='InputBorder questext2' style='width:95%;font-size:x-small;' ></select>"
                sHTML += "</td><td></td></tr>";
                sHTML += "<tr><td align='left' valign='top'>Place:</td>";
                sHTML += "<td><input type='text' name='txtRMat_IssuePlace_" + (ObjString) + "' id='txtRMat_IssuePlace_" + (ObjString) + "' value='" + IssuePlaceDs + "'  readonly class='InputBorder questext2' style='width:100px; text-align:center;background-Color: transparent;' /></td>";
                //sHTML += "<td align='left' valign='top'><img style='cursor: pointer' onclick=javascript:jsOpenHelp('793','txtRMat_IssuePlace_" + (ObjString) + "','hd_RMat_IssuePlaceID_" + (ObjString) + "') alt='Issue Place' Title='Select Place'  src='../../sysImages/file.gif' name='ImgMat_IssuePlaceHelp_" + ObjString + "' id='ImgMat_IssuePlaceHelp_" + ObjString + "' /></td>";
                sHTML += "<td align='left' valign='top'><img style='cursor: pointer' onclick=javascript:CheckStock_Help('11_I','" + ObjString + "',0) alt='Issue Place' Title='Select Issue Place'  src='../../sysImages/file.gif' name='ImgMat_IssuePlaceHelp_" + ObjString + "' id='ImgMat_IssuePlaceHelp_" + ObjString + "' /></td>";
                sHTML += "</tr>";
                sHTML += "<tr><td align='left' valign='top'>Date:</td><td colspan='2'>";
                sHTML += JSGetC1DateTextHTML('txtRMat_IssueDate_' + ObjString, 'txtRMat_IssueDate_' + ObjString, IssueDate);
                sHTML += "</td></tr>";

                sHTML += "<tr><td align='center' colspan='3'>";
                if (IssuePlaceID != "") {
                    //sHTML += (getNumeric(IssueQty) <= getNumeric(StockQty) ? "<div style='color:green;'  id='STKDIV_" + ObjString + "' name='STKDIV_" + ObjString + "' >In Hand Stock:" + StockQty + "</div>" : "<div style='color:red;'  id='STKDIV_" + ObjString + "' name='STKDIV_" + ObjString + "' >In Hand Stock:" + StockQty + "</div>");
                }
                else {
                    sHTML += "<div style='color:red;' id='STKDIV_" + ObjString + "' name='STKDIV_" + ObjString + "' >Select Issue Place</div>";
                }
                sHTML += "</td></tr>";
                //if (VPOTypeTbl_11_IsEnableMode < 1) {
                    sHTML += "<tr><td align='center' colspan='3'>";
                    sHTML += "<a class='questions Bold' href=javascript:PreviousProcessStock(" + Main_iRow + "," + RM_TR_index + ")>Previous Processed Stock</a>";
                    sHTML += "</td></tr>";
                //}
                sHTML += "</table>";
                break;
            case 3:
                sHTML = "<table width='100%'>";
                sHTML += "<tr><td width='50%'>";
                sHTML += jsBuildComboString("cboRMat_QtyCalType_" + ObjString, "Qty~0|%~1", QtyCalType, true, "98%", true, "onchange=javascript:Mat_TotalCalculation(" + Main_iRow + ")", "InputBorder questext2", "background-color: transparent;");
                sHTML += "</td>";
                sHTML += "<td>";
                sHTML += "<input type='text' id='txtRMat_QtyCalValue_" + ObjString + "' name='txtRMat_QtyCalValue_" + ObjString + "' class='InputBorder questext2' value='" + QtyCalValue + "' style='width:60px; background-color: transparent; text-align: center' onchange=javascript:Mat_TotalCalculation(" + Main_iRow + ") >";
                sHTML += "</td></tr>";
                sHTML += "<tr><td align='left' valign='top'>Qty:</td>";
                sHTML += "<td><input type='text' name='txtRMat_TQty_" + (ObjString) + "' id='txtRMat_TQty_" + (ObjString) + "' value='" + TQty + "'  readonly class='InputNoBorder questext2' style='width:60px; text-align:center;background-Color: transparent;'  readonly />";
                sHTML += "</td></tr>";

                sHTML += "<tr><td align='left' valign='top'>Issue Qty:</td>";
                sHTML += "<td><input type='text' name='txtRMat_IssueQty_" + (ObjString) + "' id='txtRMat_IssueQty_" + (ObjString) + "' value='" + IssueQty + "'  readonly class='InputNoBorder questext2' style='width:60px; text-align:center;background-Color: transparent;'  readonly />";
                sHTML += "</td></tr>";

                sHTML += "<tr><td align='center' valign='top' colspan='2'>";
               // sHTML += "<a class='questions Bold' href=javascript:CheckStock_Help('11_I','" + ObjString + "',1) style='color:#EF5518;' >Check Stock</a>";
                sHTML += "</td></tr>";
                sHTML += "</table>";

                break;
            case 4:
                sHTML = "<center><a class='questext2 Bold SmallCaps' title='Issued Qty Challan Detail' style='cursor: pointer' onclick=javascript:jsCallMasterForm('STOCKNAV','302022000','','" + Row_ID + "',0,'23'," + iRefOpen + ") >" + IssuedToStockQty + "</a></center>";
                break;
            case 5:
                sHTML = "<table width='100%' id='divProcess_" + ObjString + "'>";
                sHTML += "<tr>";
                sHTML += "<td align='left' valign='top'>";
                sHTML += "<table id='TBL_RW_PR_" + ObjString + "' name='TBL_RW_PR_" + ObjString + "' cellspacing='0' cellpadding='0' border='0' width='100%'>";
                sHTML += "</table>";
                sHTML += "</td>";
                sHTML += "<td align='center' valign='top' width='1%'>";

                sHTML += "<input type='button' id='RMbtnAddProcess_" + ObjString + "' name='RMbtnAddProcess_" + ObjString + "'  value='Add Process' onclick=javascript:RMatProcess_ActivityHelp(" + Main_iRow + "," + RM_TR_index + ") class='InputButtonBorder XXSmall' style='width:70px' />";
                sHTML += " <br><input type='button' id='btnMaterialProcess_Shuffle_Up_" + ObjString + "' name='btnMaterialProcess_Shuffle_Up_" + ObjString + "'  value='Up' class='InputButtonBorder XXSmall' style='width:60px'  onclick=javascript:MatProcess_ShuffleRow(-1," + Main_iRow + "," + RM_TR_index + ") />";
                sHTML += " <br><input type='button' id='btnMaterialProcess_Shuffle_Dn_" + ObjString + "' name='btnMaterialProcess_Shuffle_Dn_" + ObjString + "'  value='Down' class='InputButtonBorder XXSmall' style='width:60px'  onclick=javascript:MatProcess_ShuffleRow(1," + Main_iRow + "," + RM_TR_index + ")  />";
                sHTML += " <br/><input type='hidden' name='hdRMat_ProcessID_" + ObjString + "' id='hdRMat_ProcessID_" + ObjString + "' value='' />";
                sHTML += " <input type='hidden' name='hdRMat_ProcessDS_" + ObjString + "' id='hdRMat_ProcessDS_" + ObjString + "' value='' />";
                sHTML += " <input type='button' name='btnRMat_ProcessAddRow_" + ObjString + "' id='btnRMat_ProcessAddRow_" + ObjString + "' onclick=javascript:RMat_Process_HelpSelected(" + Main_iRow + "," + RM_TR_index + ") style='width:0px;height:0px;visibility:hidden'>";

                sHTML += "</td>";
                sHTML += "</tr>";
                sHTML += "</table>";
                break;
            default:
                sHTML = "";
                break;
        } //Switch End


        RM_objCell.innerHTML = sHTML;
        RM_objCell.noWrap = "nowrap";

        

        jsTableSetCellFormat(RM_objCell, "lighter", "xx-small", "left", "top", "");

        jsTableSetCellBorder(RM_objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }
    FillComboFromArray('cboRMat_CUnit_' + ObjString, UnitArray, 'hd_RMat_CUnitID_' + ObjString, "", "");
    RMat_PRLIST_BIND(Main_iRow, RM_TR_index, sRMAT_PRList);
    
}

function RMat_Save(Main_Row) {
    var str = "",sPRList="";
    var RM_TBLObj = GetObjectByID('TBL_RMat_' + Main_Row);
    if (RM_TBLObj == null) { return true; }
    var RM_TR_index = RM_TBLObj.rows.length;
    for (var R = 1; R < RM_TR_index; R++) {
        if (str != "") { str += "|"; }
        str += GetValueByID('chkRMat_Chk_' + Main_Row + '_' + R, 'nchk'); //0
        str += "~" + GetValueByID('hd_RMat_RowID_' + Main_Row + "_" + R); //1
        str += "~" + GetValueByID('hd_RMat_ID_' + Main_Row + "_" + R); //2
        str += "~" + GetValueByID('hd_RMat_IsColor_' + Main_Row + "_" + R); //3
        str += "~" + GetValueByID('hd_RMat_IsWidth_' + Main_Row + "_" + R); //4
        str += "~" + GetValueByID('hd_RMat_ColorID_' + Main_Row + "_" + R); //5
        str += "~" + GetValueByID('txtMat_Width_' + Main_Row + "_" + R); //6
        str += "~" + GetValueByID('cboRMat_CUnit_' + Main_Row + "_" + R, 'vcbo'); //7
        str += "~" + getInteger(GetValueByID('cboRMat_QtyCalType_' + Main_Row + "_" + R, 'vcbo')); //8
        str += "~" + GetValueByID('txtRMat_QtyCalValue_' + Main_Row + "_" + R); //9
        str += "~" + GetValueByID('txtRMat_TQty_' + Main_Row + "_" + R); //10
        str += "~" + GetValueByID('txtRMat_IssueQty_' + Main_Row + "_" + R); //11
        str += "~" + GetValueByID('hd_RMat_IssuePlaceID_' + Main_Row + "_" + R); //12
        str += "~" + GetValueByID('txtRMat_IssueDate_' + Main_Row + "_" + R); ; //13
        sPRList = RMat_PR_Save(Main_Row, R);
        str += "~" + sPRList; //14
    }
    
    SetValueByID('hdRMat_Save_' + Main_Row, '', str);
    return true;
}

//Raw material End





//Raw Material Process
function RMatProcess_ActivityHelp(Main_iRow, RW_iRow) {
    var sHelpNo = '', sSearchOn = '';
    sHelpNo = '228';
    sSearchOn = "numVal3=8";
    jsOpenHelp(sHelpNo, 'hdRMat_ProcessDS_' + Main_iRow + '_' + RW_iRow, 'hdRMat_ProcessID_' + Main_iRow + '_' + RW_iRow, 'btnRMat_ProcessAddRow_' + Main_iRow + '_' + RW_iRow, sSearchOn, -1, 6);
}

function RMat_Process_HelpSelected(Main_iRow, RW_iRow) {
    var sProcessID = GetValueByID('hdRMat_ProcessID_' + Main_iRow + "_" + RW_iRow);
    var sProcessDs = GetValueByID('hdRMat_ProcessDS_' + Main_iRow + "_" + RW_iRow);
    if (IsBlank(sProcessID)) return;
    SetValueByID('hdRMat_ProcessID_' + Main_iRow + "_" + RW_iRow, '', '');
    SetValueByID('hdRMat_ProcessDS_' + Main_iRow + "_" + RW_iRow, '', '');

    arrIDs = sProcessID.split("|");

    var sPR_ID = arrIDs[0];

    var A_TBL_RW_PR = GetObjectByID('TBL_RW_PR_' + Main_iRow + "_" + RW_iRow);
    if (A_TBL_RW_PR == null) return;
    var A_PrTr_index = A_TBL_RW_PR.rows.length;
    for (var V = 0; V < A_PrTr_index; V++) {
        if (GetValueByID('hdRW_PR_ID_' + Main_iRow + "_" + RW_iRow + "_" + V) == sPR_ID) {
            return;
        }
    }
    RMat_PR_AddRow(Main_iRow, RW_iRow, "", sPR_ID, sProcessDs, "", 0, 1, 0,0,0, 1,0);
    Mat_TotalCalculation(Main_iRow); 
}
function RMat_PRLIST_BIND(Main_iRow, RW_iRow, sPRLIST) {
    if (sPRLIST == "") { return; }
    var sMainArray_PR = sPRLIST.split("!");
    if (sMainArray_PR.length < 1) { return; }
    for (var S = 0; S < sMainArray_PR.length; S++) {
        var SubArray_PR = sMainArray_PR[S].split("^");
        if (SubArray_PR.length < 6) { continue; }
        RMat_PR_AddRow(Main_iRow, RW_iRow, SubArray_PR[1], SubArray_PR[2], SubArray_PR[3], SubArray_PR[4], SubArray_PR[5], SubArray_PR[6], SubArray_PR[7], SubArray_PR[8], SubArray_PR[9], 1, SubArray_PR[10]);
    }
   
}
function RMat_PR_AddRow(Main_iRow, RW_iRow, Row_ID, sProcessID, sProcessDescr, sAddOnInfo, iRate, iWastepage, TotalValue, iMPRPRRate, iMPRWastepage, iSelected,FixedPRMasterRate) {
    var TBL_RW_PR, mRow, sHTML, iWidth, sAlign;
    mRow = Main_iRow + '_' + RW_iRow;
    TBL_RW_PR = GetObjectByID('TBL_RW_PR_' + mRow);
    if (TBL_RW_PR == null) return;
    var PrTr_index = TBL_RW_PR.rows.length;
    var IsMRPRefExit = getInteger(GetValueByID('hd_IsMRPRef_' + Main_iRow));
    var objRow = TBL_RW_PR.insertRow(PrTr_index);
    objRow.setAttribute("id", "TR_RW_PR_" + PrTr_index + ""); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (i = 0; i < 4; i++) {
        var objCell = objRow.insertCell(i);
        switch (i) {
            case 0: 	        // Sr. No.		
                sHTML = "&nbsp;<span class='questext2'>" + (PrTr_index + 1) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hdRW_PR_RowID_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_RowID_" + mRow + "_" + PrTr_index + "' value='" + Row_ID + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_ID_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_ID_" + mRow + "_" + PrTr_index + "' value='" + sProcessID + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_Rate_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_Rate_" + mRow + "_" + PrTr_index + "' value='" + iRate + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_Wastage_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_Wastage_" + mRow + "_" + PrTr_index + "' value='" + iWastepage + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_MRPRate_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_MRPRate_" + mRow + "_" + PrTr_index + "' value='" + iMPRPRRate + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_MRPWastage_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_MRPWastage_" + mRow + "_" + PrTr_index + "' value='" + iMPRWastepage + "' />";
                sHTML += "<input type='hidden' name='hdRW_PR_MasterRate_" + mRow + "_" + PrTr_index + "' id='hdRW_PR_MasterRate_" + mRow + "_" + PrTr_index + "' value='" + FixedPRMasterRate + "' />";
                break;
            case 1:
                sHTML = "<input type='checkbox' onclick=javascript:Mat_TotalCalculation(" + Main_iRow + ") id='chkRW_PR_Include_" + mRow + "_" + PrTr_index + "' name='chkRW_PR_Include_" + mRow + "_" + PrTr_index + "' "
                    + " value='1'" + ((iSelected > 0) ? " checked " : "") + "/>";
                break;
            case 2:
                sHTML = "<input type='text' name='txtRW_PR_Name_" + mRow + "_" + PrTr_index + "' id='txtRW_PR_Name_" + mRow + "_" + PrTr_index + "' "
                + " value='" + sProcessDescr + "' " + " "
                + " class='InputNoBorder questext2' readonly" + " style='background-Color: transparent;' /><br/>";





                sHTML += "<input PlaceHolder='Add On' title='Add On Info' type='text' name='txtRW_PR_AddOn_" + mRow + "_" + PrTr_index + "' id='txtRW_PR_AddOn_" + mRow + "_" + PrTr_index + "' "
                + " maxlength='100' value='" + sAddOnInfo + "' "
                + " class='InputBorder questext2' style='text-align:left; background-Color: transparent;' /><br>";

                if (!IsBlank(Row_ID) && IsMRPRefExit<1) {
                    sHTML += "<div id='DivPRMasRate_" + mRow + "_" + PrTr_index + "' name='DivPRMasRate_" + mRow + "_" + PrTr_index + "' style='display:none;text-align:left; background-Color: transparent;height:24px' class='questext2 Bold'>Process Master Rate:" + FixedPRMasterRate + "</div>";
                    sHTML += "<br>";
                }
                sHTML += "<div id='DivPRRate_" + mRow + "_" + PrTr_index + "' name='DivPRRate_" + mRow + "_" + PrTr_index + "' style='display:none;'> MRP Rate:" + iMPRPRRate + "</div>";

                sHTML += "<div id='DivPRWastage_" + mRow + "_" + PrTr_index + "' name='DivPRWastage_" + mRow + "_" + PrTr_index + "' style='display:none;'> MRP Wastage:" + iMPRWastepage + "</div>";

                break;

              
            case 3:
                sHTML = "<table width='100%' cellspacing='0' cellpadding='0' border='0'>";
                sHTML += "<tr>";
                sHTML += "<td>Wastage:</td>";
                sHTML += "<td width='50%'><input title='Wastage in Percent' type='text' id='txtRW_PR_Wastage_" + mRow + "_" + PrTr_index + "' name='txtRW_PR_Wastage_" + mRow + "_" + PrTr_index + "' maxlength=10 value='" + iWastepage + "' class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:55px; text-align:center;background-Color: transparent;' onchange=javascript:Mat_TotalCalculation(" + Main_iRow + ") /></td>";
                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td>Rate:</td>";
                sHTML += "<td width='50%'><input title='Rate' type='text' id='txtRW_PR_Rate_" + mRow + "_" + PrTr_index + "' name='txtRW_PR_Rate_" + mRow + "_" + PrTr_index + "' maxlength=10 value='" + iRate + "' class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:55px; text-align:center;background-Color: transparent;' onchange=javascript:Mat_TotalCalculation(" + Main_iRow + ") /></td>";
                sHTML += "</tr>";

                sHTML += "<tr>";
                sHTML += "<td>Value:</td>";
                sHTML += "<td width='50%'><input  type='text' id='txtRW_PR_Value_" + mRow + "_" + PrTr_index + "' name='txtRW_PR_Value_" + mRow + "_" + PrTr_index + "' maxlength=10 value='" + TotalValue + "' class='InputBorder questext2' onblur='checkMoney(this, 0)' style='width:55px; text-align:center;background-Color: transparent;' readonly /></td>";
                sHTML += "</tr>";
                sHTML += "</table>";
                break;
            default:
                sHTML = "";
                break;
        }
        objCell.innerHTML = sHTML;
        objCell.noWrap = "nowrap";
        iWidth = ((i == 0 || i == 1) ? "1%" : "");
        sAlign = ((i == 0) ? "center" : ((i == 2) ? "left" : ((i == 3) ? "right" : "center")));

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);
        jsTableSetCellBorder(objCell, 0, 0, (PrTr_index > 0 ? 1 : 0), 0);

        objRow.setAttribute("onclick", "RM_PR_SetIndex('" + mRow + "'," + PrTr_index + ");");  	//-- assign listindex --//
        objRow.setAttribute("style", "background-color: transparent;");  	//--BackGround --//
    }

}

function RM_PR_SetIndex(mRow, iNewIndex) {
    var TBL_RMAT = GetObjectByID('TBL_RW_PR_' + mRow);
    if (TBL_RMAT == null) return;
    var RM_TR_Index = TBL_RMAT.rows.length;
    if (iNewIndex > RM_TR_Index) return;
    for (var Row = 0; Row < RM_TR_Index; Row++) {
        var TR = TBL_RMAT.rows[Row];
        if (iNewIndex == Row) {
            TR.className = 'selected';
        }
        else {
            TR.className = 'Normal';
        }

    }
    jsTableSelectRow(TBL_RMAT, iNewIndex, 0, "#E4E7EA");

}
function MatProcess_ShuffleRow(Type, Mat_Row, RMat_Row) {
    var mRow = Mat_Row + '_' + RMat_Row;
    var tblMatProcess = GetObjectByID('TBL_RW_PR_' + mRow);
    if (tblMatProcess == null) return;
    var PrTr_index = tblMatProcess.rows.length;
    var SelectedIndex, MoveIndex;
    for (var P = 0; P < PrTr_index; P++) {
        var PR_TR = tblMatProcess.rows[P];

        if (PR_TR.className == 'selected') {
            SelectedIndex = P;
        }
    }
    if (Type < 0) {
        //Up
        MoveIndex = (SelectedIndex == 0 ? 0 : SelectedIndex - 1);
    }
    else {
        //Down
        MoveIndex = (SelectedIndex < (PrTr_index - 1) ? SelectedIndex + 1 : (PrTr_index - 1));
    }

    MatProcess_SwapRow(mRow, SelectedIndex, MoveIndex);
    RM_PR_SetIndex(mRow, MoveIndex);
}
function MatProcess_SwapRow(TBlString, i, j) {
    SwapValueByID('hdRW_PR_RowID_' + TBlString, '', i, j);
    SwapValueByID('hdRW_PR_ID_' + TBlString, '', i, j);
    SwapValueByID('hdRW_PR_Rate_' + TBlString, '', i, j);
    SwapValueByID('hdProcessRef_' + TBlString, '', i, j);
    SwapValueByID('hdRW_PR_Wastage_' + TBlString, '', i, j);
    SwapValueByID('hdRW_PR_MRPRate_' + TBlString, '', i, j);
    SwapValueByID('hdRW_PR_MRPWastage_' + TBlString, '', i, j);
    SwapValueByID('txtRW_PR_AddOn_' + TBlString, '', i, j);
    SwapValueByID('txtRW_PR_Name_' + TBlString, '', i, j);
    SwapValueByID('txtRW_PR_Wastage_' + TBlString, '', i, j);
    SwapValueByID('txtRW_PR_Rate_' + TBlString, '', i, j);
    SwapValueByID('txtRW_PR_Value_' + TBlString, '', i, j);
    SwapValueByID('chkRW_PR_Include_' + TBlString, 'chk', i, j);

}


function RMat_PR_Save(Main_iRow, RW_iRow) {
    var mRow = Main_iRow + '_' + RW_iRow;
    var TBL_RW_PR = GetObjectByID('TBL_RW_PR_' + mRow);
    if (TBL_RW_PR == null) return '';
    var PrTr_index = TBL_RW_PR.rows.length;
    var P, PRstr = '', strFldSep = "^";

    for (P = 0; P < PrTr_index; P++) {
        PRstr += (IsBlank(PRstr) ? "" : "!") 
            + GetValueByID('chkRW_PR_Include_' + mRow + '_' + P, 'nchk') //0
		    + strFldSep + GetValueByID('hdRW_PR_RowID_' + mRow + '_' + P) //1
		    + strFldSep + GetValueByID('hdRW_PR_ID_' + mRow + '_' + P) //2
		    + strFldSep + GetValueByID('txtRW_PR_AddOn_' + mRow + '_' + P) //3
            + strFldSep + GetValueByID('txtRW_PR_Wastage_' + mRow + '_' + P) //4
            + strFldSep + GetValueByID('txtRW_PR_Rate_' + mRow + '_' + P) //5
            + strFldSep + GetValueByID('txtRW_PR_Value_' + mRow + '_' + P) //6
            + strFldSep + GetValueByID('hdRW_PR_MRPRate_' + mRow + '_' + P) //7
            + strFldSep + GetValueByID('hdRW_PR_MRPWastage_' + mRow + '_' + P); // 8
    }
   
    return PRstr;
}
//Raw Material Process


//Calculation Part
function RMat_PR_Calculation(Mat_Row, RMat_Row) {
    var Mat_OrderQty = getNumeric(GetValueByID('txtMat_OrderQty_' + Mat_Row));
    var RMat_TQty = getNumeric(GetValueByID('txtRMat_TQty_' + Mat_Row + "_" + RMat_Row));
    var Wastage = 0, Rate = 0,TotalValue=0,WasteQty=0,IssueQty=0,CalQty=0,Total_Row=0;
    
    var TBL_RW_PR_C = GetObjectByID('TBL_RW_PR_' + Mat_Row + "_" + RMat_Row);
    if (TBL_RW_PR_C == null) return '';
    var PrTr_index_C = TBL_RW_PR_C.rows.length;

    for (var P_C = 0; P_C < PrTr_index_C; P_C++) {
        if (getInteger(GetValueByID('chkRW_PR_Include_' + Mat_Row + '_' + RMat_Row + '_' + P_C, 'nchk')) == 1) {
          
            Wastage = getNumeric(GetValueByID('txtRW_PR_Wastage_' + Mat_Row + "_" + RMat_Row + "_" + P_C));
            Rate = getNumeric(GetValueByID('txtRW_PR_Rate_' + Mat_Row + "_" + RMat_Row + "_" + P_C));
            Rate = getNumeric(roundfloat(Rate, 2));
            SetValueByID('txtRW_PR_Rate_' + Mat_Row + "_" + RMat_Row + "_" + P_C, '', Rate);
            CalQty = RMat_TQty * Wastage;
            WasteQty += CalQty;
            TotalValue = Mat_OrderQty * Rate;
            TotalValue = roundfloat(TotalValue, 2)
            SetValueByID('txtRW_PR_Value_' + Mat_Row + "_" + RMat_Row + "_" + P_C, '', TotalValue);
            Total_Row += getNumeric(TotalValue);

        }
        
    }
    IssueQty = roundfloat((RMat_TQty + WasteQty),4);
    SetValueByID('txtRMat_IssueQty_' + Mat_Row + "_" + RMat_Row, '', IssueQty);

    return Total_Row;
}
function Mat_TotalCalculation(Mat_Row) {
    SetValueByID('txtMat_OrderQty_' + Mat_Row, '', roundfloat(GetValueByID('txtMat_OrderQty_' + Mat_Row), 4));
    var Mat_OrderQty = getNumeric(GetValueByID('txtMat_OrderQty_' + Mat_Row));
    var RMatCalType = 0, RMatCalType = 0, TQty = 0,Total_PR_Value=0;
    //RMat_Calculation Start
    var RM_TBLObj_C = GetObjectByID('TBL_RMat_' + Mat_Row);
    if (RM_TBLObj_C == null) { return true; }
    var RM_TR_index_C = RM_TBLObj_C.rows.length;
    for (var R_C = 1; R_C < RM_TR_index_C; R_C++) {
        if (getInteger(GetValueByID('chkRMat_Chk_' + Mat_Row + '_' + R_C, 'nchk')) == 1) {
            SetValueByID('txtRMat_QtyCalValue_' + Mat_Row + "_" + R_C, '', roundfloat(GetValueByID('txtRMat_QtyCalValue_' + Mat_Row + "_" + R_C), 4));
            RMatCalType = getInteger(GetValueByID('cboRMat_QtyCalType_' + Mat_Row + "_" + R_C, 'vcbo'));
            RMatCalValue = getNumeric(GetValueByID('txtRMat_QtyCalValue_' + Mat_Row + "_" + R_C));
            if (RMatCalType > 0) { TQty = getNumeric(Mat_OrderQty * RMatCalValue / 100); }
            else { TQty = Mat_OrderQty * RMatCalValue; }
            TQty = roundfloat(TQty,4);
            SetValueByID('txtRMat_TQty_' + Mat_Row + "_" + R_C, '', TQty);
            Total_PR_Value += getNumeric(RMat_PR_Calculation(Mat_Row, R_C));

        }
    }
    //RMat_Calculation Start
    Total_PR_Value = roundfloat(Total_PR_Value,2);
    SetValueByID('txtMat_TotalValue_' + Mat_Row, '', Total_PR_Value);

    CalculateGoodsValue_11();
    CommonCalculation(SectionTbl);
    
}
//Calculation Part 


//MRP Help Selected
function MultipleMRPHelpSelected(VPOTypeID,MRPID) {
    var ReturnValue = VPOEntry.GetMRPRef_11(MRPID).value;
    arrIDs = ReturnValue.split('[!!]');
    if (arrIDs.length < 11) { return; }

    var Mat_ID = arrIDs[0];
    var Mat_Name = arrIDs[1];
    var Mat_No = arrIDs[2];
    var Cat_ID = arrIDs[3];
    var Cat_Name = arrIDs[4];

    var IsColor = arrIDs[5];
    var IsWidth = arrIDs[6];

    var ColorID = arrIDs[7];
    var ColorDS = arrIDs[8];
    var Mat_width = arrIDs[9];


    var CUnitID = arrIDs[10];
    var PurchUnitID = arrIDs[11];

    var OrderQty = arrIDs[12];
    var RWString = arrIDs[13];
    var sMRPRef = arrIDs[14];

    var TR_index = VPOTypeTbl_Obj.rows.length;
    for (var i = 0; i < TR_index; i++) {
        var sMat_ID = "", ColorApp = 0, Color_Ex = '';
        sMat_ID = GetValueByID('hd_Mat_ID_' + i);
        ColorApp = GetValueByID('hd_Mat_IsColor_' + i);
        Color_Ex = GetValueByID('hd_Mat_ColorID_' + i);
        if (getInteger(IsColor) > 0) {

            if (sMat_ID.trim() == Mat_ID && Color_Ex == ColorID) {
                VPO_UpdateMaterial_11(i, OrderQty, sMRPRef);
                return;
            }
        }
        else {
            if (sMat_ID.trim() == Mat_ID) {
                VPO_UpdateMaterial_11(i, OrderQty, sMRPRef);
                return;
            }
        }       
    }

    VPO_AddMaterial_11("", Mat_ID, Mat_No, Mat_Name, Cat_ID, Cat_Name, "", CUnitID, PurchUnitID, IsColor, IsWidth, ColorID, ColorDS, Mat_width, OrderQty, 0, "", "", "", 0, "", 0, RWString, 1, sMRPRef, 1);
}
function VPO_UpdateMaterial_11(iRow, OrderQty, sMRPRef) {
    SetValueByID('txtMat_OrderQty_' + iRow, '', getNumeric(GetValueByID('txtMat_OrderQty_' + iRow)) + getNumeric(OrderQty));
    MRPRef_Bind(iRow, sMRPRef);
    Mat_TotalCalculation(iRow );
}
//function Map_RM(iRow, RWString) {d
//    var arrIDs;
//    var RM_TBLObj = GetObjectByID('TBL_RMat_' + iRow);
//    if (RM_TBLObj == null) { return false; }
//     
//    if (RWString == "") { return false; }
//    arrIDs = RWString.split('|');
//    if (arrIDs.length < 1) { return false; }

//    // if no. of raw material not match then return false
//    var RM_TR_index = RM_TBLObj.rows.length;
//    if (RM_TR_index != arrIDs.length) { return false; }


//}

function MRPHelpSelected(VPOTypeID) {
    var MRPID = GetValueByID('hdMRPRefID');
    var MRPDS = GetValueByID('hdMRPRefStr');
   // var ReturnValue = VPOEntry.GetMRPRef_11(MRPID).value;
    var MainArray = MRPID.split('|');
    for (var r = 0; r < MainArray.length; r++) {
        var MRP_ID = MainArray[r];
        if (MRP_ID == '' || MRP_ID == "") {break; }
        MultipleMRPHelpSelected(VPOTypeID, MRP_ID);
    }
//    arrIDs = ReturnValue.split('[!!]');
//    if (arrIDs.length < 11) { return; }

//    var Mat_ID = arrIDs[0];
//    var Mat_Name = arrIDs[1];
//    var Mat_No = arrIDs[2];
//    var Cat_ID = arrIDs[3];
//    var Cat_Name = arrIDs[4];

//    var IsColor = arrIDs[5];
//    var IsWidth = arrIDs[6];
//   
//    var ColorID = arrIDs[7];
//    var ColorDS = arrIDs[8];
//    var Mat_width = arrIDs[9];
// 

//    var CUnitID = arrIDs[10];
//    var PurchUnitID = arrIDs[11];

//    var OrderQty = arrIDs[12];
//    var RWString = arrIDs[13];
//    var sMRPRef = arrIDs[14];
//  
//    var TR_index = VPOTypeTbl_Obj.rows.length;
//    for (var i = 0; i < TR_index; i++) {
//        var sMat_ID = "", ColorApp = 0;
//        sMat_ID = GetValueByID('hd_Mat_ID_' + i);
//        ColorApp = GetValueByID('hd_Mat_IsColor_' + i);
//        if (sMat_ID.trim() == Mat_ID && ColorApp == IsColor) {
//            return;
//        }
//    }

    //VPO_AddMaterial_11("", Mat_ID, Mat_No, Mat_Name, Cat_ID, Cat_Name,"", CUnitID, PurchUnitID, IsColor, IsWidth, ColorID, ColorDS, Mat_width, OrderQty, 0, "", "", "",0,"",0, RWString, 1,sMRPRef, 1);
    SetValueByID('hdMRPRefID', '', ''); SetValueByID('hdMRPRefStr', '', '');

}



function MRPRef_Bind(Main_iRow, MRPString) {
    if (MRPString == "") { return; }
    var MRP_MArray = MRPString.split('|');
    if (MRP_MArray.length < 1) { return; }
    for (var U = 0; U < MRP_MArray.length; U++) {
        if (MRP_MArray[U] == "") { continue; }
        var SMRPSubArray = MRP_MArray[U].split('~');
        if (SMRPSubArray.length < 4) { continue; }
        MRPRef_AddRow(Main_iRow, SMRPSubArray[0], SMRPSubArray[1], SMRPSubArray[2], SMRPSubArray[3], SMRPSubArray[4], SMRPSubArray[5], 1, SMRPSubArray[6]);
    }
   
}

function MRPRef_AddRow(Main_iRow, MRPRow_ID, CSRow_ID, MRPNO, AddOn, Qty, sPOItemDtlID, iSelected, sRefOrderQty) {
    var TBL_MRP, sHTML_M="";
    TBL_MRP = GetObjectByID('TBL_MRPREF_' + Main_iRow);
    if (TBL_MRP == null) return;
    var MRP_index = TBL_MRP.rows.length;
    var MRP_objRow = TBL_MRP.insertRow(MRP_index);
    //MRP_objRow.setAttribute("height", "22"); 
    MRP_objRow.style.backgroundColor = "lightgray";
    //MRP_objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (var MRPRef = 0; MRPRef < 4; MRPRef++) {
        var MRP_objCell = MRP_objRow.insertCell(MRPRef);
        switch (MRPRef) {
            case 0:
                sHTML_M = "<td valign='top' class='questext2 BorderTop'>" + (MRP_index + 1) + ".</td>";
                sHTML_M = "<input type='hidden' name='hdMRP_RowID_" + Main_iRow + "_" + MRP_index + "' id='hdMRP_RowID_" + Main_iRow + "_" + MRP_index + "' value='" + MRPRow_ID + "' />";
                sHTML_M += "<input type='hidden' name='hdMRP_CSRowID_" + Main_iRow + "_" + MRP_index + "' id='hdMRP_CSRowID_" + Main_iRow + "_" + MRP_index + "' value='" + CSRow_ID + "' />";
                sHTML_M += "<input type='hidden' name='hdMRP_MRPNo_" + Main_iRow + "_" + MRP_index + "' id='hdMRP_MRPNo_" + Main_iRow + "_" + MRP_index + "' value='" + MRPNO + "' />";
                sHTML_M += "<input type='hidden' name='hdMRP_MRPQty_" + Main_iRow + "_" + MRP_index + "' id='hdMRP_MRPQty_" + Main_iRow + "_" + MRP_index + "' value='" + Qty + "' />";
                sHTML_M += "<input type='hidden' name='hdMRP_MRPRefQty_" + Main_iRow + "_" + MRP_index + "' id='hdMRP_MRPRefQty_" + Main_iRow + "_" + MRP_index + "' value='" + sRefOrderQty + "' />";
                
                //                sHTML_M += "<table width='100%' cellspacing='0' cellpadding='0' border='0'>";
                //                sHTML_M += "<tr ><td class='question2 BorderTop BorderLeft BorderRight' align='center'>MRP No</td><tr>";
                //                sHTML_M += "<tr height='22'><td class='questions BorderLeft BorderRight' align='center'>";
                //                sHTML_M += "<a class='questions SmallCaps Bold'  name='aMRPNo_" + Main_iRow + "_" + MRP_index + "' id='aMRPNo_" + Main_iRow + "_" + MRP_index + "' href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',1,'" + MRPNO + "')  >" + MRPNO + "</a>";
                //                sHTML_M += "</td><tr>";
                //                sHTML_M += "<tr><td class='question2 BorderTop BorderLeft BorderRight' align='center'>Qty</td><tr>";
                //                sHTML_M += "<tr height='22'><td class='questions BorderBottom BorderLeft BorderRight' align='center'>";
                //                sHTML_M += "<a class='questions Bold SmallCaps'  name='aMRPQty_" + Main_iRow + "_" + MRP_index + "' id='aMRPQty_" + Main_iRow + "_" + MRP_index + "'   >" + Qty + "</a>";
                //                sHTML_M += "</td><tr>";
                //                sHTML_M += "</table>";
                break;
            case 1:
                sHTML_M = "<input onclick=javascript:MRPRefQtyCalculation_11(" + Main_iRow + "," + MRP_index + ")  id='chk_MRPRef_" + Main_iRow + "_" + MRP_index + "' name='chk_MRPRef_" + Main_iRow + "_" + MRP_index + "' value='" + iSelected + "' checked type='checkbox' />";
                break;
            case 2:
                sHTML_M = "<a class='questions SmallCaps' name='aMRPNo_" + Main_iRow + "_" + MRP_index + "' id='aMRPNo_" + Main_iRow + "_" + MRP_index + "' href=javascript:jsCallMasterForm('MRP','302031000','" + sPOItemDtlID + "',1,'" + MRPNO + "')  >" + MRPNO + "</a>&nbsp;&nbsp;";
                break;
            case 3:
                sHTML_M = "MRP Qty<input class='InputNoBorder questext2' type='text' value='" + getNumeric(Qty) + "' style='width:60px; text-align:center;background-Color: transparent;' readonly name='aMRPQty_" + Main_iRow + "_" + MRP_index + "' id='aMRPQty_" + Main_iRow + "_" + MRP_index + "' /><br>";
                sHTML_M += "Ref Qty<input class='InputBorder questext2' type='text' value='" + getNumeric(sRefOrderQty) + "' style='width:60px; text-align:center;background-Color: transparent;'  id='txtARefQty_" + Main_iRow + "_" + MRP_index + "' name='txtARefQty_" + Main_iRow + "_" + MRP_index + "' onchange=javascript:MRPRefQtyCalculation_11(" + Main_iRow + "," + MRP_index + ") /><br>";
                //sHTML += "Rate<input class='InputNoBorder questext2' type='text' value='" + getNumeric(sMRPRate) + "' style='width:60px; text-align:center;background-Color: transparent;margin-top:2px;' readonly  id='txtMRPRefRate_" + RowID + "_" + Tbl_Index + "' name='txtMRPRefRate_" + RowID + "_" + Tbl_Index + "' />";
                break;
            default:
                break;
        }

        MRP_objCell.innerHTML = sHTML_M;
        MRP_objCell.noWrap = "nowrap";
        //jsTableSetCellFormat(MRP_objCell, "lighter", "xx-small", "", "top", "");

        jsTableSetCellFormat(MRP_objCell, "", "questext2", ((i == 3) ? "right" : "left"), "top", "");
        jsTableSetCellBorder(MRP_objCell, 0, 0, 1, 0);
      //  jsTableSetCellBorder(MRP_objCell, 1, 1, 1, 1);
    }
}

function MRPRefQtyCalculation_11(RowID, MRPRowIndex) {
    var TMRPQTY = getNumeric(GetValueByID('aMRPQty_' + RowID + '_' + MRPRowIndex));
    var TRefQTY = getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + MRPRowIndex));

    // following validation commented by Mohit on 05 Dec 2015 on request of Toram - (allow user to enter ref qty. more than MRP Qty)
//    // validate MRP Ref qty.
//    if (TMRPQTY < TRefQTY) {
//        alert('MRP Ref Qty could not be greater than MRP Qty!');
//        SetValueByID('txtARefQty_' + RowID + '_' + MRPRowIndex, '', getNumeric(GetValueByID('hdMRP_MRPRefQty_' + RowID + '_' + MRPRowIndex)));
//        return false;
//    }
    SetValueByID('hdMRP_MRPRefQty_' + RowID + '_' + MRPRowIndex, '', getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + MRPRowIndex)));

    var TotalRefQty = 0, Valid = 0;
    var VPO_MRPTBL = GetObjectByID('TBL_MRPREF_' + RowID);
    if (VPO_MRPTBL == null) { return false; }
    var TotalOrderedQty = getNumeric(GetValueByID('hdMatOQty_' + RowID));
    var MRP_TRIndex = VPO_MRPTBL.rows.length;

    for (var R = 0; R < MRP_TRIndex; R++) {
        var TRefQTY = getNumeric(GetValueByID('txtARefQty_' + RowID + '_' + R));
        if (getInteger(GetValueByID('chk_MRPRef_' + RowID + '_' + R, 'nchk')) > 0) {
            TotalRefQty += TRefQTY
        }
    }
    SetValueByID('txtMat_OrderQty_' + RowID, '', TotalRefQty);
    Mat_TotalCalculation(RowID);
}

function MRPRef_Save(Main_iRow) {
    var TBL_MRP = GetObjectByID('TBL_MRPREF_' + Main_iRow);
    if (TBL_MRP == null) return '';
    var MRP_index = TBL_MRP.rows.length;
    var MRPSTr = '', strMRpSep = "^";

    for (var MRP = 0; MRP < MRP_index; MRP++) {
        MRPSTr += (IsBlank(MRPSTr) ? "" : "!")
            //+ "1" //0
            + GetValueByID('chk_MRPRef_' + Main_iRow + '_' + MRP, 'nchk') //0
		    + strMRpSep + GetValueByID('hdMRP_RowID_' + Main_iRow + '_' + MRP) //1
		    + strMRpSep + GetValueByID('hdMRP_CSRowID_' + Main_iRow + '_' + MRP) //2
		    + strMRpSep + GetValueByID('hdMRP_MRPNo_' + Main_iRow + '_' + MRP) //3
            + strMRpSep + GetValueByID('hdMRP_MRPQty_' + Main_iRow + '_' + MRP)  //4
            + strMRpSep + GetValueByID('txtARefQty_' + Main_iRow + '_' + MRP);  //5
    }
   
    return MRPSTr;
}
//MRP Help Selected

function PreviousProcessStock(MainRow, TR_Index) {
    var RMatID = GetValueByID('hd_RMat_ID_' + MainRow + "_" + TR_Index);
    var STOREID = GetValueByID('hd_RMat_IssuePlaceID_' + MainRow + "_" + TR_Index);
    var CompanyID = GetValueByID('hdCompanyID');
    var IsColor = getInteger(GetValueByID('hd_RMat_IsColor_' + MainRow + "_" + TR_Index));
    var IsWidth = getInteger(GetValueByID('hd_RMat_IsWidth_' + MainRow + "_" + TR_Index));
    var WidthDS = GetValueByID('txtMat_Width_' + MainRow + "_" + TR_Index);
    var ColorID = GetValueByID('hd_RMat_ColorID_' + MainRow + "_" + TR_Index);
    if (IsColor < 1) { ColorID = ""; }
    if (IsWidth < 1) {WidthDS = ""; }
    jsC1Window_Show(jRootPath + '/Inventory/Vendor PO/PreviousStock.aspx?HelpType=VPOPR&OptionID=302044000&RMATID=' + RMatID + '&COLORID=' + ColorID + '&SIZEID=' + WidthDS + '&COMPANYID=' + CompanyID + '&STOREID=' + STOREID + '', 'Previous Process Stock', 1, false, false, 720, 350);
}

function Mat_GSMApplicable(TRIndex) {
    var oObj = GetObjectByID('txtMat_GSM_' + TRIndex);
    if (getInteger(GetValueByID('chkMat_GSMChk_' + TRIndex, 'nchk')) == 1) {
        oObj.disabled = false;
        oObj.readOnly = false;
        //oObj.style.color = "white";
    }
    else {
        oObj.disabled = true;
        oObj.readOnly = true;
        //oObj.style.color = "Gray";
        SetValueByID('txtMat_GSM_' + TRIndex, '', '');
    }
}