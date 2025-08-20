/*::::::::::::::::::::::::::::::::::::::::::::::::VPO Item Entry.Aspx Start:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/

//Material Help==================================> Based On VPOTypeID---By Deepak
function OpenMaterialHelp(OptionID,txtText, txtID, sItemTypeID, sItemCatgID) {
    var sURL, sParam, sSearchOn;
    sParam = "OptionID=" + OptionID + "&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=&ItemCatgID=&intmode=2&NAVMode=6";
    OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
}
//Material Help==================================> Based On VPOTypeID---By Deepak


function UnitConversion(Type) {

    if (IsBlank(document.Form1.hdMaterialID_O.value)) {
        SetValueByID('hdCosumQty', '', '');
        SetValueByID('txtOrderQty', '', '');
        alert("Please select at least one Material!")
        return false;
    }
    var PUnit = "", CUnit = "", CQTY = 0, PQTY = 0, sConstr = "",numval=0,ConsumQTY=0;
    var UnitArray = new Array();
    PUnit = GetValueByID('hdPurchaseUnitID');
    CUnit = GetValueByID('hdUnitID');
    PQTY = getNumeric(GetValueByID('txtOrderQty'));
    CQTY = getNumeric(GetValueByID('hdCosumQty'));

    if (PUnit == CUnit) {
        if (Type == 0) {
            SetValueByID('hdCosumQty', '', PQTY);
        }
        else {
            SetValueByID('txtOrderQty', '', PQTY);
        }

    }
    else {
        sConstr = VPOItemEntry.GetUnitConversion(PUnit, CUnit).value;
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
                    SetValueByID('hdCosumQty', '', ConsumQTY);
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
                    SetValueByID('txtOrderQty', '', ConsumQTY);
                }
                //Main Method

            }

            document.getElementById("UnitAnchor").href = "#";
            document.getElementById("UnitImg").src = "../../sysImages/accept.gif";
            document.getElementById("UnitImg").title = "";
        }
        else {
            if (Type == 0) {
                SetValueByID('hdCosumQty', '', ConsumQTY);
            }
            else {
                SetValueByID('txtOrderQty', '', ConsumQTY);
            }

            SetValueByID('hdCosumQty', '', '');
            document.getElementById("UnitAnchor").href = "javascript:jsCallMasterForm('UNIT_CONVER','301095000','50')";
            document.getElementById("UnitImg").src = "../../sysImages/Inactive.gif";
            document.getElementById("UnitImg").title = "Add new Unit Conversion";
        }


    }
    

    CalAmount()
}




//Calculate Total Amount In Supplier PO===========> Based On VPOTypeID---By Deepak
function CalAmount() {
    if (IsBlank(document.Form1.hdMaterialID_O.value)) {
        SetValueByID('hdCosumQty', '', '');
        SetValueByID('txtOrderQty', '', '');
        SetValueByID('hdPrice', '', '');
        alert("Please select at least one Material!")
        return false;
    }

    document.Form1.txtOrderQty.value = getNumeric(document.Form1.txtOrderQty.value);
    document.Form1.hdPrice.value = getNumeric(document.Form1.hdPrice.value);
    document.Form1.hdTAmt.value = roundfloat(getNumeric(document.Form1.txtOrderQty.value) * getNumeric(document.Form1.hdPrice.value), 2);
    return true;
}
//Calculate Total Amount In Supplier PO===========> Based On VPOTypeID---By Deepak

//Check Issue Qty Total Amount In Process PO======> Based On VPOTypeID---By Deepak
function CalIssueQty() {

    document.Form1.hdIssueQty.value = getNumeric(document.Form1.hdIssueQty.value);
    document.Form1.hdIssueQty_M.value = getNumeric(document.Form1.hdIssueQty_M.value);
}
//Check Issue Qty Total Amount In Process PO======> Based On VPOTypeID---By Deepak


//Validation On Add and Submit====================> Based On VPOTypeID---By Deepak
     function Valid_common() {
         if (IsBlank(document.Form1.hdMaterialID_O.value)) {
             alert("Please select at least one Material!")
             return false;

         }

         if (getNumeric(document.Form1.hdColor.value) > 0) {

             if (IsBlank(document.Form1.hdColorID.value)) {
                 alert("Please select at least applicable Color!")
                 return false;
             }
         }


         if (getNumeric(document.Form1.hdsize.value) > 0) {

             if (IsBlank(document.Form1.hdSizeID.value)) {
                 alert("Please select at least applicable Size!")
                 return false;
             }
         }

         return true;
     }


     function valid_01() {


         if (getNumeric(document.Form1.txtOrderQty.value) <= 0) {
             alert("Please Enter Order Quantity!")
             return false;

         }

         if (getNumeric(document.Form1.hdPrice.value) <= 0) {
             alert("Please Enter Price!")
             return false;

         }

         CalAmount();
         VPOMRP_Save();
         return true;
     }

     function valid_11() {
         if (getNumeric(document.Form1.hdIssueQty.value) <= 0) {
             alert("Please Enter Ordered Quantity!")
             return false;
         }
         if (IsBlank(document.Form1.hdMaterialID.value)) {
             alert("Please select Issue Material!")
             return false;

         }

         if (getNumeric(document.Form1.hdIssueQty_M.value) <= 0) {
             alert("Please Enter Issued Quantity!")
             return false;
         }
         CalIssueQty();
         MaterialProcess_Save();
         VPOMRP_Save();
         return true;
     }

     function valid_31_36() {
         if (getNumeric(document.Form1.hdIssueQty.value) <= 0) {
             alert("Please Enter Ordered Quantity!")
             return false;
         }

         if (IsBlank(document.Form1.hdMaterialID.value)) {
             alert("Please select Issue Material!")
             return false;

         }

         if (getNumeric(document.Form1.hdIssueQty_M.value) <= 0) {
             alert("Please Enter Issued Quantity!")
             return false;
         }

         CalIssueQty();
         return true;
     }
//Validation On Add and Submit====================> Based On VPOTypeID---By Deepak



//Drop Down Selection ============================> Based On VPOTypeID---By Deepak
function combosetbyvalue(s, v) {
    for (var i = 0; i < s.options.length; i++) {
        if (s.options[i].value == v) {
            s.options[i].selected = true;
            return;
        }
    }
}
//Drop Down Selection ============================> Based On VPOTypeID---By Deepak


//On Item Selection Supplier And Process==========> Based On VPOTypeID---By Deepak
function ItemSelected(obj) {

    if (IsBlank(document.Form1.hdMaterialID_O2.value)) return;

    arrIDs = document.Form1.hdMaterialID_O2.value.split('|');
    document.Form1.hdMaterialID_O.value = arrIDs[0];
    document.Form1.hdMaterialID_O2.value = '';
    switch (obj) {
        case 1:
            LoadMtrDtl_01();
            break;
        case 11:
            LoadMtrDtl_11();
            break;
        default:
            break;
    }
}
//
function LoadMtrDtl_11() {
    var jItemString = "", jItemRef;
    jItemRef = document.Form1.hdMaterialID_O.value;
    jItemString = VPOItemEntry.GetMaterialDetail(jItemRef).value;
    arrIDs = jItemString.split('|');
    document.Form1.hdItemcatID.value = arrIDs[1];
    document.Form1.hdItemcat.value = arrIDs[2];
    if (arrIDs.length > 3) {
        var cbount = document.Form1.cboUnit;
        document.Form1.hdUnitID.value = arrIDs[4];
        combosetbyvalue(cbount, arrIDs[4]);
    }
    SetAttributeByID('trCUnit', 'html', 'visibility', 'visible');
    SetAttributeByID('trstore', 'html', 'visibility', 'visible');
    SetAttributeByID('trIDate', 'html', 'visibility', 'visible');
    SetAttributeByID('trRQty', 'html', 'visibility', 'visible');
    SetAttributeByID('trColor', 'html', 'visibility', 'visible');
    SetAttributeByID('trSize', 'html', 'visibility', 'visible');
    SetAttributeByID('exHdrProcessList', 'html', 'display', 'block');
    SetAttributeByID('MaterialDtl', 'html', 'display', 'block');
    SetAttributeByID('exVPOMRPRefTable', 'html', 'display', 'block');

    if (arrIDs.length > 4) {

        document.Form1.hdColor.value = arrIDs[5];
        if (arrIDs[5] == '1') {
            SetAttributeByID('ImgColor', 'html', 'visibility', 'visible');
            document.Form1.hdColortxt.value = '';
        }
        else {
            document.Form1.hdColor.value = '0';
            document.Form1.hdColortxt.value = 'Not Applicable';
        }

    }
    if (arrIDs.length > 5) {
        document.Form1.hdsize.value = arrIDs[6];
        if (arrIDs[6] == '1') {
            document.Form1.hdSizetxt.className = 'questext InputBorder';
            document.Form1.hdSizetxt.readOnly = false;
            document.Form1.hdSizetxt.value = '';
        }
        else {
            document.Form1.hdSizetxt.className = 'questext InputNoBorder';
            document.Form1.hdsize.value = '0';
            document.Form1.hdSizetxt.value = 'Not Applicable';
            document.Form1.hdSizetxt.readOnly = true;
        }
    }

    document.Form1.hdStore.value = '';
    document.Form1.hdStoreID.value = '';
    document.Form1.hdIssueQty.value = '';
    var BM = arrIDs[8];
}

//For Supplier PO
function LoadMtrDtl_01() {
    var jItemString = "", jItemRef;
    jItemRef = document.Form1.hdMaterialID_O.value;
    jItemString = VPOItemEntry.GetMaterialDetail(jItemRef).value;
    arrIDs = jItemString.split('|');

    document.Form1.hdItemcatID.value = arrIDs[1];
    document.Form1.hdItemcat.value = arrIDs[2];

    if (arrIDs.length > 2) {
        var cbount = document.Form1.cboUnit;
        document.Form1.hdUnitID.value = arrIDs[3];
        combosetbyvalue(cbount, arrIDs[3]);
    }

    if (arrIDs.length > 3) {

        var Pcbount = document.Form1.cboPurchaseUnit;
        document.Form1.hdPurchaseUnitID.value = arrIDs[4];

        if (arrIDs[4] == '') {
            combosetbyvalue(Pcbount, arrIDs[3]);
        }
        else {
            combosetbyvalue(Pcbount, arrIDs[4]);
        }


    }

    if (arrIDs.length > 8) {
        document.Form1.hdPrice.value = arrIDs[9];
    }
    SetValueByID('hdCosumQty', '', "");
    SetValueByID('txtOrderQty', '', "");
    SetValueByID('hdTAmt', '', "");
    SetValueByID('hdPrice', '', "");
    SetAttributeByID('trCUnit', 'html', 'visibility', 'visible');
    SetAttributeByID('trPUnit', 'html', 'visibility', 'visible');
    SetAttributeByID('trQtyPSet', 'html', 'visibility', 'visible');
    SetAttributeByID('trOQty', 'html', 'visibility', 'visible');
    SetAttributeByID('trTAmount', 'html', 'visibility', 'visible');
    SetAttributeByID('trRemark', 'html', 'visibility', 'visible');
    SetAttributeByID('trColor', 'html', 'visibility', 'visible');
    SetAttributeByID('trSize', 'html', 'visibility', 'visible');
    SetAttributeByID('exVPOMRPRefTable', 'html', 'display', 'block');
    if (arrIDs.length > 4) {

        document.Form1.hdColor.value = arrIDs[5];
        if (arrIDs[5] == '1') {
            SetAttributeByID('ImgColor', 'html', 'visibility', 'visible');
            document.Form1.hdColortxt.value = '';
        }
        else {
            document.Form1.hdsize.value = '0';
            document.Form1.hdColortxt.value = 'Not Applicable';


        }

    }
    if (arrIDs.length > 5) {
        document.Form1.hdsize.value = arrIDs[6];
        if (arrIDs[6] == '1') {
            document.Form1.hdSizetxt.value = '';


        }
        else {

            document.Form1.hdsize.value = '0';
            document.Form1.hdSizetxt.value = 'Not Applicable';

        }
    }
}
//On Item Selection Supplier And Process==========> Based On VPOTypeID---By Deepak


//On Raw Material Selection Supplier And Process==> Based On VPOTypeID---By Deepak
function LoadMtrDtl(obj) {

    if (IsBlank(document.Form1.hdMaterialID2.value)) return;
    document.Form1.hdMaterialID.value = '';
    strItemDs = document.Form1.hdMaterialID2.value;
    arrIDs = strItemDs.split('|');
    document.Form1.hdMaterialID.value = arrIDs[0];

    var jItemString = "", jItemRef;
    jItemRef = document.Form1.hdMaterialID.value;

    jItemString = VPOItemEntry.GetMaterialDetail(jItemRef).value;
    arrIDs = jItemString.split('|');
    document.Form1.hdCatMaterialID.value = arrIDs[1];
    document.Form1.hdCatMaterial.value = arrIDs[2];
    document.Form1.hdPlacetxtIssueMaterial.value = '';
    document.Form1.hdPlaceIDIssueMaterial.value = '';

    if (arrIDs.length > 3) {
        var cbount_M = document.Form1.cboUnit_M;
        document.Form1.hdUnitID_M.value = arrIDs[4];
        combosetbyvalue(cbount_M, arrIDs[4]);
    }

    if (arrIDs.length > 4) {

        document.Form1.hdColorMaterial.value = arrIDs[5];
        if (arrIDs[5] == '1') {
            SetAttributeByID('ImgColorMaterial', 'html', 'visibility', 'visible');
            document.Form1.hdColortxtMaterial1.value = '';
        }
        else {
            document.Form1.hdColorMaterial.value = '0';
            document.Form1.hdColortxtMaterial1.value = 'Not Applicable';
            SetAttributeByID('ImgColorMaterial', 'html', 'visibility', 'hidden');

        }

    }
    if (arrIDs.length > 5) {
        document.Form1.hdsizeMaterial.value = arrIDs[6];

        if (arrIDs[6] == '1') {
            document.Form1.hdSizetxt_M.value = '';
            document.Form1.hdSizetxt_M.className = 'questext InputBorder';
            document.Form1.hdSizetxt_M.readOnly = false;
        }
        else {

            document.Form1.hdsizeMaterial.value = '0';
            document.Form1.hdSizetxt_M.value = 'Not Applicable';

            document.Form1.hdSizetxt_M.className = 'questext InputNoBorder';
            document.Form1.hdSizetxt_M.readOnly = true;

        }
    }

    var BM = arrIDs[8];



}
//On Raw Material Selection Supplier And Process==> Based On VPOTypeID---By Deepak



/*::::::::::::::::::::::::::::::::::::::::::::::::VPO Item Entry.Aspx End:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/

