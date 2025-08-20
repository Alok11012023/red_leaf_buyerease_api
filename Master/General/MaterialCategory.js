//--------------------- Material Category ------------------------------------
function checkMaterialComponent(iRow, iMode) {
    if (iMode < 1) return;

    if (getNumeric(GetValueByID('hdMaterialCategory_Items_' + iRow)) < 1) {
        if (!IsBlank(GetValueByID('txtMaterialCategory_Level_' + iRow))) {
            SetAttributeByID('chkMaterialCategory_Group_' + iRow, '', 'disabled', false);
        }
        else {
            SetAttributeByID('chkMaterialCategory_Group_' + iRow, '', 'disabled', true);
        }
    }
    else {
        if (IsBlank(GetValueByID('txtMaterialCategory_Level_' + iRow)))
            SetValueByID('txtMaterialCategory_Level_' + iRow, '', GetValueByID('txtMaterialCategory_Level2_' + iRow)); 
    }
}

function checkFabMaterialComponent(iRow, iMode) {
    if (iMode < 1) return;
    var sVal = GetValueByID('txtFabMaterialCategory_Level_' + iRow);
    if (getNumeric(GetValueByID('hdFabMaterialCategory_InspectionCount_' + iRow)) < 1) {
        SetAttributeByID('rdFabMaterialCategory_DataType_' + iRow + '_0', '', 'disabled', IsBlank(sVal));
        SetAttributeByID('rdFabMaterialCategory_DataType_' + iRow + '_1', '', 'disabled', IsBlank(sVal));
        SetAttributeByID('ancFabMaterialCategory_DataType_' + iRow + '_0', '', 'disabled', IsBlank(sVal));
        SetAttributeByID('ancFabMaterialCategory_DataType_' + iRow + '_1', '', 'disabled', IsBlank(sVal));
        SetAttributeByID('chkFabMaterialCategory_Total_' + iRow, '', 'disabled', IsBlank(sVal));
    }
    else {
        if (IsBlank(sVal))
            SetValueByID('txtFabMaterialCategory_Level_' + iRow, '', GetValueByID('txtFabMaterialCategory_Level2_' + iRow));
    }
}

function SaveMaterialComponent() {
    var sSaveStr = '', sFieldType = '', sShowTotal = '', sSep = '|~!';
    if (IsBlank(GetValueByID('txtMaterialCategory_Level_1'))) {
        alert("At least one Component needs to be specified!");
        GetObjectByID('txtMaterialCategory_Level_1').focus();
        return false;
    }
    if (GetValueByID('chkMaterialCategory_Group_1', 'chk') != true) {
        alert("At least one Component needs to be Checked!");
        GetObjectByID('chkMaterialCategory_Group_1', 'chk').focus();
        return false;
    }

//    if (IsBlank(GetValueByID('txtFabMaterialCategory_Level_1'))) {
//        alert("At least one Component needs to be specified!");
//        SetAttributeByID('txtFabMaterialCategory_Level_1', '', 'focus', '');
//        return false;
//    }
    var i;
    for (i = 1; i <= 50; i++) {
        sSaveStr += ((sSaveStr != '') ? sSep : '')
            + GetValueByID('txtMaterialCategory_Level_' + (i))
            + "!~|" + ((!GetAttributeByID('chkMaterialCategory_Group_' + (i), '', 'disabled') && GetValueByID('chkMaterialCategory_Group_' + (i), 'chk')) ? "1" : "0");

    }

    for (i = 1; i <= 10; i++) {
        sSaveStr += sSep + GetValueByID('txtFabMaterialCategory_Level_' + (i));
        if (getInteger(GetValueByID('hdFabMaterialCategory_DataType_' + (i))) > 0) {
            sFieldType += "N";  sShowTotal += GetValueByID('chkFabMaterialCategory_Total_' + (i), 'nchk');
        }
        else {
            sFieldType += "C";  sShowTotal += "0";
        }
    }
    sSaveStr += sSep + sFieldType + sSep + sShowTotal;
    SetValueByID('hdMaterialCategory', '', sSaveStr);
    return true;
}
//--------------------- END Material Category --------------------------------