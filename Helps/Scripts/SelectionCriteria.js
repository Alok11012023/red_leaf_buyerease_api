// ************* Constants ************************************************************************************************
//------ Constants ------//
var tblSelectionCriteriaList = null;
var SelectionCriteriaList_Cols = 0;
var SelectionCriteriaList_Heading_Rows = 0;
var SelectionCriteriaList_Records = 0;
var SelectionCriteriaList_ReportID = 0;
var SelectionCriteriaList_Behavior = 0;
var SelectionCriteriaList_ParentLoc = 0;
var LoggedInUser = '';

var SelectionCriteriaList_ListIndex = -1;
var SelectionCriteriaList_Mode = 0;

function SelectionCriteriaList_setVars(iMode, iScreenType, iRecords, sRepID, iBehavior, sParentLocation, loggedInUser) {
    SelectionCriteriaList_Records = iRecords;
    SelectionCriteriaList_ReportID = sRepID;
    SelectionCriteriaList_Behavior = iBehavior;
    SelectionCriteriaList_ParentLoc = sParentLocation;
    LoggedInUser = loggedInUser; 
}
// ************************************************************************************************************************

// ************* Multi Select Help Functionality **************************************************************************
// ======= Open Help ==============================================================================
function OpenHelp(sHelpID, jIdx) {
    var oHDId, jSearchOn = '', jMoreCriteria = '', sVal = '';
    var iSelectionType = 6;

    // --- Base Material --------------------------------------------
    if ("__900__".indexOf("_" + sHelpID + "_") > 0) {
        sVal = GetValueByID('hdID_' + (jIdx - 1));
        window.open("MaterialHelpList.aspx?IdField=hdIDFromHelp2_" + jIdx + "&TextField=txtDescrFromHelp2_" + jIdx + "&ButtonOnSelction=btnDescrFromHelp_" + jIdx + "&FieldIndex=-1&CatgID=02&SelectCatgID=" + sVal + "&CallingRef=&SelectionType=" + iSelectionType + "");
        return;
    }
    else if ("__901__".indexOf("_" + sHelpID + "_") > 0) {
        //sVal = GetValueByID('hdID_' + (jIdx - 1));
       // window.open("MaterialHelpList.aspx?IdField=hdIDFromHelp2_" + jIdx + "&TextField=txtDescrFromHelp2_" + jIdx + "&ButtonOnSelction=btnDescrFromHelp_" + jIdx + "&FieldIndex=-1&CatgID=02&SelectCatgID=" + sVal + "&CallingRef=&SelectionType=" + iSelectionType + "");
        sParam = "OptionID=301068000&IdField=hdItemID&TextField=hdItemRef2&ItemTypeID=&ItemCatgID=&intmode=2&NAVMode=6";
        OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
        return;
    }
    else if ("__70__".indexOf("_" + sHelpID + "_") > 0) {
        window.open(jRootPath+"/PO/MadeUpHelpList.aspx?HelpNo=70&IdField=hdItemID&TextField=hdItemRef2&ProdID=&TextAlso=T&FieldIndex=-1");
        return;
    }
    else if ("__37__".indexOf("_" + sHelpID + "_") > 0) {
        jSearchOn = "RepID='" + SelectionCriteriaList_ReportID + "'";
        jsOpenHelp(sHelpID, "hdExistingConfigText", "hdExistingConfigRowID", "btnExistingConfigSelected", jSearchOn, -1, 1, '');
        return;
    }
    // --------------------------------------------------------------

    // --- Initialize Variables -------------------------------------
    oHDId = GetObjectByID('hdID_' + (jIdx));
    if (oHDId == null) return;
    jMoreCriteria = oHDId.value;
    // --------------------------------------------------------------

    // --- Identify Context -----------------------------------------
    switch (getNumeric(sHelpID)) {
        case 200:       // Product Sub Category
            sVal = GetValueByID('hdID_' + (jIdx - 1));
            if (!IsBlank(sVal)) jSearchOn = "chrVal1 in ('" + strTrans(sVal, ",", "','") + "')";
            break;

        case 349:       // Inspector
            sVal = GetValueByID('hdID_' + (jIdx - 1));
            if (!IsBlank(sVal)) jSearchOn = "SubTeamHdrID in ('" + strTrans(sVal, ",", "','") + "')";
            break;

        case 10:            // Customer's Department
        case 227:           // Customer's Country
        case 231:           // Customer's Contact 
            sVal = GetValueByID('hdID_0');
            if (!IsBlank(sVal)) jSearchOn = "AssoID in ('" + strTrans(sVal, ",", "','") + "')";
            break;

        case 226:           // Vendor's Country
        case 233:           // Vendor's Contact 
        case 255:           // Vendor's Location
            sVal = GetValueByID('hdID_1');
            if (!IsBlank(sVal)) jSearchOn = "AssoID in ('" + strTrans(sVal, ",", "','") + "')";
            break;

        case 245:       // Team
            jSearchOn = "UserType='02'"; break;
        case 2071:           // Associate - Customer - Country
        case 2072:           // Associate - Vendor - Country
            jSearchOn = "AssoType='" + ((sHelpID == 2072) ? '02' : '01') + "'"; sHelpID = "207"; break;

        case 1001:      // Materila Type
            jSearchOn = "ur.UserID='" + LoggedInUser + "' And OptionID='301068000'"; break;

        case 789:       // Material Category
            sVal = GetValueByID('hdID_' + (jIdx - 1));
            if (!IsBlank(sVal)) jSearchOn = "Catg.MainID in ('" + strTrans(sVal, ",", "','") + "')";
            break;
        default:
            jSearchOn = ""; break;
    }   // switch 
    // --------------------------------------------------------------

    // --- Call Help ------------------------------------------------
    jsOpenHelp(sHelpID, "txtDescrFromHelp2_" + jIdx, "hdIDFromHelp2_" + jIdx, "btnDescrFromHelp_" + jIdx, jSearchOn, -1, iSelectionType, jMoreCriteria);
    // --------------------------------------------------------------
 }
// ================================================================================================

// ======= Help Selected ===========================================================================
function ValueSelectedFromHelp(sHelpID, jIdx) {
    var sID, sDs, sEarlierID, sHelpID;

    // --- Intialize Variables --------------------------------------
    sDs = GetValueByID('txtDescrFromHelp2_' + (jIdx)); sID = GetValueByID('hdIDFromHelp2_' + (jIdx));
    if (IsBlank(sDs)) return;

    SetValueByID('txtDescrFromHelp2_' + (jIdx), '', ''); SetValueByID('hdIDFromHelp2_' + (jIdx), '', '');
    // --------------------------------------------------------------

    // --- Base Material - Pick ID --------------------
    if ("__900__".indexOf("_" + sHelpID + "_") > 0) sID = sID.split('|')[0];
    // --------------------------------------------------------------

    // --- Append Selected Value ------------------------------------
    sEarlierID = GetValueByID('hdID_' + (jIdx));
    if (sEarlierID.indexOf(sID) >= 0) return;
    GetObjectByID('txtDescr_' + (jIdx)).value += (IsBlank(GetValueByID('txtDescr_' + (jIdx))) ? "" : ", ") + sDs;
    GetObjectByID('hdID_' + (jIdx)).value += (IsBlank(GetValueByID('hdID_' + (jIdx))) ? "" : ",") + sID;
    // --------------------------------------------------------------
}
// =================================================================================================

// ======= Reset Selection =========================================================================
function ResetSelection(jIdx) {
    // --- Reset Single ---------------------------------------------
    if (jIdx >= 0) {
        SetValueByID('txtDescr_' + jIdx, '', '');
        SetValueByID('hdID_' + jIdx, '', '');
        return;
    }
    // --------------------------------------------------------------

    // --- Reset All ------------------------------------------------
    for (jIdx = 0; jIdx < SelectionCriteriaList_Records; jIdx++) {
        SetValueByID('txtDescr_' + (jIdx), '', '');
        SetValueByID('hdID_' + (jIdx), '', '');
    }
    // --------------------------------------------------------------
}
// =================================================================================================
// ************************************************************************************************************************

// ************* Select Item and/or Material ******************************************************************************
// ======= Item Selected ===========================================================================
function ItemSelected(isMaterial) {
    var sID, sDs, oDs, arrIDs;

    // --- Intialize Variables --------------------------------------
    sDs = GetValueByID('hdItemRef2'); sID = GetValueByID('hdItemID');
    if (IsBlank(sDs)) return;
    SetValueByID('hdItemRef2', '', ''); SetValueByID('hdItemID', '', '');
    // --------------------------------------------------------------

    // --- Set Seleted Value ----------------------------------------
    arrIDs = sID.split('|');
    SetValueByID('hdItemRef', '', sDs);
    SetValueByID('hdItemID', '', arrIDs[0]);
    SetValueByID('hdItemSize', '', (arrIDs.length > 2) ? arrIDs[2] : '');
    if(isMaterial == undefined || isMaterial != "True")
        ItemFed(0,isMaterial);
    // --------------------------------------------------------------
}
// =================================================================================================

// ======= Item Fed ================================================================================
function ItemFed(jCalledFrom, isMaterial) {
    var jItemString = "", jItemRef, arrItem;
    if (jCalledFrom > 0) jItemRef = GetValueByID('hdItemRef');
    else jItemRef = GetValueByID('hdItemID');

    if (AjaxObj == null) return;
    if (isMaterial != undefined && isMaterial == "True")
        jItemString = AjaxObj.GetMaterialDetails(jItemRef).value;
    else
        jItemString = AjaxObj.GetItemDetails(jItemRef, jCalledFrom).value;

    arrItem = jItemString.split('|');
    SetValueByID('hdItemID', '', arrItem[0]);
    if (arrItem.length > 1 && !IsBlank(arrItem[1])) SetValueByID('hdItemRef', '', arrItem[1]);

    sVal = ((arrItem.length > 2 && !IsBlank(arrItem[2])) ? strTrans(arrItem[2], '!-!', '<br />') : '&nbsp;');
    SetValueByID('tdItemDescr', 'html', sVal);

    sVal = (IsBlank(document.Form1.hdItemID.value) && !IsBlank(document.Form1.hdItemRef.value) ? 'Error' : '&nbsp;');
    SetValueByID('supItemMsg', 'html', sVal);
}
// =================================================================================================
// ************************************************************************************************************************

// ************* Select Item and/or Material ******************************************************************************
// ======= Item Selected ===========================================================================
function ResetComboValue(obj) {
    if (SelectionCriteriaList_ReportID == '012' && obj.id == 'cbo1') {
        SetValueByID('txtDescr_9', '', ''); SetValueByID('hdID_9', '', '');
    }
}
// =================================================================================================
// ************************************************************************************************************************
// ============= Configure Reports ================================================================
function ExistingConfigOnHelpSelected() {
    var sID, sDs, oDs, sObj;

    // --- Intialize Variables --------------------------------------
    sDs = GetValueByID('hdExistingConfigText'); sID = GetValueByID('hdExistingConfigRowID');
    if (IsBlank(sDs)) return;
    SetValueByID('hdExistingConfigText', '', '');
    // --------------------------------------------------------------

    // --- Set Seleted Value ----------------------------------------
    SetValueByID('txtExistingConfig', '', sDs);
    sObj = GetObjectByID('Form1');
    if (sObj != null) sObj.submit();
    // --------------------------------------------------------------
}
function ResetExistingConfig() {
    SetValueByID('txtExistingConfig', '', '');
    SetValueByID('hdExistingConfigRowID', '', '');
}
// ================================================================================================
