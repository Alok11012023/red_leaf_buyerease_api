// ============= Constants ========================================================================
//------ Constants ------//
var tblDelayColorCode = null;
var DelayColorCode_Cols = 0;
var DelayColorCode_Heading_Rows = 0;
var DelayColorCode_Records = 0;

var DelayColorCode_ListIndex = -1;
var DelayColorCode_Mode = 0;

function DelayColorCode_setVars(iMode, iScreenType) {
    var i, sVal;

    DelayColorCode_Mode = iMode;

    tblDelayColorCode = GetObjectByID('DelayColorCode_Table');

    // ------- Put Heading ---------------------------------------------

    sVal = "Sr.<br />No.|" 
            + ((iMode != 0)? "<a class='AncHomePage XXSmall' href='javascript:DelayColorCode_Add()'>Add Criteria</a>": "Criteria")+"|Color|Remove";

    DelayColorCode_putHeading(sVal);
    // -----------------------------------------------------------------
}
// ================================================================================================

// ============= Constants =========================================================================
//-- Defaults --//

// ================================================================================================

// ============= INTERNAL =========================================================================
function DelayColorCode_SetIndex(iNewIndex) {
    if (iNewIndex >= DelayColorCode_Records) return;
    if (iNewIndex == DelayColorCode_ListIndex) return;
    DelayColorCode_ListIndex = iNewIndex;
    jsTableSelectRow(tblDelayColorCode, iNewIndex, DelayColorCode_Heading_Rows);
}
// ================================================================================================

// ============= Heading & Add ====================================================================
function DelayColorCode_putHeading(sHeading) {
    if (tblDelayColorCode == null) return;

    var i, iWidth, sAlign, objRow, objCell, aCells;

    objRow = tblDelayColorCode.rows[0];
    if (objRow == undefined) {
        objRow = tblDelayColorCode.insertRow(DelayColorCode_Records);
        DelayColorCode_Records++;
    }
    DelayColorCode_Heading_Rows++;

    jsTableClearRows(objRow);

    aCells = sHeading.split("|");
    DelayColorCode_Cols = aCells.length;

    for (i = 0; i < aCells.length; i++) {
        objCell = objRow.insertCell(i);
        objCell.innerHTML = "<span class='questext2'>" + aCells[i] + "</span>";

        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "50%" : "20%"));
        sAlign = "center";
        jsTableSetCellFormat(objCell, "bold", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 1, 1);
    }

    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;
}

function DelayColorCode_addItem(sDays, sColorHashCode, sRemoveFlag, sNewSlab) {

    if (tblDelayColorCode == null) return;

    var i, iRow, iVal, sVal, sHTML, sAlign, iWidth, objRow, objCell, sItemData;

    DelayColorCode_Cols = 4;

    iRow = DelayColorCode_Records;
    objRow = tblDelayColorCode.insertRow(iRow);
    DelayColorCode_Records++;

    objRow.setAttribute("id", iRow); 	//-- assign listindex --//
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    if (sNewSlab == undefined || sNewSlab == null || IsBlank(sNewSlab)) { sNewSlab = 'Slab' + (iRow - DelayColorCode_Heading_Rows); }
    if (sColorHashCode == undefined || sColorHashCode == null || IsBlank(sColorHashCode)) sColorHashCode = 'white';
    for (i = 0; i < DelayColorCode_Cols; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {
            case 1:         // Days
                sHTML = "<span class='questext2'>&nbsp;&gt;&nbsp;</span>"
                                + "<input type=text name='txtDelayColorCode_Days_" + iRow + "' id='txtDelayColorCode_Days_" + iRow + "' maxlength=4 value='" 
                                + sDays + "' " + ((DelayColorCode_Mode == 0) ? " readOnly " : "") + " class='InputBorder questext2' style='width:30px; text-align:right' onchange='DelayColorCode_ValidateDelayDays(" + iRow + ")' />"
                                + "<span class='questext2'>&nbsp;days&nbsp;</span>";
                break;
            case 2:         // Color
                sColorHashCode = strTrans(sColorHashCode, '#', '');
                sHTML = "<input type='hidden' id='hdDelayColorCode_ColorHashCode_" + iRow + "' name='hdDelayColorCode_ColorHashCode_" + iRow + "' value='" + sColorHashCode + "' />"
        			            + "<input type='text' value= '' name='txtDelayColorCode_ColorHashDisplay_" + iRow + "' id='txtDelayColorCode_ColorHashDisplay_" + iRow + "' maxlength='7' size='7' class='XXSmall' readOnly style='background-color: #" + sColorHashCode + "; width:18px; cursor:pointer' " + ((DelayColorCode_Mode == 0) ? " readOnly " : " onClick='DelayColorCode_ShowColorPallet(" + iRow + ")' ") + " />";

                break;
            case 3:         // Remove
                sHTML = "<input type=checkbox name='chkDelayColorCode_Remove_" + iRow + "' id='chkDelayColorCode_Remove_" + iRow + "' style='width: 10px' " + ((DelayColorCode_Mode == 0) ? " disabled " : "") + " " + ((sRemoveFlag == "1") ? " checked " : "") + " value='" + sNewSlab + "') />";
                break;
            default:         // Sr No
                sHTML = "<span class='questext2'>" + (iRow - DelayColorCode_Heading_Rows + 1) + ".&nbsp;</span>"
                break; 
        } // switch

        objCell.innerHTML = sHTML;
        iWidth = ((i == 0) ? "10%" : ((i == 1) ? "50%" : "20%"));
        sAlign = "center";

        jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "middle", iWidth);
        jsTableSetCellBorder(objCell, ((i < 1) ? 1 : 0), 1, 0, 1);

    }   // for
    objRow.setAttribute("onclick", "DelayColorCode_SetIndex(" + iRow + ");"); 	//-- assign listindex --//
}
// ================================================================================================

// ============= Form Functionality ===============================================================
function DelayColorCode_Add() { 
    var sDays = -1, oTxt;
    oTxt = GetObjectByID('txtDelayColorCode_Days_' + (getInteger(DelayColorCode_Records) - 1));
    if (oTxt != null) sDays =getInteger(oTxt.value);

    DelayColorCode_addItem((sDays + 1), '', '', 'New' + (getInteger(DelayColorCode_Records) - 1));
	    		
    // --- Focus on New Row ----------------
    DelayColorCode_SetIndex(getInteger(DelayColorCode_Records) - 1);
    oTxt = GetObjectByID('txtDelayColorCode_Days_' + (getInteger(DelayColorCode_Records) - 1));
    if (oTxt != null) oTxt.focus();
}

//--------- Validate Delay Days Criteria ---------------------------------
function DelayColorCode_ValidateDelayDays(jIdx) {
    var oTxt, sID;
    sID = 'txtDelayColorCode_Days_' + (getInteger(jIdx));
    oTxt = GetObjectByID(sID);
    if (oTxt != null)
        SetValueByID(sID, '', getPercentage(GetValueByID(sID)));
}
//------------------------------------------------------------------------
//--------- Color Pallet -------------------------------------------------
function DelayColorCode_ShowColorPallet(jNo) {

    var objTxt = GetObjectByID('txtDelayColorCode_ColorHashDisplay_' + (jNo));
    var objID = GetObjectByID('hdDelayColorCode_ColorHashCode_' + (jNo));

    if (objTxt == null || objID == null) return;

    jsC1Window_Show(jRootPath + '/Helps/select_color.html?RequestTxtField=txtDelayColorCode_ColorHashDisplay_' + (jNo) + '&RequestIDField=hdDelayColorCode_ColorHashCode_' + (jNo) + '&CodeWithHash=0', 'Select Color', 1, false, false, 250, 230);

   // var jColorCode = showModalDialog("../../Helps/select_color.html", hdIDField.value, "resizable: no; help: no; status: no; scroll: no;");

//    if (jColorCode == null) return;

//    try {
//        txtDisplayField.style.background = '#' + jColorCode;
//    }
//    catch (errorObject) {
//        alert("'#" + jColorCode + "' is an invalid colour or colour code.For selecting color please use colour picker link");
//        txtDisplayField.style.backgroundColor = "white";
//        hdIDField.value = "";
//        return false;
//    }
//    hdIDField.value = jColorCode;

}
//------------------------------------------------------------------------

//--------- Save Delay Days Criteria List --------------------------------
function DelayColorCode_SaveDelayDaysCriteriaDetails() {
    var i, strCriteria = '', sPDays = -1, sDays = -1;
    var oChkDelayColorCode_Remove, oTxtDelayColorCode_Days, oHdDelayColorCode_ColorHashCode;

    for (i = DelayColorCode_Heading_Rows; i < DelayColorCode_Records; i++) {
        
        oChkDelayColorCode_Remove = GetObjectByID('chkDelayColorCode_Remove_'+(i));
        oTxtDelayColorCode_Days = GetObjectByID('txtDelayColorCode_Days_' + (i));
        oHdDelayColorCode_ColorHashCode = GetObjectByID('hdDelayColorCode_ColorHashCode_' + (i));

        if (oChkDelayColorCode_Remove != null && oTxtDelayColorCode_Days != null && oHdDelayColorCode_ColorHashCode != null) {
            if (!oChkDelayColorCode_Remove.checked && !IsBlank(oHdDelayColorCode_ColorHashCode.value)) {
                sDays = getInteger(oTxtDelayColorCode_Days.value)
                if (sDays <= sPDays) {
                    alert('The Day Slab ' + sDays + ' is not correct\n\nIt should be in incremental order\n\nPlease verify & fix.');
                    oTxtDelayColorCode_Days.focus();
                    return false;
                }
                sPDays = sDays;
                strCriteria += (IsBlank(strCriteria) ? "" : "|") + sDays
                                            + '~' + oHdDelayColorCode_ColorHashCode.value;
            }
        }

    }

    if (strCriteria.split("|").length == 1) {
        if (strCriteria.split("~").length > 1) {
            if (strCriteria.split("~")[1].toUpperCase() == 'WHITE' || strCriteria.split("~")[1].toUpperCase() == 'FFFFFF') strCriteria = '';
        }
    }

    SetValueByID('hdSaveDelayDaysCriteria', '', strCriteria);
    return true;
}
//------------------------------------------------------------------------
// ================================================================================================
