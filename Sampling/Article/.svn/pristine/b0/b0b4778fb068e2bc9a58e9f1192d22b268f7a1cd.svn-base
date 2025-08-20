var IsFeedable = 0;
var IsReadOnly;
var iPageType;
var TBLOBJ = null;
var sVal = "S.No.||Item No|Item Descr|Color|Qty|Sample Ref";
function SetPageParam(PageType, IsFeed, iReadOnly, sAssoContactArray, sAssoContactID) {
    TBLOBJ = GetObjectByID('TBL_ARTICLE');
    IsFeedable = IsFeed;
    iPageType = PageType;
    IsReadOnly = iReadOnly;
    
    ART_PutHeading(sVal);
    if (!IsBlank(sAssoContactArray)) {
        FillComboStringByID('cboAssocontact', sAssoContactArray, '', '');
        SetValueByID('cboAssocontact', 'vcbo', sAssoContactID);
        SetValueByID('hdAssoTypeContactID', '', sAssoContactID);
    }

    var cboAssociate = getInteger(GetValueByID('cboAssociateType', 'vcbo'));
    if (cboAssociate > 1) {
        SetValueByID('spnAssoTypeHeading', 'html', 'Vendor');
        SetValueByID('spnAssoContactHeading', 'html', 'C.Person');

    }
    else {
        SetValueByID('spnAssoTypeHeading', 'html', 'Customer');
        SetValueByID('spnAssoContactHeading', 'html', 'Buyer');
    }
}
function ArticleHeaderCreate(pRowID, OptionID, MainID, intMode, intRefresh) {
    if (intRefresh == 1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null)
        window.opener.document.Form1.btnRefresh.click();
    parent.location = 'ArticleEntry.aspx?OptionID=' + OptionID + '&MainID=' + MainID + '&intMode=' + intMode + '&pRowID=' + pRowID + '';
    return;
}
function IssueArticleRef() {
    var sQR = "";
    var Associate = GetValueByID('cboAssociateType', 'vcbo');
    var AssoTypeID = GetValueByID('hdAssoTypeID');
    var Purpose = GetValueByID('cboPurpose', 'vcbo');
    var Assocontact = GetValueByID('cboAssocontact', 'vcbo');
    var Company = GetValueByID('cboCompany', 'vcbo');
    sQR = "AIH.CompanyID='" + Company + "' And AIH.Purpose='" + Purpose + "' And AIH.AssoType='" + Associate + "' ";
    if (!IsBlank(AssoTypeID)) {
        sQR += " And AIH.AssoHdrID='" + AssoTypeID + "' ";
        if (!IsBlank(Assocontact)) {
            sQR += " And AIH.AssoContactID='" + Assocontact + "' ";
        }
    }
    jsOpenHelp("1051", "txtIssueDS", "hdIssueID", "btnIssueSelected", sQR);
}

function ArticleIssueHelpSelected() {
    var hdIssueID = GetValueByID('hdIssueID');
    var jstring = ArticleEntry.GetArticleIssueDtl(hdIssueID).value;
    var arrIDs = jstring.split('|');
    if (arrIDs.length < 6) { return; }
    var AssoTypeID = arrIDs[4];
    var AssoTypeDS = arrIDs[5];
    var AssoContact = arrIDs[6];
    SetValueByID('txtAssoTypeDS', '', AssoTypeDS);
    SetValueByID('hdAssoTypeID', '', AssoTypeID);
    BindContact();
    SetValueByID('cboAssocontact', 'vcbo', AssoContact);
    SetValueByID('hdAssoTypeContactID', '', AssoContact);
}

function AssociateOpenHelp() {
    var cboAssociate = getInteger(GetValueByID('cboAssociateType', 'vcbo'));

    if (cboAssociate > 1) {
        jsOpenHelp("354", "txtAssoTypeDS", "hdAssoTypeID", "btnAssoSelected")
    }
    else {
        jsOpenHelp("208", "txtAssoTypeDS", "hdAssoTypeID", "btnAssoSelected")
    }

    if (iPageType > 0) {
        SetValueByID('txtIssueDS', '', '');
        SetValueByID('hdIssueID', '', '');
    }
}

function OnIsReturnableChange(obj) {
    if (obj.checked) {
        SetValueByID('hdIsReturnable', '', '1');
     }
    else {
        SetValueByID('hdIsReturnable', '', '0');
    }
}
function OnAssocontactChange() {
    var cboAssociate = GetValueByID('cboAssocontact', 'vcbo');
    SetValueByID('hdAssoTypeContactID', '', cboAssociate);
    if (iPageType > 0) {
        SetValueByID('txtIssueDS', '', '');
        SetValueByID('hdIssueID', '', '');
    }
}
function AssociateOnChange() {
    var cboAssociate = getInteger(GetValueByID('cboAssociateType', 'vcbo'));
    if (cboAssociate > 1) {
        SetValueByID('spnAssoTypeHeading', 'html', 'Vendor');
        SetValueByID('spnAssoContactHeading', 'html', 'C.Person');
       
    }
    else {
        SetValueByID('spnAssoTypeHeading', 'html', 'Customer');
        SetValueByID('spnAssoContactHeading', 'html', 'Buyer');
    }
    SetValueByID('hdAssoTypeID', '', '');
    SetValueByID('txtAssoTypeDS', '', '');
    cboItemRemoveByID('cboAssocontact');
    SetValueByID('hdAssoTypeContactID', '', '');
    if (iPageType > 0) {
        SetValueByID('txtIssueDS', '', '');
        SetValueByID('hdIssueID', '', '');
    }
}

function BindContact() {
    var cboAssociate = GetValueByID('cboAssociateType', 'vcbo');
    var AssoTypeID = GetValueByID('hdAssoTypeID');
    var jstring = ArticleEntry.GetAssoContactData(cboAssociate, AssoTypeID).value;
    FillComboStringByID('cboAssocontact', jstring, '', '');
    SetValueByID('hdAssoTypeContactID', '', '');
}
function AssoHeaderSelected() {
    cboItemRemoveByID('cboAssocontact');
    BindContact();

}

function cboItemRemoveByID(ID) {
    var comboBox = GetObjectByID(ID);
    while (comboBox.options.length > 0) {
        comboBox.remove(0);
    } 
}

//Validation Function Start//
function SaveValidation(iType) {
    var hdAssoTypeIDObj = GetValueByID('hdAssoTypeID');
    var IIArticleNoObj = GetObjectByID('txtIIArticleNo');
    var AssociateTypeObj = GetValueByID('cboAssociateType', 'cbo');
    if (IsBlank(hdAssoTypeIDObj)) {
        alert("Select " + AssociateTypeObj + " name first!");
        return false;
    }

    if (IsFeedable > 0) {

        if (IsBlank(IIArticleNoObj.value)) {
            alert("Enter article number!");
            IIArticleNoObj.focus();
            return false;
        }
    }

    if (iPageType > 0) {
        if (IsBlank(GetValueByID('hdIssueID'))) {
            alert('Please select Article issue challan ref!');
            return false;
        }
    }

    if (iType < 1) {
        if (!AddItem_Save()) {
            return false;
        }
    }
    else {
        if (!AddItem_ApproveValidation()) {
            return false;
        }
       
    }
    return true;
}
//Validation Function End //



function ART_PutHeading(sHeading) {
    if (TBLOBJ == null) return;
    var i, iWidth, objRow, objCell, aCells;

    var TR_index = TBLOBJ.rows.length;
    objRow = TBLOBJ.insertRow(TR_index);
    objRow.setAttribute("height", "22");

    aCells = sHeading.split("|");

    for (i = 0; i < aCells.length; i++) {


        objCell = objRow.insertCell(i);

        objCell.noWrap = "nowrap";
        objCell.innerHTML = "<span class='NinePX Bold'>&nbsp;" + aCells[i] + "&nbsp;</span>";

        iWidth = ((i == 0 || i == 1) ? "1%" : "10%");



        jsTableSetCellFormat(objCell, "bold", "xx-small", "center", "middle", iWidth);
        jsTableSetCellBorder(objCell, 0, 1, 1, 1);
    }
    objRow.style.backgroundColor = TABLE_HEADING_COLOR;
    objRow.style.color = TABLE_HEADING_FORECOLOR;

}

function AddItemHelp() {
    var ItemID,IsColor,IsSize,ItemNo,ItemDescr,Qty;
    var ItemID = GetValueByID('hdItemHelp', '');
    var ItemArry = ItemID.split('|');
    SetValueByID('hdItemHelp', '', '');

    var jstring = ArticleEntry.GetItemDetail(ItemArry[0]).value;
    if (jstring == "") { return; }
   

    var arrIDs = jstring.split('|');
    if (arrIDs.length < 4) { return; }

    ItemID = arrIDs[0];
    ItemNo = arrIDs[1];
    ItemDescr = arrIDs[2];
    IsColor = getInteger(arrIDs[4]);
    IsSize = getInteger(arrIDs[5]);


    var TR_index = TBLOBJ.rows.length;
    for (var i = 0; i < TR_index; i++) {
        var sMat_ID = "", ColorApp = 0;
        sMat_ID = GetValueByID('hd_ITEMID_' + i);
        ColorApp = getInteger(GetValueByID('hd_ISCOLOR_' + i));
        if (sMat_ID.trim() == ItemID && ColorApp == IsColor) {
            return;
        }
    }

    AddItem('', ItemID, IsColor, IsSize, ItemNo, ItemDescr, '', '', '', 0,'','', 1);
}

function AddItem(sRowID, ItemID, IsColor, IsSize, ItemNo, ItemDescr, sColorID, sColorDs, SizeID, Qty, SmplID, SmplRefNo, iSelected) {
    
    if (TBLOBJ == null) return;
    if (TBLOBJ == null) return;
    var i, iRow, iVal, sHTML, sAlign, iWidth, objRow, objCell;
    var TR_index = TBLOBJ.rows.length;
    objRow = TBLOBJ.insertRow(TR_index);
    objRow.setAttribute("ID", "TR_" + TR_index + "");
    objRow.setAttribute("height", "22");
    objRow.style.backgroundColor = TABLE_UNSELECTED_COLOR;
    objRow.style.color = TABLE_UNSELECTED_FORECOLOR;
    for (i = 0; i < 7; i++) {
        objCell = objRow.insertCell(i);
        switch (i) {//Switch Case Start
            case 0:
                sHTML = "&nbsp;<span class='questext2'>" + (TR_index) + ".</span>&nbsp;";
                sHTML += "<input type='hidden' name='hd_PROWID_" + (TR_index) + "' id='hd_PROWID_" + (TR_index) + "' value='" + sRowID + "' />";
                sHTML += "<input type='hidden' name='hd_ITEMID_" + (TR_index) + "' id='hd_ITEMID_" + (TR_index) + "' value='" + ItemID + "' />";
                sHTML += "<input type='hidden' name='hd_ISCOLOR_" + (TR_index) + "' id='hd_ISCOLOR_" + (TR_index) + "' value='" + IsColor + "' />";
                sHTML += "<input type='hidden' name='hd_ISSIZE_" + (TR_index) + "' id='hd_ISSIZE_" + (TR_index) + "' value='" + IsSize + "' />";
                sHTML += "<input type='hidden' name='hd_COLORID_" + (TR_index) + "' id='hd_COLORID_" + (TR_index) + "' value='" + sColorID + "' />";
                sHTML += "<input type='hidden' name='hd_SIZEID_" + (TR_index) + "' id='hd_SIZEID_" + (TR_index) + "' value='" + SizeID + "' />";
                sHTML += "<input type='hidden' name='hd_SMPLID_" + (TR_index) + "' id='hd_SMPLID_" + (TR_index) + "' value='" + SmplID + "' />";
                sHTML += "<input type='hidden' name='hd_SAVEDQTY_" + (TR_index) + "' id='hd_SAVEDQTY_" + (TR_index) + "' value='" + Qty + "' />";
                break;
            case 1:
                sHTML = "<input type='checkbox' id='chk_" + TR_index + "' name='chk_" + TR_index + "' "
                    + " value='1' " + ((iSelected > 0) ? " checked " : "") + "  onchange=javascript:ChkOnChange(" + TR_index + ") " + (IsReadOnly>0?"disabled":"") + " />";
                break;
            case 2:
                sHTML = "<a class='questions Bold SmallCaps' href=javascript:jsCallMasterForm('ITEM','" + ItemID + "')  name='aName_" + TR_index + "' id='aName_" + TR_index + "'   >" + ItemNo + "</a>";
                 break;
            case 3:
                sHTML = "<a class='questions Bold SmallCaps'  href=javascript:jsCallMasterForm('ITEM','" + ItemID + "') name='aDexr_" + TR_index + "' id='aDexr_" + TR_index + "'   >" + ItemDescr + "</a>";
                 break;
            case 4:
                sHTML = "<input type='text' name='txt_Color_" + (TR_index) + "' id='txt_Color_" + (TR_index) + "' value='" + sColorDs + "'  readonly class='" + (IsColor > 0 ? "InputBorder" : "InputNoBorder") + " questext2' style='width:100px; text-align:center;background-Color: transparent;' />";
                if (IsColor > 0 && IsReadOnly<1) {
                    sHTML += "<img style='cursor: pointer' onclick=javascript:jsOpenHelp('252','txt_Color_" + (TR_index) + "','hd_COLORID_" + (TR_index) + "') alt='Add Unit Conversion' Title='Select Color'  src='../../sysImages/file.gif' name='ImgMat_ColorHelp_" + TR_index + "' id='ImgMat_ColorHelp_" + TR_index + "' />";
                }
                 break;
             case 5:
                
                 sHTML = "<input type='text' name='txtQty_" + (TR_index) + "' id='txtQty_" + (TR_index) + "' value='" + Qty + "'  class='InputBorder questext2' " + (IsReadOnly > 0 ? "readonly" : "") + " style='width:60px; text-align:center;background-Color: transparent;' onchange=javascript:Mat_TotalCalculation(" + TR_index + ") />";
                 break;
             case 6:
                 if (!IsBlank(SmplID)) {
                     sHTML = "<a class='questions Bold SmallCaps' href=javascript:jsCallMasterForm('SRE','" + SmplID + "') name='aDexr_" + TR_index + "' id='aDexr_" + TR_index + "'   >" + SmplRefNo + "</a>";
                 }
                 else {
                     sHTML = "<a class='questions Bold SmallCaps' " + (IsReadOnly > 0 ? "" : " href=javascript:SMPLHelpOpen(" + TR_index + ",'hd_SMPLID_" + (TR_index) + "','btnSmplSelected_" + (TR_index) + "') ") + "  name='aSmpleHdrDS_" + TR_index + "' id='aSmpleHdrDS_" + TR_index + "'   ><span id='aSmpleSpnl_" + TR_index + "' name='aSmpleSpnl_" + TR_index + "' >" + (IsReadOnly > 0 ? "" : "Add Reference") + "</span></a>";
                     sHTML += "<input type='button' name='btnSmplSelected_" + (TR_index) + "' id='btnSmplSelected_" + (TR_index) + "' onclick='SapmleHelpSelected(" + TR_index + ")' style='width:0px;height:0px;visibility:hidden;' /> ";
                 }
                 //

                 break;
            default:
               sHTML="";
                 break;
         }

         objCell.innerHTML = sHTML;
         objCell.noWrap = "nowrap";

         sAlign = ((i == 0) ? "center" : ((i == 2) || (i == 3) ? "left" : "center"));

         jsTableSetCellFormat(objCell, "lighter", "xx-small", sAlign, "top", iWidth);

         jsTableSetCellBorder(objCell, ((i == 0) ? 1 : 0), 1, 0, 1);

    }

 }

 function AddItem_Save() {
     if (TBLOBJ == null) { return true; }
     var TR_index = TBLOBJ.rows.length;
     var i, str = '', strFldSep = "~";
     for (i = 1; i < TR_index; i++) {
         str += (IsBlank(str) ? "" : "|")
            + GetValueByID('chk_' + i, 'nchk') //=IsSelected---0
		    + strFldSep + GetValueByID('hd_PROWID_' + i) //Row ID----1
            + strFldSep + GetValueByID('hd_ITEMID_' + i) //MaterialID----2
            + strFldSep + GetValueByID('hd_ISCOLOR_' + i) //AddOn----3
            + strFldSep + GetValueByID('hd_ISSIZE_' + i) //Is Color----4
            + strFldSep + GetValueByID('hd_COLORID_' + i) //IsWidth-----5
            + strFldSep + GetValueByID('hd_SIZEID_' + i) //IsWidth-----6
            + strFldSep + GetValueByID('txtQty_' + i) //ColorID-----7
		    + strFldSep + GetValueByID('hd_SMPLID_' + i) //Width---------8
         str += strFldSep; //Ref 18
     }
     
     SetValueByID('hdItemSave', '', str);
     return true;
 }
 function AddItem_ApproveValidation() {
     if (TBLOBJ == null) { return true; }
     var TR_index = TBLOBJ.rows.length;
     if (TR_index == 1) {
         alert('Please add at least one item!');
     }
     for (var i = 1; i < TR_index; i++) {
        
          if (getNumeric(GetValueByID('hd_SAVEDQTY_' + i)) != getNumeric(GetValueByID('txtQty_' + i))) {
             alert('Save Data first!');
             return false;
         }
         else if (getNumeric(GetValueByID('hd_SAVEDQTY_' + i)) < 1) {
             alert('Item qty should greater than zero!');
             return false;
         }
     }
     return true;
 }

 function SapmleHelpSelected(TR) {
     var HelpTD = GetValueByID('hd_SMPLID_' + TR);
     SetValueByID('hd_SMPLID_' + TR, '', '');

     if (!IsBlank(HelpTD)) {
         var arrIDs = HelpTD.split('|');
         if (arrIDs.length < 6) { return; }
         
         SetValueByID('hd_SMPLID_' + TR, '', arrIDs[0]);
         SetValueByID('aSmpleSpnl_' + TR, 'html', arrIDs[1]);
         SetValueByID('hd_COLORID_' + TR, '', arrIDs[3]);
         SetValueByID('txt_Color_' + TR, '', arrIDs[4]);
         SetValueByID('hd_SIZEID_' + TR, '', arrIDs[5]);
         document.getElementById("aSmpleHdrDS_" + TR).href = "javascript:jsCallMasterForm('SRE','" + arrIDs[0] + "')"; 
     }

 }

 function SMPLHelpOpen(iRow, Hd, Btn) {
     var GetITemID = GetValueByID('hd_ITEMID_' + iRow);

     var sQR = " SR.ItemID='" + GetITemID + "' ";
     jsOpenHelp("1052", "", Hd, Btn, sQR);
 }

 function ReceiveOnChange() {
     if (iPageType > 0) {
         SetValueByID('txtIssueDS', '', '');
         SetValueByID('hdIssueID', '', '');
     }
 }