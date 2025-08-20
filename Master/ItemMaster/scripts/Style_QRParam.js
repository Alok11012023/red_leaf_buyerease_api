var intLoop = 0;
function AddQRParamRow(Name,pRowID,QRParamID)
{
    var tbl = GetObjectByID('tblQRParam');
    if (tbl == null || tbl == undefined) return;

    intLoop = tbl.rows.length;

    var sHTML = "<tr>";
    
    // Sr. No.
    sHTML += "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" + (intLoop + 1) + ".&nbsp;</td>";

    // CheckBox
    sHTML += "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>"
    sHTML += "<input type='checkbox' id='chkQRParam_IsApplicable_" + intLoop + "' name='chkQRParam_IsApplicable_" + intLoop + "' value='1' checked />"
    sHTML += "</td>";

    // Name
    sHTML += "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;";
    sHTML += "" + Name + "&nbsp;";
    sHTML += "<input type='hidden' id='hdQRParam_ID_" + intLoop + "' name='hdQRParam_ID_" + intLoop + "' value = '" + pRowID + "' /> ";
    sHTML += "<input type='hidden' id='hdQRParam_QRParamID_" + intLoop + "' name='hdQRParam_QRParamID_" + intLoop + "' value = '" + QRParamID + "' /> ";
    sHTML += "<input type='hidden' id='hdQRParam_QRParamName_" + intLoop + "' name='hdQRParam_QRParamName_" + intLoop + "' value = '" + Name + "' /> ";
    sHTML += "</td>";

    sHTML += "<td nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;</td>";

    sHTML += "</tr>";

    tbl.innerHTML += sHTML;
}

function getQRParamIDs() {
    var sql = '';
    var tbl = GetObjectByID('tblQRParam');
    for (var i = 0; i < tbl.rows.length; i++) {
        sql += (sql != '' ? ',' : '') + "'" + GetValueByID('hdQRParam_QRParamID_' + i) + "'";
    }
    if (sql != '')
        sql = " And gm.pGenRowID not in (" + sql + ")";
    return sql;
}