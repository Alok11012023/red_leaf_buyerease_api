function SizeWiseQty(Ioop) {
    var sData = '',QtyData='';
    var IWork = getInteger(GetValueByID('hdWorkType'));
    var SizeGROUP = GetValueByID('SIZEDATA_' + Ioop);
    var sSizeBreakUp = SizeGROUP.split("|");
    var TBL = GetObjectByID('TBL_WORK' + Ioop);
    var OP = getInteger(GetValueByID('hdOP_' + Ioop));
    if (TBL == null) return Ioop;

    var TR_index = TBL.rows.length;
    for (var T = 1; T < TR_index; T++) {

        if (OP == 1) {
            //Both Size And Port Start
            var ObjCons = GetValueByID('HdConsigneeID_' + Ioop + '_' + (T - 1));
            QtyData = '';
            for (var i = 0; i < sSizeBreakUp.length; i++) {
                var ObjQty = GetValueByID('txtSizeBreak_' + Ioop + '_' + (T - 1) + '_' + sSizeBreakUp[i]);
                QtyData += (IsBlank(QtyData) ? "" : "^") + sSizeBreakUp[i] + '!' + ObjQty;
            }
            sData += (IsBlank(sData) ? "" : "|") + ObjCons + '~' + QtyData;
            //Both Size And Port End
        }
        else if (OP == 2) {
            //Only Size Start
            for (var i = 0; i < sSizeBreakUp.length; i++) {
                var ObjQty = GetValueByID('txtSizeBreak_' + Ioop + '_' + (T - 1) + '_' + sSizeBreakUp[i]);
                sData += (IsBlank(sData) ? "" : "|") + sSizeBreakUp[i] + '~' + ObjQty;
            }
            //Only Size End
        }
        else if (OP == 3) {
            //Only Port Start
            var ObjCons = GetValueByID('HdConsigneeID_' + Ioop + '_' + (T - 1));
            var ObjQty = GetValueByID('txtSizeBreak_' + Ioop + '_' + (T - 1));
            sData += (IsBlank(sData) ? "" : "|") + ObjCons + '~' + QtyData;
            //Only Port End
        }

    }
    SetValueByID('hdRowSave_' + Ioop, '', sData);
    return Ioop;
}