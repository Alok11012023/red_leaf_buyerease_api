var TBLAmtSlabs = null;
var AmtSlabs_Cols = 0;
var AmtSlabs_Heading_Rows = 0;
var AmtSlabs_Records = 0;

var AmtSlabs_ListIndex = -1;
var AmtSlabs_Mode = 0;
var AmtSlabs_AmtSlabMode = 0;

// ================================================================================================
function AmountSlabs_setVars(iAmtSlabType, iScreenType) {
    AmtSlabs_AmtSlabMode = iAmtSlabType;
    if (AMTSlabs_List.length > 1) {
        SetValueByID('txtAmtSlabs_Start', '', getInteger(AMTSlabs_List[0]));
        SetValueByID('txtAmtSlabs_End', '', getInteger(AMTSlabs_List[1]));
    }
 }
 function AmtSlabs_OnChange(obj) {
     var sTxt = 'txtAmtSlabs_Start';
     var sTxt1 = 'txtAmtSlabs_End';
     SetValueByID(sTxt, '', getInteger(GetValueByID(sTxt)))
     SetValueByID(sTxt1, '', getInteger(GetValueByID(sTxt1)))
      var SAmt = getInteger(GetValueByID('txtAmtSlabs_Start'));
     var EAmt = getInteger(GetValueByID('txtAmtSlabs_End'));
     if (getInteger(EAmt) < getInteger(SAmt) && getInteger(EAmt)>0) {
         SetValueByID(sTxt1, '', '0')
         return;
     }
    
 }
 function AmountSlabs_Save() {
     var SAmt = getInteger(GetValueByID('txtAmtSlabs_Start'));
     var EAmt = getInteger(GetValueByID('txtAmtSlabs_End'));
    
     return SAmt + "~" + EAmt;
 }