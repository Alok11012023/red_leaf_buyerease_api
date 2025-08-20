var sWeeklyOff = "";
var scboArraySortBy = "Task Type~0|Status~1|Assign Date~2|Due Date~3|Completed Date~4|Responsible Person~5";
var sCboArraySortBy_OverDue = "Task Type~0|Assign Date~2|Due Date~3|Responsible Person~5";
var sCboArrayStatus = "All~-1|Assign~0|Pending~1|Due~2|Completed~3";
var sCboArrayStatus_OverDue = "OverDue~5";

var TaskArray = [];
var DateFormat = "dd-MMM-yyyy";
var CalSelectType = 0;
var Sval = "TaskType|Task Title||Task Description|Initial Date|Target Date|Completed Date|Status|Responsible Person|Joint|Remarks||";
var DaysString = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
var MonthString = ["Jan", "Feb", "Mar", "Apr", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

var TaskCalendar_AssoCombo = '';
var TaskCalendar_TnAMinDays = -1;
var TaskCalendar_TnAMaxDays = -1;
var TaskCalendar_TnACanTarget = 0;


var TaskCalendar_OptionID = '301016000';


function CurrentMonthReload() {
    window.location.reload();
}

function T_CalendarBind(iMonth, iYear) {
   
    var Loop, iDay, FirstDate, LastDate, iMinDay, iMaxDay, iWeekDays, NewDate, RowNo = 1, MonthName = "";
    var CurrDate = new Date();
    MonthName = MONTH_NAMES[iMonth - 1] + "  " + iYear;
    SetValueByID('txt_Descr', '', MonthName);
    FirstDate = new Date(iYear, iMonth-1, 1);
    LastDate = new Date(iYear, iMonth, 0);
    NewDate = new Date(FirstDate);
    iMaxDay = LastDate.getDate();
    iMinDay = FirstDate.getDate();

    var sDateData1 = TaskCalendar.Task_Bind_Data(formatDate(NewDate, DateFormat), formatDate(LastDate, DateFormat), GetValueByID('hdTaskCalendar_User')).value;
   
    iWeekDays = FirstDate.getDay();
   
    if (iWeekDays==0) {
        iMinDay = -6;
        iMaxDay = getInteger(iMinDay + 42);
    }
    else {
        iMinDay = getInteger(iMinDay - iWeekDays);
        iMaxDay = getInteger(iMinDay + 42);
    }


    //Set Month,Day,Year And ActualDate in HiddenFeild
    //SetValueByID('hd_Descr', '', FirstDate.toDateString()); //Not In Use
    SetValueByID('hd_ActualDate', '', formatDate(FirstDate, "dd/MM/yyyy"));
    SetValueByID('hd_Day', '', FirstDate.getDate());
    SetValueByID('hd_Month', '', FirstDate.getMonth());
    SetValueByID('hd_Year', '', FirstDate.getFullYear());
    //SetValueByID('cboMonth', '', FirstDate.getMonth());
    //Set Month,Date,Year And ActualDate in HiddenFeild
   
    for (Loop = iMinDay; Loop < iMaxDay; Loop++) {
        var  RMonth, DateDiv;
        var TD = GetObjectByID('TD_' + RowNo);

        DateDiv = GetObjectByID('DDiv_' + RowNo);
        NewDate = new Date(FirstDate);

        NewDate.setDate(NewDate.getDate() + Loop);
       
      
        DateDiv.innerHTML =NewDate.getDate();
        RMonth = NewDate.getMonth() + 1;

        if (RMonth != iMonth) {
            DateDiv.setAttribute("style", "COLOR:#e2e2e2");
            var TDiv = GetObjectByID('TDiv_' + RowNo); TDiv.innerHTML = ""; TDiv.setAttribute("class", "");
        }
        else {
            sWeeklyOff.substring(getInteger(NewDate.getDay()), getInteger(NewDate.getDay() + 1)) == 1 ? DateDiv.setAttribute("style", "color:red;") : DateDiv.setAttribute("style", "");
            //var sDateData = TaskCalendar.Task_Bind(formatDate(NewDate, DateFormat)).value;
            var sDateData = TaskCalendar.Task_Bind(formatDate(NewDate, DateFormat), NewDate.getDate(), NewDate.getMonth(), NewDate.getFullYear(), GetValueByID('hdTaskCalendar_User')).value;
            BindDateData(NewDate, sDateData, RowNo);
            if (formatDate(CurrDate, DateFormat) == formatDate(NewDate, DateFormat)) {

                TD.setAttribute("class", "BorderLeftSilver BorderBottomSilver T_Cal_ActiveTD " + (getInteger(RowNo) == 7 || getInteger(RowNo) == 14 || getInteger(RowNo) == 21 || getInteger(RowNo) == 28 || getInteger(RowNo) == 35 || getInteger(RowNo) == 42 ? "BorderRightSilver" : "") + "");
             }
            else {
                TD.setAttribute("class", "BorderLeftSilver BorderBottomSilver T_Cal_TD " + (getInteger(RowNo) == 7 || getInteger(RowNo) == 14 || getInteger(RowNo) == 21 || getInteger(RowNo) == 28 || getInteger(RowNo) == 35 || getInteger(RowNo) == 42 ? "BorderRightSilver" : "") + "");
             }
        }
        
        RowNo = RowNo + 1;
    }
}
function T_Calendar_Change(type) {
    SetAttributeByID('dvImgLoad', '', 'display', '');
    setTimeout(function () { T_Calendar_Change_Timeout(type) }, 0);
}

function T_Calendar_Change_Timeout(type) {
    var iGetMonth, iGetYear, iDay, iMonth, iYear;
    var sDay, sMonth, sYear;
    //Get Exists Detail
    sDay = GetValueByID('hd_Day', ''); sMonth = GetValueByID('hd_Month', ''); sYear = GetValueByID('hd_Year', '');
    iDay = getInteger(sDay); iMonth = getInteger(sMonth); iYear = getInteger(sYear);
    var Date_Start = new Date();
    Date_Start.setFullYear(iYear, iMonth, iDay);
    //Get Exists Detail
   
   
    if (CalSelectType == 1) {
        
        if (type == 1) {
            Date_Start.setDate(Date_Start.getDate() + 7);
        }
        else {
            Date_Start.setDate(Date_Start.getDate() - 7);
        }
        Bind_WeeklyCalendar(Date_Start);
    }

    else if (CalSelectType == 2) {
        if (type == 1) {
            Date_Start.setDate(Date_Start.getDate() +1);
        }
        else {
            Date_Start.setDate(Date_Start.getDate()- 1);
        }

        Bind_Daily(Date_Start, 0, GetValueByID('cboTaskType', 'vcbo'), GetValueByID('cboStatus', 'vcbo'), GetValueByID('cboOrderBy', 'vcbo'), GetValueByID('cboOrderByStatus', 'vcbo'));
    }

    else {

        var BindMonth = new Date(Date_Start);
        if (type == 1) {
            BindMonth.setMonth(BindMonth.getMonth() + 1, type);
        }
        else {
            BindMonth.setMonth(BindMonth.getMonth(), type);
        }

        iGetYear = BindMonth.getFullYear();
        iGetMonth = BindMonth.getMonth() + 1;
        T_CalendarBind(iGetMonth, iGetYear);
    }
    SetAttributeByID('dvImgLoad', '', 'display', 'none');
}



function BindDateData(BindDate,sDateData, RowID) {
      var TDiv = GetObjectByID('TDiv_' + RowID);TDiv.innerHTML = "";
      var sMainArray = new Array(); var sSubArray = new Array();


      if (sDateData == "") {
          //TDiv.innerHTML = "<div class='T_Calendar'><div id='D0'>25 Task Assign</div> <br> <div id='D1'>25 Task Pending</div> <br> <div id='D2'>12 Task Due</div> <br> <div id='D3'>12 Task Completed</div> </div>";
          return true;
          
       }
      
      var T_Name = "",T_Type,T_Count,sHTML="";

      sArray = sDateData.split("|");

      sHTML = "<div class='T_Calendar'>"

      for (var i = 0; i < sArray.length; i++) {
          sSubArray = sArray[i].split("~");
        
          T_Type = sSubArray[0];
          T_Count = sSubArray[1];

          if (T_Type == 0) {
              //sHTML += "<div class='T_Calendar_0'><a href=javascript:OnclickDate('" + BindDate + "',0) title='Assign Task'>" + T_Count;
              sHTML += "<div id='D0'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",0) title='These task have target date on this day.'>" + T_Count;
              sHTML += " Task Assign.</a></div> <br>"
          }
          else if (T_Type == 1) {
              //sHTML += "<div class='T_Calendar_1'><a href=javascript:OnclickDate('" + BindDate + "',1) title='Pending Task'>" + T_Count;
              sHTML += "<div id='D1'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",1) title='Pending Task'>" + T_Count;
              sHTML += " Task Pending.</a></div> <br>"
          }
          else if (T_Type == 2) {
              //sHTML += "<div class='T_Calendar_2'><a href=javascript:OnclickDate('" + BindDate + "',2) title='Due Task'>" + T_Count;
              sHTML += "<div id='D2'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",2) title='Due Task'>" + T_Count;
              sHTML += " Task Due.</a></div><br>"
          }
          else if (T_Type == 3) {
              //sHTML += "<div class='T_Calendar_3'><a href=javascript:OnclickDate('" + BindDate + "',3) title='Completed Task'>" + T_Count;
              sHTML += "<div id='D3'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",3) title='Completed Task'>" + T_Count;
              sHTML += " Task Complete.</a></div> <br>"
          }
          else{
              sHTML = "<br>";
          }

      }
      sHTML += "</div>";
      TDiv.innerHTML = sHTML;
  }





  /*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Common Method:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
  function Calendar_Refresh(obj) {
     
    
      alert(obj);
      
  }

  function OnCalType_Change(type, typeChanged) {

      SetAttributeByID('dvImgLoad', '', 'display', '');
      setTimeout(function () { OnCalType_Change_Timeout(type, typeChanged); }, 0);      
  }

  function OnCalType_Change_Timeout(type, typeChanged) {
      
      var iGetMonth, iGetYear, iDay, iMonth, iYear;
      var sDay, sMonth, sYear,BTN0,BTN1,BTN2;

      SetValueByID('hdTaskCalendar_CalType', '', type);

      var BTN0 = GetObjectByID('BTN_0'); var BTN1 = GetObjectByID('BTN_1'); var BTN2 = GetObjectByID('BTN_2'); 
      var Cal_Div_0 = GetObjectByID('monthlyCal');
      var Cal_Div_1 = GetObjectByID('WeeklyCal');
      var Cal_Div_2 = GetObjectByID('DailyCal');

      //Get Exists Detail
      //var CurrentMonth = GetValueByID('hd_Descr', ''); Not In Use
      sDay = GetValueByID('hd_Day', ''); sMonth = GetValueByID('hd_Month', ''); sYear = GetValueByID('hd_Year', '');
      iDay = getInteger(sDay); iMonth = getInteger(sMonth); iYear = getInteger(sYear);
      var Date_Start = new Date();
      Date_Start.setFullYear(iYear, iMonth, iDay);
      //Get Exists Detail

      
     
      if (type == 1) {
         
          BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L");
          BTN1.setAttribute("class", "T_Cal_BTN T_Cal_BTN_ACT");
          BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R");
          Cal_Div_0.setAttribute("style", "display:none;");
          Cal_Div_1.setAttribute("style", "display:block;");
          Cal_Div_2.setAttribute("style", "display:none;");
          CalSelectType = 1; 
          Bind_WeeklyCalendar(Date_Start); 
      }
      else if (type == 2) {
          BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L");
          BTN1.setAttribute("class", "T_Cal_BTN");
          BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R T_Cal_BTN_ACT");
          Cal_Div_0.setAttribute("style", "display:none;");
          Cal_Div_1.setAttribute("style", "display:none;");
          Cal_Div_2.setAttribute("style", "display:block;");
          CalSelectType = 2;
          
          if (typeChanged == undefined || typeChanged != 0) {
              FillComboStringByID('cboStatus', sCboArrayStatus, '', '');
              FillComboStringByID('cboOrderBy', scboArraySortBy, '', '');
              SetValueByID('cboTaskType', 'cboidx', 0);
              SetValueByID('cboOrderByStatus', 'cboidx', 0);
              Bind_Daily(Date_Start,0,-1,-1,0,'ASC');
          }
          else              
              Bind_Daily(Date_Start, 0, GetValueByID('cboTaskType', 'vcbo'), GetValueByID('cboStatus', 'vcbo'), GetValueByID('cboOrderBy', 'vcbo'), GetValueByID('cboOrderByStatus', 'vcbo'));
          
          
      }
      else {

          BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L T_Cal_BTN_ACT");
          BTN1.setAttribute("class", "T_Cal_BTN");
          BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R");
          Cal_Div_0.setAttribute("style", "display:block;");
          Cal_Div_1.setAttribute("style", "display:none;");
          Cal_Div_2.setAttribute("style", "display:none;");
          CalSelectType = 0;
          
          iGetYear = Date_Start.getFullYear();
          iGetMonth = Date_Start.getMonth() + 1;
          T_CalendarBind(iGetMonth, iGetYear);
         
      }
      SetAttributeByID('dvImgLoad', '', 'display', 'none');
}
/*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Common Method:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/


/*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Weekly Calendar:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Weekly Calendar:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/


function Bind_WeeklyCalendar(Date_Start) {
    //Bind Heading
    var iWeekDays, WeekName="";
    iWeekDays = Date_Start.getDay();
    
    iWeekDays = (iWeekDays == 1 ? 0 : iWeekDays == 0 ? 6 : iWeekDays-1);
   

    Date_Start.setDate(Date_Start.getDate() - (iWeekDays));
    var Ldate = new Date(Date_Start);
  
    Ldate.setDate(Date_Start.getDate() + 6);

    var sWeeklyData = TaskCalendar.Task_Bind_Data(formatDate(Date_Start, DateFormat), formatDate(Ldate, DateFormat), GetValueByID('hdTaskCalendar_User')).value;

    WeekName = formatDate(Date_Start, "dd-NNN-yyyy") + "  To  " + formatDate(Ldate, "dd-NNN-yyyy");
    SetValueByID('txt_Descr', '', WeekName);


    for (var i = 1; i < 8; i++) {
        var DateBind = GetObjectByID('WeeklyDate_' + i +'_1');
        DateBind.innerHTML = formatDate(Date_Start, "dd-NNN");
        var sDateData = TaskCalendar.Task_Bind(formatDate(Date_Start, DateFormat), Date_Start.getDate(), Date_Start.getMonth(), Date_Start.getFullYear(), GetValueByID('hdTaskCalendar_User')).value;
        BindDateData_Weekly(Date_Start, sDateData, i); //In Use
        Date_Start.setDate(Date_Start.getDate() + 1);

    }

    Date_Start.setDate(Date_Start.getDate() - 1);

    //Set Date Param Start------->
    //SetValueByID('hd_Descr', '', Date_Start.toDateString()); Not In Use
    SetValueByID('hd_ActualDate', '', formatDate(Date_Start,"dd/MM/yyyy"));
    SetValueByID('hd_Day', '', Date_Start.getDate());
    SetValueByID('hd_Month', '', Date_Start.getMonth());
    SetValueByID('hd_Year', '', Date_Start.getFullYear());
    //Set Date Param End--------->
    //Bind Heading
}


function BindDateData_Weekly(BindDate,sDateData, RowNo) {
    var T_Name = "", T_Type, T_Count, sHTML = "";
    var CurrDate = new Date();

    RowNo = RowNo + 1;
    var TD = GetObjectByID('TD_2_' + RowNo);

   
    
    var sMainArray = new Array(); var sSubArray = new Array();
    sArray = sDateData.split("|");
    var TDiv0, TDiv1, TDiv2, TDiv3;
  
    if (formatDate(CurrDate, DateFormat) == formatDate(BindDate, DateFormat))
    { TD.setAttribute("class", "BorderLeftSilver BorderBottomSilver T_Cal_ActiveTD " + (getInteger(RowNo) == 8 ? "BorderRightSilver" : "") + ""); }
    else
    { TD.setAttribute("class", "BorderLeftSilver BorderBottomSilver T_Cal_TD " + (getInteger(RowNo) == 8 ? "BorderRightSilver" : "") + ""); }
    TDiv0 = GetObjectByID('WTDiv_' + RowNo); TDiv0.innerHTML = "";
   
    
    if (sDateData == "") {
        return true;
    }
    sHTML = "<div class='T_Calendar'>";

    for (var i = 0; i < sArray.length; i++) {

        sSubArray = sArray[i].split("~");
        T_Type = sSubArray[0];
        T_Count = sSubArray[1];
        if (T_Type == 0) {
            //sHTML = "<div class='T_Calendar_0'><a href=javascript:OnclickDate('" + BindDate + "',0) title='Assign Task'>" + T_Count;
            sHTML += "<div id='D0'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",0) title='These task have target date on this day.'>" + T_Count;
            sHTML += " Task Assign.</a></div> <br>"
            //TDiv0.innerHTML = sHTML;    
        }
        else if (T_Type == 1) {

            //sHTML = "<div class='T_Calendar_1'><a href=javascript:OnclickDate('" + BindDate + "',1) title='Pending Task'>" + T_Count;
            sHTML += "<div id='D1'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",1) title='Pending Task'>" + T_Count;
            sHTML += " Task Pending.</a></div> <br>"
           // TDiv1.innerHTML = sHTML;
        }
        else if (T_Type == 2) {

            //sHTML = "<div class='T_Calendar_2'><a href=javascript:OnclickDate('" + BindDate + "',2) title='Due Task'>" + T_Count;
            sHTML += "<div id='D2'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",2) title='Due Task'>" + T_Count;
            sHTML += " Task Due.</a></div><br>"
            //TDiv2.innerHTML = sHTML;
        }
        else if (T_Type == 3) {
            //sHTML = "<div class='T_Calendar_3'><a href=javascript:OnclickDate('" + BindDate + "',3) title='Completed Task'>" + T_Count;
            sHTML += "<div id='D3'><a href=javascript:OnclickDate(" + BindDate.getDate() + "," + BindDate.getMonth() + "," + BindDate.getFullYear() + ",3) title='Completed Task'>" + T_Count;
            sHTML += " Task Complete.</a></div> <br>"
            //TDiv3.innerHTML = sHTML;
        }
       
        
    }
    sHTML += "</div>"
    TDiv0.innerHTML = sHTML;    

}
/*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Weekly Calendar:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/
/*:::::::::::::::::::::::::::::::::::::::::::::::::::::::::Weekly Calendar:::::::::::::::::::::::::::::::::::::::::::::::::::::::::*/






/*:::::::::::::::::::::::::::::::::::::::::::::Daily Calendar:::::::::::::::::::::::::::::::::::::::::::::*/
/*:::::::::::::::::::::::::::::::::::::::::::::Daily Calendar:::::::::::::::::::::::::::::::::::::::::::::*/


function Bind_Daily(Date_Start, LoadType, FilterByTask, FilterByStatus, SortBy, SortByStatus) {
    var WeekName = "", sHTML = "";
   
    var sMainArray = new Array();
    var sSubArray = new Array();
    
    WeekName = formatDate(Date_Start, "EE, dd-NNN-yyyy");

    SetValueByID('txt_Descr', '', WeekName);
    
    //Bind Actual Date Param
    //SetValueByID('hd_Descr', '', Date_Start.toDateString()); //Not In Use
    SetValueByID('hd_Day', '', Date_Start.getDate());
    SetValueByID('hd_Month', '', Date_Start.getMonth());
    SetValueByID('hd_Year', '', Date_Start.getFullYear());
    SetValueByID('hd_ActualDate', '', formatDate(Date_Start,"dd/MM/yyyy"));
    //Bind Actual Date Param

    var DailyData_Table = GetObjectByID('tblDaily_Data');

    var ImgPreviousBtn = GetObjectByID('Anchor_Previous');
    var ImgNextBtn = GetObjectByID('Anchor_Next');
    

    if (FilterByStatus == 5) {
        ImgPreviousBtn.setAttribute("style", "visibility:hidden")
        ImgNextBtn.setAttribute("style", "visibility:hidden")
    }
    else {
        ImgPreviousBtn.setAttribute("style", "visibility:visible")
        ImgNextBtn.setAttribute("style", "visibility:visible")
    }

    var Tr_index = DailyData_Table.rows.length;
   
    for (var del = Tr_index; del > 0; del--) {

        var row = DailyData_Table.rows[Tr_index];
        DailyData_Table.deleteRow(row);
        Tr_index--;
    }

    var sDateData = TaskCalendar.Task_Bind_DailyData(formatDate(Date_Start, DateFormat), LoadType, FilterByTask, FilterByStatus, SortBy, SortByStatus, GetValueByID('hdTaskCalendar_User')).value;


    if (sDateData == "" || sDateData.split('!')[0] == "") {

        var ObjRow_Blank = DailyData_Table.rows[0];

        if (ObjRow_Blank == undefined) {

            ObjRow_Blank = DailyData_Table.insertRow(0);

            var ObjCell = ObjRow_Blank.insertCell(0);
            ObjCell.setAttribute("align", "center");
            ObjCell.setAttribute("width", "100%");
            ObjCell.setAttribute("height", "30px");
            ObjCell.noWrap = "nowrap";
            ObjCell.innerHTML = "No Record Found!";
            ObjCell.setAttribute("class", "BorderBottomSilver BorderTopSilver BorderRightSilver BorderLeftSilver Bold");
        }
       
        return true;
    }



    InsertDailyDataHeading(DailyData_Table);

    Tr_index = 1;
    if (sDateData != "") {
        var dActualDt, iJointID, iActivityType, TaskCalendar_TnAOwner, TaskCalendar_UserType, TaskCalendar_TeamCombo, sSubTeamID, iCanTarget, iCanActual, dPlanDt, sPlanIsHoliday,
            iCheckListCount, iMyActivity, sSubTeamMemberID, TaskCalendar_TeamMemberCombo, iTestValid, dTestValidUpto, TaskCalendar_POTypeID, dProdQty, sVal, sTnAID,
            dProdTimeProjections, dReqdQty, bCanCap, sUnitDs, sMaterialDescr, dProdCapacity, iAssoMachineCount, sActivityHistory, sRemarks, iMachineQty, TaskCalendar_CanViewLog,
            iCommentCount, iUnreadComment, iEnclCount, sMaterialID, sItemTypeID, TaskCalendar_CanActualSys, dStartActualDt, iResubmit, sSubActivityActionString, iCanNextSubAct,
            sSubActivityDescr, dSubActEstimatedDt, sSubActivityNextAction, sSubActivityNextActionRemarks, sSubActLogString, iCanLastSubAct, iSubActivityDeleteLastAction,
            dSubActActualDt;
        var bCan, bShow, sFld;
        var iVal, iRowType;
        var sArr, bAny;
        
        iVal = 0;
        iRowType = 0;

        TaskCalendar_TnAMinDays = GetValueByID('hdTnAMinDays');
        TaskCalendar_TnAMaxDays = GetValueByID('hdTnAMaxDays');

        sArr = sDateData.split("!")
        // Joint Responsibility Array string -----------
        TaskCalendar_AssoCombo = sArr[1];
        //----------------------------------------------

        TaskCalendar_CanViewLog = sArr[2];
        SetValueByID('hdTaskCalendar_DailyDate', '', sArr[3]);

        sDateData = sArr[0];

        sMainArray = sDateData.split("#");
        var HeadingArray = new Array();
        HeadingArray = Sval.split("|");
        for (var M = 0; M < sMainArray.length; M++) {
            var ObjRow = DailyData_Table.rows[Tr_index];

            sSubArray = sMainArray[M].split("*");

            iTaskType =  sSubArray[0];
            sTnAID = sSubArray[1];
            sActivityDescr= sSubArray[4];
            dActualDt = sSubArray[7];
            TaskCalendar_POItemDtlRowID = sSubArray[16]; 
            iJointID = sSubArray[17];
            iActivityType = sSubArray[18];
            TaskCalendar_TnAOwner = getNumeric(sSubArray[19]); 
            TaskCalendar_UserType = getNumeric(sSubArray[20]);
            TaskCalendar_TeamCombo = sSubArray[21];
            sSubTeamID = sSubArray[22];
            sActivityID = sSubArray[23];
            iCanTarget = getNumeric(sSubArray[24]);
            iCanActual = getNumeric(sSubArray[25]);
            iMyActivity = getNumeric(sSubArray[26]);
            dPlanDt = sSubArray[27];
            sPlanIsHoliday = sSubArray[28];
            iCheckListCount = getNumeric(sSubArray[29]);
            sSubTeamMemberID = sSubArray[30];
            TaskCalendar_TeamMemberCombo = sSubArray[31];            
            iTestValid = getNumeric(sSubArray[32]); 
            dTestValidUpto = sSubArray[33];            
            TaskCalendar_POTypeID = sSubArray[34];
            dProdQty = getNumeric(sSubArray[35]);
            sVal = '';
            dProdTimeProjections = sSubArray[36];
            dReqdQty = getNumeric(sSubArray[37]);
            bCanCap = false;
            sUnitDs = sSubArray[38];
            sMaterialDescr = sSubArray[39];
            dProdCapacity =  getNumeric(sSubArray[40]);
            iAssoMachineCount = getNumeric(sSubArray[41]);
            sActivityHistory = sSubArray[42];
            sRemarks = sSubArray[43];
            iMachineQty = sSubArray[44];
            iCommentCount = getNumeric(sSubArray[45]);
            iUnreadComment = getNumeric(sSubArray[46]);
            iEnclCount = getNumeric(sSubArray[47]);
            sMaterialID = sSubArray[48];
            sItemTypeID = sSubArray[49];
            TaskCalendar_CanActualSys = sSubArray[50];
            dStartActualDt = sSubArray[51];
            iResubmit = sSubArray[52];
            sSubActivityActionString = sSubArray[53];
            iCanNextSubAct = sSubArray[54];
            sSubActivityDescr = sSubArray[55];
            dSubActEstimatedDt = sSubArray[56];
            sSubActivityNextAction = sSubArray[57];
            sSubActivityNextActionRemarks = sSubArray[58];
            sSubActLogString = sSubArray[59];
            iCanLastSubAct = sSubArray[60];
            iSubActivityDeleteLastAction = sSubArray[61];
            dSubActActualDt = sSubArray[62];
            sSubActivityID = sSubArray[63];
            sSubActivityNextActionDs = sSubArray[64];
            iCommonActivity = sSubArray[65];


            TaskCalendar_TnACanTarget = iCanTarget;
            iCanTarget = ((TaskCalendar_TnAOwner > 0) ? 1 : iCanTarget);


            sFld = allTrim(sActivityID) + allTrim(sMaterialID);

            if (ObjRow == undefined) {
                ObjRow = DailyData_Table.insertRow(Tr_index);
             


                for (var i = 0; i < HeadingArray.length; i++) {
                    sHTML = "";
                    var ObjCell = ObjRow.insertCell(i);

                    switch (i) {
                        case 0:
                            ObjCell.setAttribute("align", "center");
                            sHTML = sSubArray[2];
                            sHTML = sHTML
				    + "<input type='hidden' id='hdTaskCalendar_ActivityDescr_" + Tr_index + "' name='hdTaskCalendar_ActivityDescr_" + Tr_index + "' value='" + sActivityDescr + "' />"
				    + "<input type='hidden' id='hdTaskCalendar_ActivityID_" + Tr_index + "' name='hdTaskCalendar_ActivityID_" + Tr_index + "' value='" + sActivityID + "' />"
				    + "<input type='hidden' id='hdTaskCalendar_ActivityType_" + Tr_index + "' name='hdTaskCalendar_ActivityType_" + Tr_index + "' value='" + iActivityType + "' />"
                    + "<input type='hidden' id='hdTaskCalendar_CommonActivity_" + Tr_index + "' name='hdTaskCalendar_CommonActivity_" + Tr_index + "' value='" + iCommonActivity + "' />"
                            //				    + "<input type='hidden' id='hdTaskCalendar_ActivityStage_" + Tr_index + "' name='hdTaskCalendar_ActivityStage_" + Tr_index + "' value='" + iActivityStage + "' />"
                            //				    + "<input type='hidden' id='hdTaskCalendar_ActivityStageDescr_" + Tr_index + "' name='hdTaskCalendar_ActivityStageDescr_" + Tr_index + "' value='" + sActivityStageDescr + "' />"
				    + "<input type='hidden' id='hdTaskCalendar_MyActivity_" + Tr_index + "' name='hdTaskCalendar_MyActivity_" + Tr_index + "' value='" + iMyActivity + "' />"
                            //			        + "<input type='hidden' id='hdTaskCalendar_ActivityDays_" + Tr_index + "' name='hdTaskCalendar_ActivityDays_" + Tr_index + "' value='" + iActivityDays + "' />"
                            //                    + "<input type='hidden' id='hdTaskCalendar_RowType_" + Tr_index + "' name='hdTaskCalendar_RowType_" + Tr_index + "' value='" + Tr_indexType + "' />";

                            sHTML += "<input type='hidden' id='hdTaskCalendar_ItemTypeID_" + Tr_index + "' name='hdTaskCalendar_ItemTypeID_" + Tr_index + "' value='" + sItemTypeID + "' />"
                            //                    + "<input type='hidden' id='hdTaskCalendar_ItemTypeDescr_" + Tr_index + "' name='hdTaskCalendar_ItemTypeDescr_" + Tr_index + "' value='" + sItemTypeDescr + "' />"
                            //				    + "<input type='hidden' id='hdTaskCalendar_CategoryID_" + Tr_index + "' name='hdTaskCalendar_CategoryID_" + Tr_index + "' value='" + sCategoryID + "' />"
                            //                    + "<input type='hidden' id='hdTaskCalendar_CategoryDescr_" + Tr_index + "' name='hdTaskCalendar_CategoryDescr_" + Tr_index + "' value='" + sCategoryDescr + "' />"
				    + "<input type='hidden' id='hdTaskCalendar_MaterialID_" + Tr_index + "' name='hdTaskCalendar_MaterialID_" + Tr_index + "' value='" + sMaterialID + "' />"
				    + "<input type='hidden' id='hdTaskCalendar_MaterialDescr_" + Tr_index + "' name='hdTaskCalendar_MaterialDescr_" + Tr_index + "' value='" + sMaterialDescr + "' />"

                            //                            sHTML += "<input type='hidden' id='hdTaskCalendar_OriginalEstimatedDt_" + Tr_index + "' name='hdTaskCalendar_OriginalEstimatedDt_" + Tr_index + "' value='" + dOriginalEstimatedDt + "' />"
                            //			        + "<input type='hidden' id='hdTaskCalendar_OriginalStartEstimatedDt_" + Tr_index + "' name='hdTaskCalendar_OriginalStartEstimatedDt_" + Tr_index + "' value='" + dOriginalStartEstimatedDt + "' />"
                            //			        + "<input type='hidden' id='hdTaskCalendar_StartTarget2_" + Tr_index + "' name='hdTaskCalendar_StartTarget2_" + Tr_index + "' value='" + dStartEstimatedDt + "' />"
                            //			        + "<input type='hidden' id='hdTaskCalendar_Target2_" + Tr_index + "' name='hdTaskCalendar_Target2_" + Tr_index + "' value='" + dEstimatedDt + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_StartActual2_" + Tr_index + "' name='hdTaskCalendar_StartActual2_" + Tr_index + "' value='" + dStartActualDt + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_Actual2_" + Tr_index + "' name='hdTaskCalendar_Actual2_" + Tr_index + "' value='" + dActualDt + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_PlanDt2_" + Tr_index + "' name='hdTaskCalendar_PlanDt2_" + Tr_index + "' value='" + dPlanDt + "' />"

                            sHTML += "<input type='hidden' id='hdTaskCalendar_SubActivityID_" + Tr_index + "' name='hdTaskCalendar_SubActivityID_" + Tr_index + "' value='" + sSubActivityID + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_SubActivityNextAction_" + Tr_index + "' name='hdTaskCalendar_SubActivityNextAction_" + Tr_index + "' value='" + sSubActivityNextAction + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_SubActivityNextActionDs_" + Tr_index + "' name='hdTaskCalendar_SubActivityNextActionDs_" + Tr_index + "' value='" + sSubActivityNextActionDs + "' />"
			        + "<input type='hidden' id='hdTaskCalendar_SubActivityDeleteLastAction_" + Tr_index + "' name='hdTaskCalendar_SubActivityDeleteLastAction_" + Tr_index + "' value='" + iSubActivityDeleteLastAction + "' />"
                            //                    + "<input type='hidden' id='hdTaskCalendar_TargetRevisionLogString_" + Tr_index + "' name='hdTaskCalendar_TargetRevisionLogString_" + Tr_index + "' value='" + sTargetRevisionLogString + "' />"
                    + "<input type='hidden' id='hdTaskCalendar_RowID_" + Tr_index + "' name='hdTaskCalendar_RowID_" + Tr_index + "' value='" + sTnAID + "' />"
                    + "<input type='hidden' id='hdTaskCalendar_blnCanActual_" + Tr_index + "' name='hdTaskCalendar_blnCanActual_" + Tr_index + "' value='" + iCanActual + "' />"
                    + "<input type='hidden' id='hdTaskCalendar_blnCanActualSys_" + Tr_index + "' name='hdTaskCalendar_blnCanActualSys_" + Tr_index + "' value='" + TaskCalendar_CanActualSys + "' />"
                    
                            break;
                        case 1:
                            ObjCell.setAttribute("align", "left");
                            if (sActivityDescr != "") {
                                sHTML = "<a class='questions SmallCaps' Title='TNA Activity' href=javascript:jsCallMasterForm('CAL','" + TaskCalendar_POItemDtlRowID + "','" + TaskCalendar_OptionID + "','','','','" + sActivityID + "') > "
                                sHTML += sActivityDescr;
                                sHTML += "<br>" + sSubArray[3];
                                sHTML += "</a>";
                            }
                            else {
                                if (iTaskType == 0) {
                                    sHTML = "<a  class='questions SmallCaps' Title='TNA Activity' href=javascript:jsCallMasterForm('CAL','" + TaskCalendar_POItemDtlRowID + "','" + TaskCalendar_OptionID + "','','','','" + sActivityID + "') >" + sSubArray[3] + "</a><br>";
                                }
                                else {
                                    sHTML = "<a  class='questions SmallCaps' Title='Task Detail' href=javascript:jsCallMasterForm('TTD_CALENDAR','301083000','" + TaskCalendar_POItemDtlRowID + "','" + sSubArray[1] + "') >" + sSubArray[3] + "</a><br>";
                                }

                            }

                            break;
                        case 2:
                            if (iTaskType == 1) break; // if To-Do
                            // Open Sub TnA
                            if (iRowType > 0)
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open " + sActivityDescr + " TnA' "
                                + " onclick=javascript:jsCallMasterForm('CAL','" + TaskCalendar_POItemDtlRowID + "','" + TaskCalendar_OptionID + "','" + iRowType + "') "
                                + " src='" + jRootPath + "/sysImages/icon_project.gif' name='imgTaskCalendar_SubTnA_" + Tr_index + "' id='imgTaskCalendar_SubTnA_" + Tr_index + "' />";

                            // Open Quality Report History
                            if (sActivityID.substring(0, 3) == 'SYS') {
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                            + "<img style='cursor: pointer'  alt='Open Quality Report History' "
                                + " onclick=javascript:jsCallMasterForm('HIS','" + TaskCalendar_POItemDtlRowID + "','" + sActivityID + "','301021000','||||||||||||||||||||||||||999||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||','" + sMaterialID + "','" + sItemTypeID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_wwwfolder.gif' name='imgTaskCalendar_InspectionEntry_" + Tr_index + "' id='imgTaskCalendar_InspectionEntry_" + Tr_index + "' />";
                            }

                            // Open Test Report History
                            if (iRowType == 0 && '17'.indexOf(iActivityType) >= 0)
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                                + "<img style='cursor: pointer'  alt='Open Test Report History' "
                                + " onclick=javascript:jsCallMasterForm('TESTRA','" + sTnAID + "','" + TaskCalendar_OptionID + "','" + TaskCalendar_POTypeID + "') "
                                + " src='" + jRootPath + "/sysImages/icon_project.gif' name='imgTaskCalendar_TestReportHistory_" + Tr_index + "' id='imgTaskCalendar_TestReportHistory_" + Tr_index + "' />";

                            // Open Production Feedback
                            if (iRowType == 0 && (iActivityType == 3 || (iActivityType == 4 && !IsBlank(sMaterialDescr) && dReqdQty > 0)) && (dProdQty > 0 || IsBlank(dActualDt)))
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                                        + "<img style='cursor: pointer'  alt='Open Production Feedback' "
                                            + " onclick=javascript:jsCallMasterForm('TNA_PROD_FEED','" + sTnAID + "','" + TaskCalendar_OptionID + "') "
                                            + " src='" + jRootPath + "/sysImages/icon_toolbox.gif' name='imgTaskCalendar_ProductionFeedback_" + Tr_index + "' id='imgTaskCalendar_ProductionFeedback_" + Tr_index + "' />";

                            // Activity Check List
                            if (iRowType == 0 && iCheckListCount > 0)
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                                        + "<img style='cursor: pointer'  alt='Activity Check List' title='Activity Check List'"
                                            + " onclick=javascript:jsCallMasterForm('TNA_CHECK_LIST','" + sTnAID + "','" + TaskCalendar_OptionID + "','" + sActivityID + "') "
                                            + " src='" + jRootPath + "/sysImages/icon_TaskList.gif' name='imgTaskCalendar_TnACheckList_" + Tr_index + "' id='imgTaskCalendar_TnACheckList_" + Tr_index + "' />";

                            // Responsibility of LoggedIn User Team
                            if (iRowType == 0 && TaskCalendar_UserType == 0 && (iCanTarget + iCanActual) > 0 && (TaskCalendar_TnAOwner + iMyActivity) > 0)
                                sHTML += (IsBlank(sHTML) ? '' : '&nbsp;')
                                        + "<img style='cursor: pointer'  alt='Open PO TnA Wizard' title='Open PO TnA Wizard' "
                                            + " onclick=javascript:TaskCalendar_OpenWizard('" + sTnAID + "'," + Tr_index + ") "
                                            + " src='" + jRootPath + "/sysImages/wizard.gif' name='imgTaskCalendar_TnAWizard_" + Tr_index + "' id='imgTaskCalendar_TnAWizard_" + Tr_index + "' />";

                            if (IsBlank(sTnAID)) sHTML = "&nbsp;";
                            ObjCell.noWrap = "nowrap";
                            ObjCell.setAttribute("align", "right");
                            sHTML += "&nbsp;";
                            break;
                        case 3:
                           
                            if (sSubArray[0] == 0) {
                                sHTML = "<span class='questext2'>PO :  </span>";
                                sHTML += "<a title='Po Number' class='questions SmallCaps' href=javascript:jsCallMasterForm('PO_CALENDAR','" + sSubArray[14] + "','301015000') >" + sSubArray[11] + "</a><br>";
                                sHTML += "<span class='questext2'>Buyer PO :  </span>";
                                sHTML += "<a title='Buyer PO Number' class='questions SmallCaps' href=javascript:jsCallMasterForm('PO_CALENDAR','" + sSubArray[14] + "','301015000') >" + sSubArray[12] + "</a><br>";
                                sHTML += "<span class='questext2'>Item :  </span>";
                                sHTML += "<a  class='questions SmallCaps' href=javascript:jsCallMasterForm('POI_CALENDAR','" + sSubArray[14] + "','" + sSubArray[15] + "','301015000','2') >" + sSubArray[13] + "</a><br>";
                            }
                            else {
                                sHTML = sSubArray[12];
                            }
                            break;

                        case 4:
                            sHTML = sSubArray[5];
                            ObjCell.setAttribute("align", "center");
                            break;
                        case 5:
                            sHTML = sSubArray[6];
                            ObjCell.setAttribute("align", "center");
                            break;
                        case 6:
                            if (iTaskType == 1) { // To-Do
                                var sDateHTML = JSGetC1DateTextHTML('txtDate_' + Tr_index, 'hdDate_' + Tr_index, sSubArray[7], DateFormat, sSubArray[10] < 2);
                                sHTML = "<table width='100%'><tr><td><input id='chk_" + Tr_index + "' " + (sSubArray[10] == 3 || sSubArray[10] == 2 ? "disabled checked" : "") + " name='chk_" + Tr_index + "' type='checkbox'  onclick=javascript:CheckCompeleteDate('chk_" + Tr_index + "','txtDate_" + Tr_index + "') /></td>";
                                sHTML += "<td>" + sDateHTML + "</td>";
                                ObjCell.setAttribute("align", "center");
                                ObjCell.setAttribute("valign", "middle");
                                sHTML += "<td>";
                                if (sSubArray[10] != 3 && sSubArray[7] == '') {
                                    sHTML += "<img  style='CURSOR: pointer' src='sysImages/icon_Save.gif' alt='Update Task' Title='Update Task' onclick=javascript:Task_Update('chk_" + Tr_index + "','" + 'txtDate_' + Tr_index + "'," + Tr_index + ",'" + sSubArray[1] + "','" + sSubArray[0] + "','ImgUpd_" + Tr_index + "') id='ImgUpd_" + Tr_index + "'  name='ImgUpd_" + Tr_index + "' ></img>";
                                }


                                sHTML += "</td>";
                                sHTML += "</tr>";

                                //                            if (sSubArray[0] == '0' && sSubArray[10] != '3') {
                                //                                sHTML += "<tr>";
                                //                                sHTML += "<td colspan='2' align='right' >";
                                //                                sHTML += "<input id='txtRemark_" + Tr_index + "' placeholder='Enter Remark' name='txtRemark_" + Tr_index + "' type='text' maxLength='100'  class='InputBorder questext2' style='width:100px;' />";
                                //                                sHTML += "</td><td></td>";
                                //                            }
                                sHTML += "</tr></table>";
                                break;
                            }


                            bAny = false;
                            sHTML = "<table width='100%' cellpadding='0' cellspacing='0' border='0'>";

                            bCan = '5678'.indexOf(iActivityType) < 1 && iMyActivity > 0 && IsBlank(dActualDt) && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TaskCalendar_CanActualSys : iCanActual) > 0;
                            // ---- Start Actual Date ----------------------------
                            bShow = ('23'.indexOf(iActivityType) >= 0 || iRowType > 0); if (!bAny) bAny = bShow;
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>";
                                sHTML += "<input type='checkbox' id='chkTaskCalendar_StartActual_" + Tr_index + "' name='chkTaskCalendar_StartActual_" + Tr_index + "' "
                        + " " + (IsBlank(dStartActualDt) ? "" : " checked ") + " value='1' "
                        + " " + (bCan ? " onclick=javascript:TaskCalendar_SetActualDate(" + Tr_index + ",1) " : " disabled ") + " />";
                                sHTML += "</td>"
                                sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                                sHTML += JSGetC1DateTextHTML("txtTaskCalendar_StartActual_" + Tr_index, "hdTaskCalendar_StartActual_" + Tr_index, dStartActualDt, 0,
                            bCan, false, 0, true, "TaskCalendar_CheckActualDate(" + Tr_index + ",1)", "OnMouseOver", "OnMouseOver", "", "");
                                sHTML += "</td>";
                                sHTML += "</tr>";

                                // ---- Resubmit -------------------------------------
                                if (bCan && iActivityType == 2 && !IsBlank(dStartActualDt)) {
                                    sHTML += "<tr>";
                                    sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>&nbsp;</td>"
                                    sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                                    sHTML += "<input type='checkbox' id='chkTaskCalendar_Resubmit_" + Tr_index + "' name='chkTaskCalendar_Resubmit_" + Tr_index + "' "
                            + " " + ((iResubmit > 0) ? " checked " : "") + " value='1' />";
                                    sHTML += "<a class='questext' href=javascript:SetCheckBoxByID('chkTaskCalendar_Resubmit_" + Tr_index + "') >Resubmit</a>";
                                    sHTML += "</td>";
                                    sHTML += "</tr>";
                                }
                                // ---------------------------------------------------
                            }
                            // ---------------------------------------------------

                            // ---- Actual Date ----------------------------------
                            bCan = '5678'.indexOf(iActivityType) < 1 && iMyActivity > 0 && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TaskCalendar_CanActualSys : iCanActual) > 0;
                            bShow = ('5678'.indexOf(iActivityType) < 1 || !IsBlank(dActualDt)); if (!bAny) bAny = bShow;

                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' colspan='1' align='right' class='questext2'>";
                                if ('5678'.indexOf(iActivityType) < 1) {
                                    sHTML += "<input type='checkbox' id='chkTaskCalendar_Actual_" + Tr_index + "' name='chkTaskCalendar_Actual_" + Tr_index + "' "
                            + " " + (IsBlank(dActualDt) ? "" : " checked ") + " value='1' "
                            + " " + (bCan ? " onclick=javascript:TaskCalendar_SetActualDate(" + Tr_index + ",0) " : " disabled ") + " />";
                                }
                                sHTML += "</td>"
                                sHTML += "<td nowrap width='99%' colspan='2' align='left' class='questext2'>";
                                sHTML += JSGetC1DateTextHTML("txtTaskCalendar_Actual_" + Tr_index, "txtTaskCalendar_Actual_" + Tr_index, dActualDt, 0,
                            bCan, false, 0, true, "TaskCalendar_CheckActualDate(" + Tr_index + ",0)", "OnMouseOver", "OnMouseOver", "", "");
                                sHTML += "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Next Sub Activity ----------------------------
                            bCan = '5678'.indexOf(iActivityType) >= 0 && iMyActivity > 0 && IsBlank(dActualDt) && iRowType == 0
                    && ((sActivityID.substring(0, 3) == 'SYS') ? TaskCalendar_CanActualSys : iCanActual) > 0;
                            bShow = bCan && !IsBlank(sTnAID) && !IsBlank(sSubActivityActionString) && iCanNextSubAct > 0;
                            if (bShow) {
                                sHTML += "<tr><td colspan='3'>";
                                sHTML += "<table id='tblTaskCalendar_SubActNext_" + Tr_index + "' name='tblTaskCalendar_SubActNext_" + Tr_index + "' width='100%' cellpadding='0' cellspacing='0' border='0'>";

                                sHTML += "<tr><td nowrap colspan='2' class='silver questext2 Bold'>"
                                sHTML += "" + sSubActivityDescr + "</td>";
                                sHTML += "<td nowrap align='right' valign='bottom' class='silver ErrorMessage Bold'>";
                                sHTML += JSGetC1DateTextHTML("txtTaskCalendar_SubActivityEstimatedDt_" + Tr_index, "hdTaskCalendar_SubActivityEstimatedDt_" + Tr_index, dSubActEstimatedDt, 0, true, true, 0, true, "", "OnMouseOver", "OnMouseOver", "", "");
                                sHTML += "</td>";
                                sHTML += "</tr>";

                                arrOpt = sSubActivityActionString.split("|");
                                for (iOpt = 0; iOpt < arrOpt.length; iOpt++) {
                                    if (IsBlank(arrOpt[iOpt])) continue;
                                    arrOptCol = arrOpt[iOpt].split("~");
                                    if (arrOptCol.length < 2) continue;

                                    sHTML += "<tr><td nowrap width='1%' align='right' valign='top' class='questext2'>"
                                    sHTML += "<input type='hidden' id='hdTaskCalendar_SubActivityActionDs_" + Tr_index + "_" + iOpt + "' name='hdTaskCalendar_SubActivityActionDs_" + Tr_index + "' value='" + arrOptCol[0] + "' />";
                                    sHTML += "<input type=radio id='rdTaskCalendar_SubActivityNextAction_" + Tr_index + "_" + iOpt + "' name='rdTaskCalendar_SubActivityNextAction_" + Tr_index + "' "
                            + " value='" + arrOptCol[1] + "' " + ((allTrim(arrOptCol[1]) == allTrim(sSubActivityNextAction)) ? " checked " : "") + " "
                            + " onclick='TaskCalendar_SetSubActivityAction(" + Tr_index + "," + iOpt + ")' /></td>";

                                    sHTML += "<td nowrap width='98%' align='left' valign='top' class='BorderBottom questext2'>";
                                    sHTML += "<a class='questext' href='javascript:TaskCalendar_SetSubActivityAction(" + Tr_index + "," + iOpt + ")'>" + arrOptCol[0] + "</a>";
                                    sHTML += "</td>";

                                    if (iOpt == 0) {
                                        sHTML += "<td noWrap width='1%' align='right' valign='top' rowspan='" + arrOpt.length + "' class='questext2'>";
                                        sHTML += "<span id='spnTaskCalendar_SubActivityActualDt_" + Tr_index + "' name='spnTaskCalendar_SubActivityActualDt_" + Tr_index + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                                        sHTML += JSGetC1DateTextHTML("txtTaskCalendar_SubActivityActualDt_" + Tr_index, "hdTaskCalendar_SubActivityActualDt_" + Tr_index, dSubActActualDt, 0, true, true, 0, true, "", "Always", "OnMouseOver", "", "");
                                        sHTML += "</span></td>";
                                    }
                                    sHTML += "</tr>";
                                }

                                sHTML += "<tr id='trTaskCalendar_SubActivityRemark_" + Tr_index + "' name='trTaskCalendar_SubActivityRemark_" + Tr_index + "' style='" + (getNumeric(sSubActivityNextAction.substr(1)) > 0 ? "" : "display:none;") + "'>";
                                sHTML += "<td nowrap width='1%' align='right' valign='top' class='questext2'>&nbsp;";
                                sHTML += "<img alt='' src='" + jRootPath + "/sysImages/clipempty.gif' /></td>";
                                sHTML += "<td nowrap colspan='2' width='99%' align='right' valign='top' class='questext2'>";
                                sHTML += "<input type='text' name='txtTaskCalendar_SubActivityNextActionRemarks_" + Tr_index + "' id='txtTaskCalendar_SubActivityNextActionRemarks_" + Tr_index + "' maxlength='100' value='" + sSubActivityNextActionRemarks + "' class='InputBorder questext2' style='width: 100%; background-color: transparent;' />";
                                sHTML += "</td></tr>";
                                sHTML += "</table>";
                                sHTML += "</td></tr>";
                                bAny = true;
                            }
                            // ---------------------------------------------------

                            //                            // ---- Sub Activity Log -----------------------------
                            //                            sVal = TaskCalendar_DisplaySubActLog(sFld, Tr_index, sSubActLogString, iCanLastSubAct, iSubActivityDeleteLastAction);
                            //                            if (!IsBlank(sVal))
                            //                            { sHTML += "<tr><td colspan='3'>" + sVal + "</td></tr>"; bAny = true; }
                            ////                            // ---------------------------------------------------

                            if (!bAny) sHTML += "<tr><td colspan='3' class='FourPX'>&nbsp;</td></tr>";

                            sHTML += "</table>";
                            if (TaskCalendar_TnACanTarget || iCanActual)
                                sHTML += "<img  style='CURSOR: pointer' src='sysImages/icon_Save.gif' alt='Update Task' Title='Update Task' onclick=javascript:Task_Update('chk_" + Tr_index + "','" + (GetValueByID('txtTaskCalendar_Actual_' + Tr_index, '') == '' ? 'hdTaskCalendar_DailyDate' : 'txtTaskCalendar_Actual_' + Tr_index) + "'," + Tr_index + ",'" + sSubArray[1] + "','" + sSubArray[0] + "','ImgUpd_" + Tr_index + "') id='ImgUpd_" + Tr_index + "'  name='ImgUpd_" + Tr_index + "' ></img>";
                            break;

                        case 7:
                            sHTML = "<div id='Div_TStatus_" + Tr_index + "' name='Div_TStatus_" + Tr_index + "'> " + sSubArray[9] + "</div>"; ObjCell.setAttribute("align", "center");
                            break;

                        case 8:         // Responsibility

                            if (iTaskType == 1) {// if To-Do
                                sHTML = sSubArray[8];
                                ObjCell.setAttribute("align", "center");
                                break;
                            }

                            sHTML = "";
                            if (iRowType == 0) {
                                iVal = 0; if (TaskCalendar_TnAOwner > 0 && IsBlank(dActualDt) && iRowType == 0) iVal = 1;
                                sHTML = jsBuildComboString("cboTaskCalendar_Responsibility_" + Tr_index + "", TaskCalendar_TeamCombo, sSubTeamID, iVal, "120px", (iRowType == 0 && TaskCalendar_UserType < 1), "");
                            }
                            if (IsBlank(sHTML)) sHTML = "&nbsp;";
                            break;

                        case 9:             // Joint Responsibility
                            if (iTaskType == 1) break; // if To-Do

                            sHTML = "";
                            if (iRowType == 0 && iActivityType < 5) {
                                iVal = 0; if (iCanTarget > 0 && IsBlank(dActualDt) && iRowType == 0 && iActivityType < 5) iVal = 1;
                                sHTML = jsBuildComboString("cboTaskCalendar_JointResponsibility_" + Tr_index + "", strTrans(TaskCalendar_AssoCombo, 'Employee', '[None]'),
                                    iJointID, iVal, "70px", (iRowType == 0 && TaskCalendar_UserType < 1 && iActivityType < 5), "");
                            }
                            if (IsBlank(sHTML)) sHTML = "&nbsp;";
                            break;


                        case 10:            // Remarks 
                            if (iTaskType == 1) break; // if To-Do
                            sHTML = "<table width='100%' cellpadding='1' cellspacing='0' border='0'>";

                            // ---- Plan Date ------------------------------------
                            bCan = (iCanTarget + iCanActual > 0) && (TaskCalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;
                            bShow = (iRowType == 0 && (bCan || !IsBlank(dPlanDt)));
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Plan Date:&nbsp;</td>";
                                sHTML += "<td nowrap width='99%' align='left' colspan='2' class='questext2'>";
                                sHTML += JSGetC1DateTextHTML("txtTaskCalendar_PlanDt_" + Tr_index, "txtTaskCalendar_PlanDt_" + Tr_index, dPlanDt, 0, bCan,
                                    true, 0, true, "TaskCalendar_CheckPlanDate(" + Tr_index + "," + iCanTarget + ")", "Always", "OnMouseOver", "100px", "");
                                sHTML += "</td>";
                                sHTML += "</tr>";

                                // Is Plan a Holiday
                                sHTML += "<tr id='trTaskCalendar_PlanHoliday_" + Tr_index + "' name='trTaskCalendar_PlanHoliday_" + Tr_index + "' style='display:" + (!IsBlank(sPlanIsHoliday) ? "" : "none") + "'>";
                                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>&nbsp;</td>";
                                sHTML += "<td nowrap colspan='2' class='ErrorMessage XXSmall' id='tdTaskCalendar_PlanHoliday_" + Tr_index + "' name='tdTaskCalendar_PlanHoliday_" + Tr_index + "'>";
                                sHTML += "" + strTrans(sPlanIsHoliday, "'", "&#39;") + "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Inspector ------------------------------------
                            bCan = iRowType == 0 && ((iCanTarget + iCanActual > 0) && (TaskCalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && sActivityID.substring(0, 3) == 'SYS') || iCheckListCount > 0;
                            bShow = iRowType == 0 && (sActivityID.substring(0, 3) == 'SYS' && (bCan || !IsBlank(sSubTeamMemberID))) || iCheckListCount > 0;
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Inspector:&nbsp;</td>";
                                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                                sHTML += jsBuildComboString("cboTaskCalendar_SubTeamMember_" + Tr_index + "", TaskCalendar_TeamMemberCombo, sSubTeamMemberID, (bShow ? 2 : 0), "120px", bCan, "", "questext2");
                                sHTML += "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Test Report ----------------------------------
                            bShow = (!IsBlank(sTnAID) && '17'.indexOf(iActivityType) >= 0 && iRowType == 0);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Test Report:&nbsp;</td>";
                                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                                sHTML += "<a class='" + ((iTestValid < 1 && !IsBlank(dTestValidUpto)) ? "ErrorMessage Bold" : "AncHomePage") + "' "
                        + " href=javascript:jsCallMasterForm('TESTRA','" + sTnAID + "','" + TaskCalendar_OptionID + "','" + TaskCalendar_POTypeID + "') >"
                        + "" + (IsBlank(dTestValidUpto) ? 'None' : 'Valid till:&nbsp;' + dTestValidUpto) + "</a>";
                                sHTML += "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Production History ---------------------------
                            bShow = (!IsBlank(sTnAID) && '34'.indexOf(iActivityType) >= 0 && iRowType == 0 && dProdQty > 0);
                            if (bShow) {
                                sVal = "href=javascript:jsCallMasterForm('TNA_PROD_FEED','" + sTnAID + "','" + TaskCalendar_OptionID + "')";
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>";
                                sHTML += "&nbsp;<a class='questions' " + sVal + ">" + ((iActivityType == 3) ? "Produced" : "Received") + "</a>:&nbsp;</td>";
                                sHTML += "<td nowrap width='1%' align='right' colspan='1' class='questext2'>";
                                sHTML += "<a class='AncHomePage' " + sVal + ">" + dProdQty + "</a>&nbsp;</td>";
                                sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>";

                                if (iActivityType == 3 && dProdTimeProjections > 0)
                                    sHTML += "&nbsp;-&nbsp;Total&nbsp;<span class='ErrorMessage Bold'>" + dProdTimeProjections + "&nbsp;days</span> required";
                                else if (iActivityType == 4) {
                                    if (dReqdQty > 0 && dProdQty < dReqdQty)
                                        sHTML += "&nbsp;-&nbsp;Balance&nbsp;<span class='ErrorMessage Bold'>" + (dReqdQty - dProdQty) + "</span>" + (!IsBlank(sUnitDs) ? "&nbsp;" + sUnitDs : "");
                                }
                                sHTML += "&nbsp;</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Production Capacity --------------------------
                            bCanCap = IsBlank(dActualDt);
                            if (TaskCalendar_UserType < 1) bCanCap = bCanCap && iCanTarget > 0;
                            else bCanCap = bCanCap && dProdCapacity == 0;
                            bShow = (!IsBlank(sTnAID) && iActivityType == 3 && iRowType < 1) && (bCanCap || dProdCapacity > 0);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Capacity:&nbsp;</td>";
                                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                                sHTML += "<input type=text name='txtTaskCalendar_ProdCapacity_" + Tr_index + "' id='txtTaskCalendar_ProdCapacity_" + Tr_index + "' "
                        + " " + ((bCanCap) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + dProdCapacity + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                                sHTML += "</td>";
                                sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;per day&nbsp;";
                                sHTML += "&nbsp;</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Required Quantity ----------------------------
                            bCanCap = IsBlank(dActualDt);
                            if (TaskCalendar_UserType < 1) bCanCap = bCanCap && iCanTarget > 0;
                            else bCanCap = bCanCap && dReqdQty == 0;
                            bShow = (!IsBlank(sTnAID) && (iActivityType == 4 || !IsBlank(sMaterialDescr)) && iRowType < 1) && (bCanCap || dReqdQty > 0);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Required:&nbsp;</td>";
                                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                                sHTML += "<input type=text name='txtTaskCalendar_ReqdQty_" + Tr_index + "' id='txtTaskCalendar_ReqdQty_" + Tr_index + "' "
                        + " " + ((bCanCap) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + dReqdQty + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                                sHTML += "</td>";
                                sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;" + (!IsBlank(sUnitDs) ? sUnitDs : "") + "&nbsp;";
                                sHTML += "&nbsp;</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Machine Count --------------------------------
                            bCan = iCanTarget > 0 && (TaskCalendar_TnAOwner + iMyActivity) > 0 && IsBlank(dActualDt) && iRowType == 0;
                            bShow = (!IsBlank(sTnAID) && iAssoMachineCount > 0 && iActivityType == 3 && iRowType < 1);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' class='questext2'>&nbsp;Machine:&nbsp;</td>";
                                sHTML += "<td nowrap width='1%' colspan='1' class='questext2'>";
                                sHTML += "<input type=text name='txtTaskCalendar_MachineQty_" + Tr_index + "' id='txtTaskCalendar_MachineQty_" + Tr_index + "' "
                        + " " + ((bCan) ? " onblur='checkNumeric(this,0)' " : " readOnly ") + " value='" + iMachineQty + "' "
                        + " class='InputBorder questext2' style='width:76px; Text-align: right; background-color: transparent; ' />";
                                sHTML += "</td>";
                                sHTML += "<td nowrap width='98%' colspan='1' class='questext2'>&nbsp;&nbsp;&nbsp;</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- TnA History ----------------------------------
                            sVal = TaskCalendar_DisplayTnAHistory(iRowType, sActivityHistory);
                            bShow = (!IsBlank(sTnAID) && !IsBlank(sVal) && iRowType < 1);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='1%' valign='top' class='questext2'>&nbsp;TnA History:&nbsp;</td>";
                                sHTML += "<td nowrap width='99%' colspan='2' class='questext2'>";
                                sHTML += sVal;
                                sHTML += "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------

                            // ---- Activity Remarks -----------------------------
                            bShow = (iRowType < 1);
                            if (bShow) {
                                sHTML += "<tr>";
                                sHTML += "<td nowrap width='100%' colspan='3' class='questext2'>";
                                sHTML += "<input type='text' id='txtTaskCalendar_ActivityRemarks_" + Tr_index + "' name='txtTaskCalendar_ActivityRemarks_" + Tr_index + "' "
                        + " maxlength='2000' " + ((iCanTarget + iCanActual > 0) ? "" : " readOnly ") + " "
                        + " value='" + strTrans(sRemarks, "'", "&#39;") + "' class='InputBorder questext2' style='Width:98%; background-color:transparent' />";
                                sHTML += "</td>";
                                sHTML += "</tr>";
                            }
                            // ---------------------------------------------------
                            sHTML += "</table>";
                            break;

                        case 11:         // Comments
                            if (iTaskType == 1) break; // if To-Do
                            if (iRowType == 0 && TaskCalendar_CanViewLog == 1 && !IsBlank(sTnAID)) {
                                sVal = jRootPath + "/sysImages/" + ((iCommentCount < 1) ? "clipempty.gif" : ((iUnreadComment > 0) ? "clipred.gif" : "clip.gif"));
                                sVal1 = ((iCommentCount < 1) ? "" : ((iUnreadComment > 0) ? iUnreadComment + " of " : "") + iCommentCount + " ") + "Comments";
                                sVal2 = "javascript:jsCallMasterForm(\"COMMENTS\", \"" + sTnAID + "\", \"41\", \"\", \"" + TaskCalendar_OptionID + "\")";
                                sHTML = "<img style='cursor: pointer' title='Add Comment' alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                            }
                            else { sHTML = "&nbsp;" }
                            break;

                        case 12:         // Enclosures
                            if (iTaskType == 1) break; // if To-Do
                            if (iRowType == 0 && TaskCalendar_CanViewLog == 1 && !IsBlank(sTnAID)) {
                                sVal = jRootPath + "/sysImages/" + ((iEnclCount < 1) ? "icon_saveallempty.gif" : "icon_saveall.gif");
                                sVal1 = iEnclCount + " Enclosures";
                                sVal2 = "javascript:jsCallMasterForm(\"ENCLOSURES\", \"" + sTnAID + "\", \"41\", \"\", \"" + TaskCalendar_OptionID + "\")";
                                sHTML = "<img style='cursor: pointer' title='Add Enclosure' alt='" + sVal1 + "' onclick='" + sVal2 + "' src='" + sVal + "' />";
                            }
                            else { sHTML = "&nbsp;" }
                            break;

                        default:
                            sHTML = "";
                            break;
                    }
                   
                    ObjCell.setAttribute("height", "22px");
                    if(i !=0)
                        ObjCell.setAttribute("class", "BorderBottomSilver" + ((i != 1) ? " BorderRightSilver":"") );
                    else
                        ObjCell.setAttribute("class", "BorderBottomSilver BorderLeftSilver BorderRightSilver");

                    ObjCell.noWrap = "nowrap";
                    ObjCell.innerHTML = sHTML;
                }



            }
            Tr_index = Tr_index + 1;

        }

    }
        
    
}



// ===================== Working on Dates =======================================================        
// ------- Check Target & Start Target Date ----------------
function TaskCalendar_CheckPlanDate(iRow, iCanTarget ) {     //jType = 0~Target|1~StartTarget
        if (iCanTarget < 1) return;

    var sDt, oDt2, oDt, sHoliday = '';

    // ------- Check If Plan Date is Valid Date ----------------
    sDt = "TaskCalendar_PlanDt_" + iRow;
    oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 0);

    oDt2 = GetObjectByID("hdTaskCalendar_PlanDt2_" + iRow);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;

    if (IsBlank(oDt.value)) return true;
    // ---------------------------------------------------------

    // ------  Check for Holiday ------------------------------
    if (AjaxObj != null) {
        sHoliday = TaskCalendar.CheckIfHoliday(oDt.value, -1).value;
        sDt = "TaskCalendar_PlanHoliday_" + iRow;
        SetValueByID("td" + sDt, "html", sHoliday);
        SetAttributeByID("tr" + sDt, "", "display", (IsBlank(sHoliday) ? "none" : ""));
    }
    // ---------------------------------------------------------
}


// ===================== Display TnA History ======================================================
function TaskCalendar_DisplayTnAHistory(iRowType, sActivityString) {
    var arr, sStr = '', siStr = '';
    if (IsBlank(sActivityString)) return '';

    arr = sActivityString.split("|");
    if (arr.length < 5 || IsBlank(arr[0])) return '';

    siStr = "javascript:jsCallMasterForm('CAL','','" + TaskCalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[0]) + "') "

    if (getInteger(arr[2]) <= getInteger(arr[3])) {
        sStr = "Done <a class='AncHomePage' href=" + siStr + " >" + getInteger(arr[2]) + "<a/> times earlier";
    }
    else {
        sStr = "Pending <a class='ErrorMessage Bold' style='text-decoration:none' href=" + siStr + ">" + (getInteger(arr[2]) + 1 - getInteger(arr[3])) + " of " + (getInteger(arr[2]) + 1) + "<a/> times";
    }

    if (getInteger(arr[2]) > 0 && !IsBlank(arr[1]) && !IsBlank(arr[4])) {
        siStr = "javascript:jsCallMasterForm('CAL','','" + TaskCalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[4]) + "') "
        sStr += (IsBlank(sStr) ? "" : "<br />")
            + "Last done: <a class='AncHomePage' href=" + siStr + " >on " + arr[1] + "</a>"
    }

    if (arr.length > 5 && !IsBlank(arr[5])) {
        siStr = "javascript:jsCallMasterForm('CAL','','" + TaskCalendar_OptionID + "','" + iRowType + "','" + allTrim(arr[5]) + "') "
        sStr += (IsBlank(sStr) ? "" : "&nbsp;")
            + "<img style='cursor: pointer;' src='../sysImages/icon_saveall.gif' "
		            + " onclick=" + siStr + " name='imgViewEnclHistory' id='imgViewEnclHistory' />";
         +"<a class='AncHomePage' href=" + siStr + " >Last Enclosure</a>"
    }

    return sStr;

} // ================================================================================================

// ------- Open PO TnA Wizard ------------------------------
function TaskCalendar_OpenWizard(sTnARowID, iRow) {
    var sActualDt = GetValueByID('txtTaskCalendar_Actual_' + iRow);
    jsCallMasterForm('POTNAWIZ', TaskCalendar_POItemDtlRowID, TaskCalendar_OptionID, sTnARowID, sActualDt);
}
// ---------------------------------------------------------


// ------- Check And Set Actual & Start Actual Date --------
function TaskCalendar_CheckActualDate(iRow, jType) {
    var sDt, sDt2, oDt, oDt2, sCompareDt, sSetValue;
    // --- Initialize Variables --------------------------------
    if (jType > 0)
    { sDt = "TaskCalendar_StartActual_" + iRow; sDt2 = "hdTaskCalendar_StartActual2_" + iRow; }
    else
    { sDt = "TaskCalendar_Actual_" + iRow; sDt2 = "hdTaskCalendar_Actual2_" + iRow; }
    // ---------------------------------------------------------

    // ------- Check Actual Date is Valid Date ------------------
    oDt = GetObjectByID("txt" + sDt);
    if (oDt == null) return true;    

    var x1 = GetValueByID("blnGraceDay");
    var x0 = document.getElementById("chkTaskCalendar_Actual_" + iRow);
    if (x1 >= 0 && !IsBlank(oDt.value)) {
        
        var x2 = 0;
        var day_diff = x2 - x1;
        var x3;
        var date1 = (oDt.value);        
        var date2 = GetSystemDateV5(0);        
        var date3 = jsDateAdd(date2, day_diff, 0, 0);
        
        if ((date1 < date3) || date1 > date2) { alert('Actual Date is Not Valid  \n Please select a Valid Date !!'); oDt.value = ''; x0.checked = false; return false; }
    }
    
    ValidatingDateField(oDt, 0, "hd" + sDt, 0, 0);
    SetValueByID("chk" + sDt, 'chk', !IsBlank(oDt.value));

    oDt2 = GetObjectByID(sDt2);
    if (oDt2 != null && allTrim(oDt.value) == allTrim(oDt2.value)) return true;
    if (oDt2 != null) oDt2.value = oDt.value;
    
    // ------ Calculate Limit ----------------------------------


    if (!IsBlank(oDt.value) && (TaskCalendar_TnAMinDays > -1 || TaskCalendar_TnAMaxDays > -1)) {
        sSetValue = "";
        // Min Limit
        if (TaskCalendar_TnAMinDays > -1) {
            sCompareDt = jsDateAdd("", 0 - TaskCalendar_TnAMinDays, 0, 0);
            if (compareDateV5(oDt.value, sCompareDt, 0) < 0) { sSetValue = sCompareDt; }
        }
        // Max Limit
        if (IsBlank(sSetValue) && (TaskCalendar_TnAMaxDays > -1)) {
            sCompareDt = jsDateAdd("", TaskCalendar_TnAMaxDays, 0, 0);
            if (compareDateV5(oDt.value, sCompareDt, 0) > 0) { sSetValue = sCompareDt; }
        }
        // Set Date
        if (!IsBlank(sSetValue)) {
            oDt.value = sSetValue;
            SetValueByID("hd" + sDt, '', oDt.value);
            if (oDt2 != null) oDt2.value = oDt.value;
        }
        oDt.style.fontWeight = ((IsBlank(sSetValue)) ? "" : "Bold");
    }
    // ---------------------------------------------------------

//    // ------ Calculate Target End Date ------------------------
//    if (jType > 0) {
//        return TaskCalendar_CalculateTargetEndDate(iRow, 0);
//    }
//    // ---------------------------------------------------------
    return true;
}

// ------ Calculate Target End Date ------------------------
function TaskCalendar_CalculateTargetEndDate(iRow, jCalledFrom) {
    var sDt, sDtVal, sDeliveryTargetLimit, iVal;

    if (TaskCalendar_CanTarget < 1) return;

    iVal = getNumeric(GetValueByID('hdTaskCalendar_ActivityType_' + iRow, ''));
    if ('23'.indexOf(iVal) < 0) return true;

    // --- Initialize Variables -------------------------------------------------
    sDtVal = GetValueByID("txtTaskCalendar_StartActual_" + iRow);
    if (IsBlank(sDtVal))
        sDtVal = GetValueByID("txtTaskCalendar_StartTarget_" + iRow);
    if (IsBlank(sDtVal)) return true;

    sDeliveryTargetLimit = GetValueByID("txtTaskCalendar_Target_" + iRow);
    if (IsBlank(sDeliveryTargetLimit)) return true;
    // ---------------------------------------------------------

    // ------  Check Target Date Against Cap -------------------
    if (compareDateV5(sDtVal, sDeliveryTargetLimit, 0) <= 0) return true;
    // ---------------------------------------------------------

    // ------ Calculate Target Date ----------------------------
    iVal = getNumeric(GetValueByID("hdTaskCalendar_ActivityDays_" + iRow));
    if (iVal < 0) iVal = 0;
    sDtVal = jsDateAdd(sDtVal, iVal, 0, 0);
    // ---------------------------------------------------------

    // ------ Set Target Date ----------------------------------
    sDt = "TaskCalendar_Target_" + iRow;
    SetValueByID("txt" + sDt, '', sDtVal); SetValueByID("hd" + sDt, '', sDtVal);
    return TaskCalendar_CheckTargetDate(iRow, 0, jCalledFrom);
    // ---------------------------------------------------------
}
// ---------------------------------------------------------

function TaskCalendar_SetSubActivityAction(iRow, iOpt) {
    var oRd, bShow, sVal;

    oRd = GetObjectByID('rdTaskCalendar_SubActivityNextAction_' + iRow + '_' + iOpt);
    if (oRd == null) return;
    oRd.checked = true;
    SetValueByID("hdTaskCalendar_SubActivityNextAction_" + iRow, '', oRd.value);

    sVal = GetValueByID('hdTaskCalendar_SubActivityActionDs_' + iRow + '_' + iOpt);
    if (!IsBlank(sVal)) SetValueByID("hdTaskCalendar_SubActivityNextActionDs_" + iRow, '', sVal);

    bShow = getNumeric(oRd.value.substr(1)) > 0;
    SetAttributeByID('trTaskCalendar_SubActivityRemark_' + iRow, '', 'display', (bShow ? "" : "none"));
    SetAttributeByID('spnTaskCalendar_SubActivityActualDt_' + iRow, 'html', 'display', (bShow ? "" : "none"));

    if (bShow) {
        sVal = GetSystemDateV5(0);
        SetValueByID("txtTaskCalendar_SubActivityActualDt_ " + iRow, '', sVal);
        SetValueByID("hdTaskCalendar_SubActivityActualDt_ " + iRow, '', sVal);
        SetAttributeByID('txtTaskCalendar_SubActivityActualDt_' + iRow, '', 'select', '');
    }
}

function TaskCalendar_SetActualDate(iRow, jType) {
    var sDt, sVal = "";

    // --- Initialize Variables --------------------------------
    sDt = "TaskCalendar_" + ((jType > 0) ? "StartActual" : "Actual") + "_" + iRow;
    if (GetValueByID("chk" + sDt, 'chk')) sVal = GetSystemDateV5(0);
    SetValueByID("txt" + sDt, '', sVal);
    SetValueByID("hd" + sDt, '', sVal);
    SetAttributeByID("txt" + sDt, '', 'select', '');
    // ---------------------------------------------------------
}




function InsertDailyDataHeading(DailyData_Table) {
    var ObjRow = DailyData_Table.rows[0];
    
    var HeadingArray = new Array();
    if (ObjRow == undefined) {
        ObjRow = DailyData_Table.insertRow(0);
        ObjRow.setAttribute("class", "silver");
        ObjRow.setAttribute("height", "22px");
        HeadingArray = Sval.split("|");
        for (var i = 0; i < HeadingArray.length; i++) {
            var ObjCell = ObjRow.insertCell(i);

            if (i != 0) {
                ObjCell.setAttribute("class", "Bold BorderBottomSilver BorderTopSilver" + ((i != 1) ? " BorderRightSilver":""));

            }
            else {
                ObjCell.setAttribute("class", "BorderLeftSilver Bold BorderBottomSilver BorderRightSilver BorderTopSilver");
            }
            

            ObjCell.noWrap = "nowrap";
            ObjCell.setAttribute("align", "center");
            ObjCell.innerHTML = HeadingArray[i];
        }
    }
}

function OnclickDate(iDayValue, iMonthValue, iYearValue, ViewListType) {
    SetAttributeByID('dvImgLoad', '', 'display', ''); // show loading image
    setTimeout(function () { OnclickDate_Timeout(iDayValue, iMonthValue, iYearValue, ViewListType) }, 0);
}

function OnclickDate_Timeout(iDayValue,iMonthValue,iYearValue,ViewListType) {

    var BTN0 = GetObjectByID('BTN_0'); var Cal_Div_0 = GetObjectByID('monthlyCal');
    var BTN1 = GetObjectByID('BTN_1'); var Cal_Div_1 = GetObjectByID('WeeklyCal');
    var BTN2 = GetObjectByID('BTN_2'); var Cal_Div_2 = GetObjectByID('DailyCal');
    var Date_Start = new Date();
    Date_Start.setFullYear(iYearValue, iMonthValue, iDayValue);


    BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L");
    BTN1.setAttribute("class", "T_Cal_BTN");
    BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R T_Cal_BTN_ACT");
    Cal_Div_0.setAttribute("style", "display:none;");
    Cal_Div_1.setAttribute("style", "display:none;");
    Cal_Div_2.setAttribute("style", "display:block;");
    CalSelectType = 2;


    FillComboStringByID('cboStatus', sCboArrayStatus, '', '');
    FillComboStringByID('cboOrderBy', scboArraySortBy, '', '');

   
    SetValueByID('cboTaskType', 'cboidx', 0);
    SetValueByID('cboOrderBy', 'cboidx', 0);
    SetValueByID('cboOrderByStatus', 'cboidx', 0);
    SetValueByID('cboStatus', 'cboidx', (ViewListType+1));

    SetValueByID('hdTaskCalendar_CalType', '', '2');

    Bind_Daily(Date_Start,0,-1,ViewListType,0,'ASC');

    SetAttributeByID('dvImgLoad', '', 'display', 'none'); // hide loading image
}

function OnDailyTabChange() {
    SetAttributeByID('dvImgLoad', '', 'display', ''); // show loading image
    setTimeout(function () { OnDailyTabChange_Timeout() }, 0);
}

function OnDailyTabChange_Timeout() {
    //Date Param
    var sDay,sMonth,sYear;
    var iDay, iMonth, iYear;
    var BindDate = new Date(); var SelectedDate = new Date();
    sDay = GetValueByID('hd_Day', ''); sMonth = GetValueByID('hd_Month', ''); sYear = GetValueByID('hd_Year', '');
    iDay = getInteger(sDay); iMonth = getInteger(sMonth); iYear = getInteger(sYear);
    BindDate.setFullYear(iYear, iMonth, iDay);
    SelectedDate.setFullYear(iYear, iMonth, iDay);
    //Date Param

    //var BindDate = new Date(GetValueByID('hd_Descr')); //Not In Use
    //var SelectedDate = new Date(GetValueByID('hd_Descr'));//Not In Use
    var FilterTaskType = "", FilterStatus = "", SortBy="";

    var cboTaskType = GetObjectByID('cboTaskType');
    var cboStatus = GetObjectByID('cboStatus');
    var cboOrderBy = GetObjectByID('cboOrderBy');
    var cboOrderByStatus = GetObjectByID('cboOrderByStatus');

    FilterTaskType = cboTaskType.value;
    FilterStatus = cboStatus.value;
    SortBy = cboOrderBy.value;
    
    Bind_Daily(SelectedDate, 1, FilterTaskType, FilterStatus, SortBy, cboOrderByStatus.value);
    SetAttributeByID('dvImgLoad', '', 'display', 'none'); // hide loading image
}


function CheckCompeleteDate(chk, txtDate) {
    
    var chkObj = GetObjectByID(chk);
   
    var txtDateObj = GetObjectByID(txtDate);
    txtDateObj.value = ((chkObj.checked) ? GetSystemDateV5(0) : "");
    txtDateObj.focus();
}

/*:::::::::::::::::::::::::::::::::::::::::::::Daily Calendar:::::::::::::::::::::::::::::::::::::::::::::*/
/*:::::::::::::::::::::::::::::::::::::::::::::Daily Calendar:::::::::::::::::::::::::::::::::::::::::::::*/




function Fill_TaskArray(Date, T_Type, T_Status, TotalTask) {
    TaskArray.push({ Date: Date, T_Type: T_Type, T_Status: T_Status, TotalTask: TotalTask });
}

function OverDueTaskSelection(iDayValue, iMonthValue, iYearValue) {
    SetAttributeByID('dvImgLoad', '', 'display', ''); // show loading image
    setTimeout(function () { OverDueTaskSelection_Timeout(iDayValue, iMonthValue, iYearValue) }, 0);
}

function OverDueTaskSelection_Timeout(iDayValue, iMonthValue, iYearValue) {
    var Date_Start = new Date();
    Date_Start.setFullYear(iYearValue, iMonthValue, iDayValue);
    //Bind_Daily(CurDate, 0, -1,5,0,0);

    var BTN0 = GetObjectByID('BTN_0'); var Cal_Div_0 = GetObjectByID('monthlyCal');
    var BTN1 = GetObjectByID('BTN_1'); var Cal_Div_1 = GetObjectByID('WeeklyCal');
    var BTN2 = GetObjectByID('BTN_2'); var Cal_Div_2 = GetObjectByID('DailyCal');

    BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L");
    BTN1.setAttribute("class", "T_Cal_BTN");
    BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R T_Cal_BTN_ACT");

    
    Cal_Div_0.setAttribute("style", "display:none;");
    Cal_Div_1.setAttribute("style", "display:none;");
    Cal_Div_2.setAttribute("style", "display:block;");
    CalSelectType = 2;

    
      FillComboStringByID('cboStatus', sCboArrayStatus_OverDue, '', '');
      FillComboStringByID('cboOrderBy', sCboArraySortBy_OverDue, '', '');
      SetValueByID('cboTaskType', 'cboidx', 0);
      SetValueByID('cboOrderByStatus', 'cboidx', 0);
      Bind_Daily(Date_Start, 0, -1, 5, 0, 'ASC');
      SetAttributeByID('dvImgLoad', '', 'display', 'none'); // hide loading image

}


// ===================== Validate & Save Calendar ===============================================
function TaskCalendar_SaveTnA(iRow) {
    var str = '', strVal = '', iActivityType, iActivityCount = 0, bVal = false, bIsInclude, iRecords;
    
    iRecords = iRow + 1;
    if (iRow == undefined) {
        iRow = TaskCalendar_Heading_Rows;
        iRecords = TaskCalendar_Records;
    }

    for (i = iRow; i < iRecords; i++) {
//        bIsInclude = GetValueByID('chkTaskCalendar_Include_' + i, 'chk');
//        iActivityType = getNumeric(GetValueByID('hdTaskCalendar_ActivityType_' + i, ''));

//        if (bIsInclude) iActivityCount++;
//        if (getNumeric(GetValueByID('hdTaskCalendar_RowType_' + i, '')) > 50) continue;

        bVal = false;
//        if (bIsInclude) {
//            if (!TaskCalendar_CheckTargetDate(i, 0, 1)) { TaskCalendar_SetIndex(i); return false; }
//            if (!TaskCalendar_CheckActualDate(i, 0)) { TaskCalendar_SetIndex(i); return false; }

//            if ('23'.indexOf(iActivityType) >= 0) {
//                if (!TaskCalendar_CheckTargetDate(i, 1, 1)) { TaskCalendar_SetIndex(i); return false; }
//                if (!TaskCalendar_CheckActualDate(i, 1)) { TaskCalendar_SetIndex(i); return false; }
//            }
//            bVal = TaskCalendar_CheckIfTargetChanged(i);
//            if (bVal && !GetValueByID('chkTaskCalendar_EstimatedDtRevisionReason_' + i, 'chk') && IsBlank(GetValueByID('txtTaskCalendar_EstimatedDtRevisionRemarks_' + i, '')))       // Target Revised
//            {
//                alert('Activity Target has been revised.\n\nPlease specify the reason for the change.');
//                SetAttributeByID('txtTaskCalendar_EstimatedDtRevisionRemarks_' + i, '', 'focus', '');
//                TaskCalendar_SetIndex(i); return false;
//            }
//        }      // Chk Include

        str += (IsBlank(str) ? "" : "|~!");

        //TnaID & Include (2)0-1
        str += GetValueByID('hdTaskCalendar_RowID_' + i, '');   //0
//        str += '|' + ((bIsInclude) ? 1 : 0);

        // Activity(4)2-5
//        str += '|' + GetValueByID('hdTaskCalendar_ActivityDescr_' + i, '');
        str += '|' + GetValueByID('hdTaskCalendar_ActivityID_' + i, '');    //1        
        str += '|' + GetValueByID('hdTaskCalendar_ActivityType_' + i, '');  //2
        str += '|' + GetValueByID('txtTaskCalendar_ActivityRemarks_' + i, '');  //3

        // Dates(4)6-9
        str += '|' + GetValueByID('txtTaskCalendar_Target_' + i, '');       //4
        str += '|' + GetValueByID('txtTaskCalendar_StartTarget_' + i, '');  //5
        str += '|' + GetValueByID('txtTaskCalendar_Actual_' + i, '');       //6
        str += '|' + GetValueByID('txtTaskCalendar_StartActual_' + i, '');  //7

        // Responsibility(2) 10-11
        str += '|' + GetValueByID('cboTaskCalendar_Responsibility_' + i, '');       //8
        str += '|' + GetValueByID('cboTaskCalendar_JointResponsibility_' + i, '');  //9

//        //Item Material(6) 12-17
//        str += '|' + GetValueByID('hdTaskCalendar_ItemTypeID_' + i, '');
//        str += '|' + GetValueByID('hdTaskCalendar_ItemTypeDescr_' + i, '');
//        str += '|' + GetValueByID('hdTaskCalendar_CategoryID_' + i, '');
//        str += '|' + GetValueByID('hdTaskCalendar_CategoryDescr_' + i, '');
//        str += '|' + GetValueByID('hdTaskCalendar_MaterialID_' + i, '');
//        str += '|' + GetValueByID('hdTaskCalendar_MaterialDescr_' + i, '');

        // Qty(2) 18-19
        str += '|' + GetValueByID('txtTaskCalendar_ReqdQty_' + i, '');      //10
        str += '|' + GetValueByID('txtTaskCalendar_ProdCapacity_' + i, ''); //11

        //Remarks & Holiday(5) 20-24
//        str += '|' + GetValueByID('tdTaskCalendar_TargetHoliday_' + i, 'html');
//        str += '|' + GetValueByID('tdTaskCalendar_StartTargetHoliday_' + i, 'html');
        str += '|' + GetValueByID('txtTaskCalendar_PlanDt_' + i, '');           //12
        str += '|' + GetValueByID('tdTaskCalendar_PlanHoliday_' + i, 'html');   //13
        str += '|' + GetValueByID('cboTaskCalendar_SubTeamMember_' + i, '');    //14

        //Revision(2) 25-26
//        str += '|' + GetValueByID('chkTaskCalendar_EstimatedDtRevisionReason_' + i, 'nchk');
//        str += '|' + GetValueByID('txtTaskCalendar_EstimatedDtRevisionRemarks_' + i, '');

        // Sub Activity(7) 27-33
        str += '|' + GetValueByID('hdTaskCalendar_SubActivityID_' + i, '');             //15
        str += '|' + GetValueByID('txtTaskCalendar_SubActivityEstimatedDt_' + i, '');   //16
        str += '|' + GetValueByID('txtTaskCalendar_SubActivityActualDt_' + i, '');      //17
        str += '|' + GetValueByID('hdTaskCalendar_SubActivityNextAction_' + i, '');     //18
        str += '|' + GetValueByID('txtTaskCalendar_SubActivityNextActionRemarks_' + i, ''); //19
        str += '|' + GetValueByID('hdTaskCalendar_SubActivityNextActionDs_' + i, '');   //20
        str += '|' + GetValueByID('hdTaskCalendar_SubActivityDeleteLastAction_' + i, '');   //21

        // Re-Submit(1) 34
        str += '|' + GetValueByID('chkTaskCalendar_Resubmit_' + i, 'nchk'); //22

        // Common Activity(1) 35
        str += '|' + getInteger(GetValueByID('hdTaskCalendar_CommonActivity_' + i));    //23

        // Machine Qty 36
        str += '|' + getInteger(GetValueByID('txtTaskCalendar_MachineQty_' + i));   //24

        // blnCanActual / blnCanActualSys
        str += '|' + getInteger(GetValueByID('hdTaskCalendar_blnCanActual_' + i));  //25
        str += '|' + getInteger(GetValueByID('hdTaskCalendar_blnCanActualSys_' + i));   //26
    }

    SetValueByID('hdTaskCalendar_Save', '', str);
    return true;
}
// ============================================================================================== /

function Task_Update(objChk, objCDate, Row, Task_RowID, Task_TypeID, objImgUpd) {
    var DateObj;
    if (Task_TypeID == "1")
        DateObj = GetObjectByID(objCDate);

    var ChkObj = GetObjectByID(objChk);
    //var img_txtDate = GetObjectByID("img_"+ objCDate);

    var Div_TStatus = GetObjectByID('Div_TStatus_' + Row);

    var UpdImgObj = GetObjectByID(objImgUpd);

    var TxtRemarkObj;
    var TxtRemark="";

    if (Task_TypeID == "1") {
        if (ChkObj.checked == false) {
            alert('Please Select Complete Checkbox!');
            return false;
        }

        if (IsBlank(DateObj.value)) {
            alert('Task Complete Date Can not be Blank!');
            DateObj.focus();
            return false;
        } 
    }

    if (Task_TypeID == "0") {

        TaskCalendar_SaveTnA(Row);

//        TxtRemarkObj = GetObjectByID('txtRemark_' + Row);
//        TxtRemark = TxtRemarkObj.value;
    }




    var sUpdateData = TaskCalendar.Update_Task(Task_RowID, GetValueByID(objCDate), Task_TypeID, GetValueByID('hdTaskCalendar_Save'), GetValueByID('hdTaskCalendar_User')).value;
    if (sUpdateData == "Y") {
        
        var DailyData_Table = GetObjectByID('tblDaily_Data');

        var RowDel = DailyData_Table.rows[Row];
        if (Task_TypeID == "1" || GetValueByID('txtTaskCalendar_Actual_' + Row) != '')
            DailyData_Table.deleteRow(RowDel);

        if (Task_TypeID == "1") {
            DateObj.setAttribute("disabled", true);
            ChkObj.setAttribute("disabled", true);
        }

//        if (Task_TypeID == "0") {
//            TxtRemarkObj.setAttribute("disabled", true);
//        }
        //img_txtDate.setAttribute("onclick", "");
       
        //img_txtDate.setAttribute("style", "display:none");
        
        UpdImgObj.setAttribute("style", "display:none");
        

        Div_TStatus.innerHTML = "";
        Div_TStatus.innerHTML = "Completed";

        alert("Task Completed Successfully!");
    }
    

    

}

function AsOnDateTaskSelection(iDayValue, iMonthValue, iYearValue) {    
    SetAttributeByID('dvImgLoad', '', 'display', ''); // show loading image
    setTimeout(function () { AsOnDateTaskSelection_Timeout(iDayValue, iMonthValue, iYearValue) }, 0);
}
function AsOnDateTaskSelection_Timeout(iDayValue,iMonthValue,iYearValue) {
    var Date_Start = new Date();
    Date_Start.setFullYear(iYearValue, iMonthValue, iDayValue);
    //Bind_Daily(CurDate, 0, -1,5,0,0);

    var BTN0 = GetObjectByID('BTN_0'); var Cal_Div_0 = GetObjectByID('monthlyCal');
    var BTN1 = GetObjectByID('BTN_1'); var Cal_Div_1 = GetObjectByID('WeeklyCal');
    var BTN2 = GetObjectByID('BTN_2'); var Cal_Div_2 = GetObjectByID('DailyCal');

    BTN0.setAttribute("class", "T_Cal_BTN T_Cal_BTN_L");
    BTN1.setAttribute("class", "T_Cal_BTN");
    BTN2.setAttribute("class", "T_Cal_BTN T_Cal_BTN_R T_Cal_BTN_ACT");


   
    Cal_Div_0.setAttribute("style", "display:none;");
    Cal_Div_1.setAttribute("style", "display:none;");
    Cal_Div_2.setAttribute("style", "display:block;");
    CalSelectType = 2;


    FillComboStringByID('cboStatus', sCboArrayStatus, '', '');
    FillComboStringByID('cboOrderBy', scboArraySortBy, '', '');

    SetValueByID('cboTaskType', 'cboidx', 0);
    SetValueByID('cboOrderByStatus', 'cboidx', 0);

    Bind_Daily(Date_Start, 0,-1, -1, 0, 'ASC');
    SetAttributeByID('dvImgLoad', '', 'display', 'none'); // hide loading image

}

function MonthChange() {
    if (TXTValidYear()) {
        var BTNNX = GetObjectByID('Anchor_Next'); var BTNPR = GetObjectByID('Anchor_Previous');
        BTNNX.setAttribute("style", "visibility:visible")
        BTNPR.setAttribute("style", "visibility:visible")
        var GetMonth = getInteger(GetValueByID('cboMonth', 'vcbo'));
        var GetYear = getInteger(GetValueByID('TxtYear', ''));
        SetValueByID('hd_Month', '', GetMonth);
        SetValueByID('hd_Year', '', GetYear);
        OnCalType_Change(0);
        // T_CalendarBind(GetMonth + 1, GetYear);
        jsC1Window_Hide("c1WinControl");
    }
}

function OpenC1Window() {
    SetValueByID('cboMonth', '', GetValueByID('hd_Month'));
    SetValueByID('TxtYear', '', GetValueByID('hd_Year'));
    jsC1Window_ShowWithOutUrl("c1WinControl", "", "Search", 1, false, false, 300, 170);
}
function CloseC1Window() {
    jsC1Window_Hide("c1WinControl");
}
function TXTValidYear() {
    var sGetYear = GetValueByID('TxtYear', '');
    var GetYear = getInteger(GetValueByID('TxtYear', ''));
    var ValidDiv = GetObjectByID('DivValidation');
    ValidDiv.innerHTML = "";
    if (sGetYear.trim().length < 4) {
        //SetValueByID('TxtYear', '', GetValueByID('hd_Year'));
        ValidDiv.innerHTML = "Enter Valid Year!";
        return false;
    }
    else if (GetYear < 1900) {
        ValidDiv.innerHTML = "Enter Valid Year!";
        return false;
    }
    else if (GetYear > 2099) {
        ValidDiv.innerHTML = "Enter Valid Year!";
        return false;
    }
   

    return true;
}

function OnUserChange() {
    var arr, sVal;

    SetValueByID('hdTaskCalendar_User', '', GetValueByID('cboTeam', 'vcbo'));
    SetAttributeByID('dvImgLoad', '', 'display', '');
    SetAttributeByID('imgLoad', '', 'focus', '');
    setTimeout(function () {
        sVal = TaskCalendar.Load_OverDue_Pending(GetValueByID('hdTaskCalendar_User')).value;
        arr = sVal.split("!");
        SetValueByID('ancOverdue', 'html', (arr.length > 0 ? '[' + arr[0] + ' task overdue as on date.]' : ''));
        SetValueByID('ancPending', 'html', (arr.length > 1 ? '[' + arr[1] + ' task pending as on date.]' : ''));
    }, 0);

    OnCalType_Change(GetValueByID('hdTaskCalendar_CalType'), 0);
}
//  function removeRow(input) {
////      document.getElementById('content').removeChild(input.parentNode);
//  }






