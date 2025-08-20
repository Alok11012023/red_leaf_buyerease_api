function GenerateTNAAlert() {
    DisplayMailLog("&nbsp;<span class='question Bold'>&nbsp;&nbsp;Initializing TNA Mail Object....</span>");
    var retVal, arrRet;
    retVal = ProcessMail.PrepareToSendTNA();
    arrRet = retVal.value.split("|");
    if (getNumeric(arrRet[0]) == 1) {
        DisplayMailLog("&nbsp;<span class='ErrorMessage'>" + arrRet[1] + "</span><br />");
        DisplayMailLog("<br />&nbsp;<span class='ErrorMessage Bold'>Process Aborted.</span><br />");
        return;
    }
    DisplayMailLog("&nbsp;<span class='question'>" + arrRet[1] + " TNA alerts pending to Send.</span><br /><br />");
    // ------------- Run --------------------------------
    var iProcessError = 0, iMailError = 0;
    while (1) {
        iProcessError = ShowNextTNAAlert();  if (iProcessError != 0) break;
       
        if(iProcessError == 0) {
            iMailError = GenerateTNAAlertAndSend();
            if (iMailError == 0) { continue; } else { break; }
        }
        //if (iProcessError == 0 || iProcessError == 7) ProcessMail.UpdateReportDone()
    }
     //------------- Stop -------------------------------
   ProcessMail.ProcessComplete();
   // --------------------------------------------------
}


function ShowNextTNAAlert() {
    var jString = '';
    var retVal = ProcessMail.FetchNextTNAAlert();
    var arrRet = retVal.value.split("|");
   
    switch (getNumeric(arrRet[0])) {
        case 0:             // Show Report Details
            jString = "&nbsp;&nbsp;<span class='question'>"
                            + arrRet[1] + ". "
                            + "Generating TNA alert. " + arrRet[3] + "</span>";
            DisplayMailLog(jString);
            break;
        case 9:             // Job Over
            DisplayMailLog("<br />&nbsp;&nbsp;<span class='question Bold'>" + arrRet[1] + " out of " + arrRet[2] + " TnA alerts are successfully generated & sent.</span><br />");
            break;
        default:             // Error
            DisplayMailLog("&nbsp;<span class='ErrorMessage'>" + arrRet[1] + "</span><br /><br />");
            DisplayMailLog("&nbsp;<span class='ErrorMessage Bold'>Process Aborted.</span><br />");
            break;
    }
    return getNumeric(arrRet[0]);
}
function GenerateTNAAlertAndSend() {
    var retVal = ProcessMail.GenerateTNAAlertAndSend();
    var arrRet = retVal.value.split("|");
    if (getNumeric(arrRet[0]) == 0)
        DisplayMailLog("...&nbsp;<span class='question'>mail sent.</span><br />");
    else DisplayMailLog("...&nbsp;<span class='ErrorMessage'>" + arrRet[1] + ".</span><br />");
    return getNumeric(arrRet[0]);
}