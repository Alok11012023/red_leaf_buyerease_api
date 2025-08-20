<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.JobScheduling" CodeFile="JobScheduling.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrJobScheduling" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">

    function DoTheJOB(oBtn, jIdx, jJobID, jSch)
        {
            oBtn.disabled = true;
            var intHours=1, jRtnVal, jMsg;
            if(jSch > 0 && document.Form1.txtHours != null) {
                    if (document.Form1.txtHours.length > 0 )
                        intHours = document.Form1.txtHours[jIdx].value ;
                    else
                        intHours = document.Form1.txtHours.value ;
                }

            jRtnVal = JobScheduling.DoAJob('<%=strConfigSubID%>',jJobID,jSch,intHours).value;
            if (jRtnVal == null) {
                    oBtn.disabled = false;
                    return;
                }

            jMsg = GetErrorMessage(jRtnVal);
            tdErrMsg.innerHTML = jMsg;
            tdErrMsg.style.display = (IsBlank(jMsg) ? 'none' : '');

            setTimeout('SetJobStatus('+jIdx+',"'+jJobID+'",'+jSch+')',1000);

        }

        function GetErrorMessage(jErrorCode)
            {
                var str ='';
                switch (getInteger(jErrorCode)) {
                    case 0:     
                            str = '';
                            break;
                    case -1:
                            str = 'Process Configuration is incorrect';
                            break;
                    case -7:
                            str = 'Cannot Create the process';
                            break;
                    case -10:
                            str = 'COuld not save the schedule';
                            break;
                    case -11:
                            str = 'Process is Already Running. Cannot re-start';
                            break;
                    case -17:
                            str = 'Cannot Delete the process';
                            break;
                    default:
                            str = 'Unknown Error';
                            break;
                    }
                return str
            }

    function SetJobStatus(jIdx, jJobID, jSch)
        {
            var jRtnVal, objBtn;
            jRtnVal = JobScheduling.GetJobStatus(jJobID,jSch).value;
            if (jRtnVal == null) return;
            
            objBtn = eval('document.Form1.' +( (jSch>0) ? 'btnSchedule' : 'btnRunNow') );
            if(objBtn == null) return;
            if(objBtn.length != null) objBtn = objBtn[jIdx];
            
            objBtn.disabled = getInteger(jRtnVal) > 0;
            if(getInteger(jRtnVal) > 0) {
                    objBtn.value = 'Running';
                setTimeout('SetJobStatus('+jIdx+',"'+jJobID+'",'+jSch+')',1000);
                }
                else objBtn.value = ( (jSch>0) ? 'Schedule' : 'Run Now');
            
        }

    function CheckAllJobStatus()
        {
            if(document.Form1.hdJobID == null) return;
            var i;
            if(document.Form1.hdJobID.length == null) {
                    if( getInteger(document.Form1.hdintSchedule.value) > 0)
                        SetJobStatus(0, document.Form1.hdJobID.value, 1);
                    if( getInteger(document.Form1.hdintRunNow.value) > 0)
                        SetJobStatus(0, document.Form1.hdJobID.value, 0);
                }
                else {
                    for(i=0;i<document.Form1.hdJobID.length;i++) {
                            if( getInteger(document.Form1.hdintSchedule[i].value) > 0)
                                SetJobStatus(i, document.Form1.hdJobID[i].value, 1);
                            if( getInteger(document.Form1.hdintRunNow[i].value) > 0)
                                SetJobStatus(i, document.Form1.hdJobID[i].value, 0);
                        }
                }
        }

	function pload()
		{
		    CheckAllJobStatus();
		}
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
		    <%
                DisplayContents()
            %>
		</form>
	</body>
</html>
