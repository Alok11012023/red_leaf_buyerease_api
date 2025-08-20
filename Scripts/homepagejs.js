// ================== Time Ticker Functions ================================================
var serverDate, intNoOfTimes=0;
days = new Array(7)
days[1] = "Sun";
days[2] = "Mon";
days[3] = "Tue"; 
days[4] = "Wed";
days[5] = "Thu"; 
days[6] = "Fri";
days[7] = "Sat";
months = new Array(12)
months[1] = "Jan.";
months[2] = "Feb.";
months[3] = "Mar.";
months[4] = "Apr.";
months[5] = "May";
months[6] = "Jun.";
months[7] = "Jul.";
months[8] = "Aug.";
months[9] = "Sep.";
months[10] = "Oct."; 
months[11] = "Nov.";
months[12] = "Dec.";	

function TimeTicker()
{
		//CalcDateTime(0,'s');
		CalcDateTime(0,'l');
		CalcDateTime(1,'z');
		CalcDateTime(2,'z');
		window.setTimeout("TimeTicker()", 60000);
}

function SetServerDate(year, month, day, hour, minute, sec)
	{
		serverDate = new Date(year, month, day, hour, minute, sec);
	}

function CalcDateTime(jIndex,Type)
	{
		var today, now, arr,sVal;
		switch (Type) {
			case 'l':			// Local Time
				today = new Date();
				FormatDateTime(today,jIndex);
				break;
		case 'z': 		// Zone 
		        sVal = GetValueByID('hdValue_' + jIndex, '')
		        if(IsBlank(sVal)) return;
		        arr = sVal.split('|');
		        now = new Date();
		        today = new Date(now.getTime() + (now.getTimezoneOffset() * 60 * 1000) + (((arr[2] == undefined) ? 0 : arr[2]) * 60 * 60 * 1000))
		        FormatDateTime(today, jIndex);
		        break;
	    default:			// case 's' - Server Time
			    if(intNoOfTimes>0)
				    serverDate.setMinutes(serverDate.getMinutes()+1)
			    FormatDateTime(serverDate,jIndex);
			    intNoOfTimes=intNoOfTimes+1;
			    break;
			}
	}

function FormatDateTime(dDateTime, jIdx)
	{
		var hrs=0,mts ='', sVal;

		sVal = days[dDateTime.getDay() + 1] + ", " + months[dDateTime.getMonth() + 1] + " " + dDateTime.getDate() + ", " + dDateTime.getFullYear();
		SetValueByID('txtDate_' + jIdx, '', sVal);

		if (GetObjectByID('txtTime_' + jIdx) != null) {
		        sVal = 0;
                hr=0;
				hrs = dDateTime.getHours();
				mts = dDateTime.getMinutes();
				mts = ( (mts<10) ? ("0" + mts) : mts );
				if (hrs >= 12) sVal = (hrs - 12) + ":" + mts + "PM";
				else sVal = hrs + ":" + mts + "AM";
				SetValueByID('txtTime_' + jIdx, '', sVal);
				
			}
	}

function SelectTimeZone(jIndex, jWebRoot)
	{
		var txtText, txtID;
        txtID="hdValue_" + jIndex + "";
		txtText="txtHiddenCaption_"+ jIndex +"";
		window.open(jWebRoot + "/helps/HelpForm.aspx?HelpNo=222&IdField="+txtID+"&TextField="+txtText+"&TextAlso=T&SearchOn=","","toolbars=no, scrollbars, status=no, width=360, height=400"); 
	}

function SetTimeZone(jIndex, objAJAX)
	{
	    var sTxtHidden = GetValueByID('txtHiddenCaption_' + jIndex,'');
	    if (IsBlank(sTxtHidden)) return;
		var arr, str;
		SetValueByID('txtZone_' + jIndex, '', sTxtHidden);
		SetValueByID('txtHiddenCaption_' + jIndex, '', '');
		str = GetValueByID('hdValue_' + jIndex, '');
		arr = str.split("|");
		retval = objAJAX.SaveTimeZones(jIndex, arr[3]);
		CalcDateTime(jIndex,'z');
	}

// ================ END - Time Ticker Functions ============================================

// ================== News Related Functions ===============================================
function EditGenDef(jWebRoot, jGenID, jGenTypeID)
    {
        var strVal='';
		
        strVal = jWebRoot + '/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID=&pRowID=&GenTypeID='+jGenTypeID+'&OptionID=301085000';
        window.open(strVal,"_blank","toolbar=no, status, scrollbar, width=600, height=400");
				
        return;
    }
// ================ END - News Related Functions ===========================================

// ================== Navigation Functions =================================================
function LoadLink( jID1, jParam1, jParam2, jParam3)
	{
		switch (jID1) {
			case 1:					// Company Info
					window.open("Master/Company/CompanyInfo.aspx","_blank","toolbar=no, status=yes, scrollbars");
					break;
			case 2:					// Contact
					window.open("Master/AssociateMaster/AddressDetail.aspx?&GenTypeID=10&OptionId=301052000&AssoType=04&AssoID="+jParam1+"&Mode=0&pRowID="+jParam1+"","_blank","toolbar=no, status=yes, scrollbars");
					break;
			case 3:					// User
					window.open("Master/UserMaster/UserEntry.aspx?OptionID=&UserID="+jParam1+"","_blank","toolbars=no, scrollbars, status");
					break;
		    case 4:					// Change Password
				    window.open("Helps/SetPassword.aspx?OptionID=&UserID="+jParam1+"","_blank","toolbars=no, scrollbars, status");
				    break;
			case 5:					// Contact
					window.open("Master/AssociateMaster/ContactDetail.aspx?&GenTypeID=10&OptionId=301052000&AssoType=04&AssoID="+jParam1+"&Mode=0&pRowID="+jParam2+"","Addres_Details","toolbars=no, scrollbars, status");
					break;
			case 6:					// Community
					window.open("Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssoType=04&AssoID="+jParam1+"&Mode=0","_blank","toolbar=no, status=yes, scrollbars");
					break;
			case 51:				    // FAQs
			case 52:				    // Downloads
			    if(document.all.ifrBody == null)
			        parent.location = 'DashboardNav.aspx?LinkType=L&LinkID=' + jID1;
				else document.all.ifrBody.src = "ProductInfo/FAQ/FAQs.aspx?OpenMode=1&PageType="+jID1;
				break;
			case 55:				    // Catalog
			    if(document.all.ifrBody == null)
			        parent.location = 'DashboardNav.aspx?LinkType=L&LinkID=' + jID1;
			    else document.all.ifrBody.src = "PreSales/Catalog/ProductCatalog.aspx?OpenMode=1&PageType=" + jID1;
				break;
			case 20:				// About BuyerEase
				window.open("http://www.BuyerEase.com" + ( jParam1=="" ? "" : "/" + jParam1));
				break;
            case 57: 			// Support URL, Redirect to salesmantra URL
                window.open("http://205.147.97.35/sfa/servicecustomers/WebComplaintFormWithoutSession.jsp");
                break;
			case 21:				// About Company
				window.open("http://www.fsltechnologies.com");
				break;

			case 91:				// Open URL
				window.open(jParam1);
				break;

            //			case 92:				// Open Form
            //				OpenFormParam(jParam1, jParam2, jParam3);
            //				break;

			case 76:				// Contact Us
				window.open("ProductInfo/ContactUs.aspx","winContact","toolbars: no; scrollbars: yes; status: yes");
				// document.all.ifrBody.src = "ProductInfo/ContactUs.aspx";
				break;

            case 77:
                jsC1Window_Show("ProductInfo/Disclaimer.aspx?", 'Disclaimer', 1, false, false, 400, 400);
                break;

            case 78:
                if (document.all.ifrBody == null)
                    parent.location = 'DashboardNav.aspx?LinkType=L&LinkID=' + jID1;
                else document.all.ifrBody.src = "ProductInfo/TermsOfService.aspx?";
                break;
			case 99:				// Logout
				document.all.ancLogout.click();
				break;
            case 100: 				// Company Info For Show Header Footer By Deepak(22June2015)
                window.open(jParam1 + "/Master/Company/CompanyInfo.aspx", "_blank", "toolbar=no, status=yes, scrollbars");
               break;
           case 102: 				// Contact Us
               if (getInteger(jParam2) > 0) {
                   window.open("ProductInfo/ContactUs.aspx", "winContact", "toolbars: no; scrollbars: yes; status: yes");
               }
               else {
                   parent.location = jParam1 + '/Buyer/EnquryFrm.aspx';
               }
               break;
           case 103: 				// Master Setting
               parent.location = jParam1 + '/ModuleDashboard.aspx?ModuleID=405&ModduleDs=System Configuration&param=';
               break;
           case 111: // Buyer Registration Form
               parent.location = jParam1 + '/Buyer/EnquryFrm.aspx';
               break;
           case 112: 			    // Buyer Login Form
               parent.location = jParam1 + '/Buyer/BuyerLogin.aspx?redirectUrl=&sPageID=' + jParam2;
               break;
           case 113: 			    // Buyer Order History
               parent.location = jParam1 + '/Buyer/BuyerOrderHistory.aspx';
               break;
           case 114: 			    // Buyer Profile
               parent.location = jParam1 + '/Buyer/EnquryFrm.aspx?OpenMode=3&pRowID=' + jParam2;
               break;
           case 115: 				// Change Password
               window.open(jParam1 + "/Helps/SetPassword.aspx?OptionID=&UserID=&BuyerID=" + jParam2 + "", "_blank", "toolbars=no, scrollbars, status");
               break;

           case 150: 			    // Genearal Detail Open in DashBoard (Modular View)
               if (document.all.ifrBody == null)
                   parent.location = 'DashboardNav.aspx?LinkType=L&LinkID=' + jID1;
               else document.all.ifrBody.src = "Master/General/GenFrame.aspx?GenTypeID=05&OptionID=301085000&OpenMode=1";
               break;
           case 151: 			    // Task Calendar
               window.open(jParam1 + "/TaskCalendar.aspx?Optionid=301093000&param=&OpenMode=9");
               break;
			case 16:				// Home Page
			    parent.location = jParam1 + '/MyDashboard.aspx';
				break;
			case 17:				// Home Page
			    parent.location = jParam1 + '/LoginPage.aspx';
				break;
            
            default:				// Buyer Ease - Content Page
                document.all.ifrBody.src = "MyDashboard.aspx";
			}
	}

	function OpenFormParam(jURL, OpenMode, UserParam, OptID, jLinkType) {
	    if (IsBlank(jURL)) return;
	    if (jLinkType == null) jLinkType = 'O';
	    switch (OpenMode) {
	        case 1:             // Lower iFrame
	            if (document.all.ifrBody == null)
	                parent.location = 'DashboardNav.aspx?LinkType=' + jLinkType + '&LinkID=' + OptID;
	            else document.all.ifrBody.src = jURL + "&param=" + UserParam + "&OpenMode=" + OpenMode + "";
	            //window.location= jURL +"&param="+UserParam+"&OpenMode="+OpenMode+"" ;
	            break;
	        case 2:             // Parent Window
	            window.location = jURL + "&param=" + UserParam + "";
	            break;
	        default:             // Open in New Window
	            window.open(jURL + "&param=" + UserParam + "&OpenMode=" + OpenMode + "");
	            break;
	    }
	}

	function OpenDownload(jFile)
		{
			var winobj;
			winobj = window.open(jFile);
			winobj.focus();
}

function LoginUserdtl(divWelcome, divlastLogin) {
    var Obj1 = document.getElementById(divWelcome);
    var Obj2 = document.getElementById(divlastLogin);
    if (!Obj1 || !Obj2) { return false; }
    setInterval(function () {
        if (Obj1.style.display == 'none') {
            Obj1.style.display = 'block';
            Obj2.style.display = 'none';

        } else {

            Obj1.style.display = 'none';
            Obj2.style.display = 'block';
        }
    }, 4000);
}

// ================ END - Navigation Functions =============================================

