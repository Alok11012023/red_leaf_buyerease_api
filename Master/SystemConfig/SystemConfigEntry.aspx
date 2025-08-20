<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigEntry" CodeFile="SystemConfigEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server" >
    <script type="text/javascript" language="javascript">

        function ResetLoadDefault(jMainID)
            {
			    if(!confirm('This shall remove the settings and load factory defaults.\n\nPlease confirm?')) return;
			    
			    document.Form1.hdGroupMainID.value = jMainID;
			    document.Form1.btnDelete.click();
            }		

        //--------- Code Configuration -------------------------------------------
		function Save77CodeConfiguration()
			{
                var i, strAllCodeConfigString='', jFldSep='!~|';

                if(document.Form1.hdMainID == null) return;

                if(document.Form1.hdMainID.length == null)
                        {
                            strAllCodeConfigString = document.Form1.hdMainID.value
		                                + jFldSep + document.Form1.hdSubID.value
		                                + jFldSep + ( (document.Form1.chkIsFeedable.checked) ? 1 : 0)
		                                + jFldSep + document.Form1.txturFieldName.value
		                                + jFldSep + document.Form1.txtStartSrNo.value                                        
                                        + jFldSep + document.Form1.txtSrNoPrefix.value   
		                                + jFldSep + SaveCodeConfigurationFieldList(document.Form1.hdSubID.value) ;
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.hdMainID.length;i++)
                                {
		                            strAllCodeConfigString += ( IsBlank(strAllCodeConfigString) ? "" : "|~!")
		                                + document.Form1.hdMainID[i].value
		                                + jFldSep + document.Form1.hdSubID[i].value
		                                + jFldSep + ( (document.Form1.chkIsFeedable[i].checked) ? 1 : 0)
		                                + jFldSep + document.Form1.txturFieldName[i].value
		                                + jFldSep + document.Form1.txtStartSrNo[i].value                                        
                                        + jFldSep + document.Form1.txtSrNoPrefix[i].value  
		                                + jFldSep + SaveCodeConfigurationFieldList(document.Form1.hdSubID[i].value);
                                        
                               }
                        }
                document.Form1.hdSaveDtl.value = strAllCodeConfigString;
			    document.Form1.btnUpdate.click();
			}
		function SaveCodeConfigurationFieldList(jFldSuffix)
			{
                var j, strAllCodeConfigFieldString='', jFldSubSep='~|~';

			    var objChkBox, objFldSubID, objCbo, objSeqNo, objSep;
			    var objChkBox = eval('document.Form1.chkSeriesFor' + jFldSuffix);
                if(objChkBox == null) return '';
			    objFldSubID = eval('document.Form1.hdFldSubID' + jFldSuffix);
			    objCbo = eval('document.Form1.cboSrNo' + jFldSuffix);
			    objSeqNo = eval('document.Form1.txtSeq' + jFldSuffix);
			    objSep = eval('document.Form1.txtSep' + jFldSuffix);

                if(objFldSubID == null) return;

                if(objFldSubID.length == null)
                        {
                            strAllCodeConfigFieldString = objFldSubID.value
		                                + jFldSubSep + ( (objChkBox.checked) ? 1 : 0)
		                                + jFldSubSep + objCbo.value
		                                + jFldSubSep + objSeqNo.value
		                                + jFldSubSep + objSep.value; 
                        }
                    else
                        { 
                            for(j=0;j<objFldSubID.length;j++)
                                {
		                            strAllCodeConfigFieldString += ( IsBlank(strAllCodeConfigFieldString) ? "" : "|~|")
		                                + objFldSubID[j].value
		                                + jFldSubSep + ( (objChkBox[j].checked) ? 1 : 0)
		                                + jFldSubSep + objCbo[j].value
		                                + jFldSubSep + objSeqNo[j].value
		                                + jFldSubSep + objSep[j].value; 
                                }
                        }
			    return strAllCodeConfigFieldString;
			}
		function ShowSysTree(jTreeID)
            {
                ShowTree(jTreeID);

//                var objEx, objExMain;
//                objEx = eval('document.all.exMain' +jTreeID+ '');
//                objExMain = eval('document.all.exMainFeed' +jTreeID+ '');
//                alert(document.all.exMain71 +'\n'+ jTreeID +'|\n'+ objEx +'\n'+ objExMain);
//                if(objEx == null || objExMain == null) return;                

//                var jShow = GetDisplayStyle(objEx);
//                SetDisplayStyle(objExFeed, jShow);
            }
		function Reset77CodeConfiguration()
			{
			    if(confirm('This shall remove all settings and load factory defaults.\n\nPlease confirm?'))
			        document.Form1.btnDelete.click();
			}
		function SetCodeConfigFormula(jIdx, IsLink)
			{
                var IsFeedable=false, jMainSubID='';
                if(document.Form1.chkIsFeedable == null) return;
                
                if(document.Form1.chkIsFeedable.length == null)
                        {
                            if(IsLink) SetCheckBox(document.Form1.chkIsFeedable);
                            IsFeedable = document.Form1.chkIsFeedable.checked;
                            jMainSubID = document.Form1.hdMainID.value + document.Form1.hdSubID.value;
                        }
                    else
                        {
                            if(IsLink) SetCheckBox(document.Form1.chkIsFeedable[jIdx]);
                            IsFeedable = document.Form1.chkIsFeedable[jIdx].checked;
                            jMainSubID = document.Form1.hdMainID[jIdx].value + document.Form1.hdSubID[jIdx].value;
                        }
                objExFeed = eval('document.all.exMainFeed'+jMainSubID);
                SetDisplayStyle(objExFeed, !IsFeedable);
			}

		function SetCodeConfigFieldSelection(jFldSuffix, jIdx, IsLink)
			{
			    var objChkBox, objCbo, objSeqNo, objSep;
			    var objChkBox = eval('document.Form1.chkSeriesFor' + jFldSuffix);
                if(objChkBox == null) return;
			    objCbo = eval('document.Form1.cboSrNo' + jFldSuffix);
			    objSeqNo = eval('document.Form1.txtSeq' + jFldSuffix);
			    objSep = eval('document.Form1.txtSep' + jFldSuffix);

                if(document.Form1.chkIsFeedable.length == null)
                        {
                            if(IsLink) SetCheckBox(objChkBox);
                            if(objCbo != null) objCbo.style.visibility = (objChkBox.checked ? '' : 'hidden');
                            if(objSeqNo != null) objSeqNo.style.visibility = (objChkBox.checked ? '' : 'hidden');
                            if(objSep != null) objSep.style.visibility = (objChkBox.checked ? '' : 'hidden');
                        }
                    else
                        {
                            if(IsLink) SetCheckBox(objChkBox[jIdx]);
                            if(objCbo != null && objCbo[jIdx] != null) objCbo[jIdx].style.visibility = (objChkBox[jIdx].checked ? '' : 'hidden');
                            if(objSeqNo != null && objSeqNo[jIdx] != null) objSeqNo[jIdx].style.visibility = (objChkBox[jIdx].checked ? '' : 'hidden');
                            if(objSep != null && objSep[jIdx] != null) objSep[jIdx].style.visibility = (objChkBox[jIdx].checked ? '' : 'hidden');
                        }
			}

            // Function for checking text exists for only 2 characters done by Amit Tiwari On 19-Dec-2014
            function ValidateText(inputtext)
            {
                var text = /^[A-Za-z]+$/;
                
                if(inputtext.value.match(text))
                {
                    return true;
                }
                else
                {
                    alert("Enter only characters!");
                    return false;
                }
            }
        //--------- End - Code Configuration -------------------------------------

        //--------- Team Structure -----------------------------------------------
        function SetTeamName(jIdx)
            {
                if(document.Form1.hdMainID == null) return;

                if(document.Form1.hdMainID.length == null)
                        {
                            document.Form1.txturFieldName.readOnly = !document.Form1.chkIsApplicable.checked
                            document.Form1.txturFieldName.style.visibility = (document.Form1.chkIsApplicable.checked ? '' : 'hidden');
                        }
                    else
                        { 
                            document.Form1.txturFieldName[jIdx].readOnly = !document.Form1.chkIsApplicable[jIdx].checked;
                            document.Form1.txturFieldName[jIdx].style.visibility = (document.Form1.chkIsApplicable[jIdx].checked ? '' : 'hidden');
                        }
            }
		function Save35RolesNResponsibilities()
			{
                var i, strAllRolesNResponsibilities='', jFldSep='!~|';

                if(document.Form1.hdMainID == null) return;

                if(document.Form1.hdMainID.length == null)
                        {
                            strAllRolesNResponsibilities = document.Form1.hdMainID.value
                                + jFldSep + document.Form1.hdSubID.value
                                + jFldSep + ( (document.Form1.chkIsApplicable.checked) ? 1 : 0)
                                + jFldSep + document.Form1.txturFieldName.value; 
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.hdMainID.length;i++)
                                {
		                            strAllRolesNResponsibilities += ( IsBlank(strAllRolesNResponsibilities) ? "" : "|~!")
		                                + document.Form1.hdMainID[i].value
		                                + jFldSep + document.Form1.hdSubID[i].value
		                                + jFldSep + ( (document.Form1.chkIsApplicable[i].checked) ? 1 : 0)
		                                + jFldSep + document.Form1.txturFieldName[i].value; 
                               }
                        }
                document.Form1.hdSaveDtl.value = strAllRolesNResponsibilities;
			    document.Form1.btnUpdate.click();
			}
		function Reset35RolesNResponsibilities()
			{
			    if(confirm('This shall remove all settings and load factory defaults.\n\nPlease confirm?'))
			        document.Form1.btnDelete.click();
			}
        //--------- End - Team Structure -----------------------------------------

        //--------- Caption Configuration ----------------------------------------
		function Save78CaptionConfiguration()
			{
                var i, strAllCodeConfigString='', jFldSep='!~|';

                if(document.Form1.hdMainID == null) return;

                if(document.Form1.hdMainID.length == null)
                        {
                            strAllCodeConfigString = document.Form1.hdMainID.value
		                                + jFldSep + document.Form1.hdSubID.value
		                                + jFldSep + document.Form1.txturFieldName.value; 
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.hdMainID.length;i++)
                                {
		                            strAllCodeConfigString += ( IsBlank(strAllCodeConfigString) ? "" : "|~!")
		                                + document.Form1.hdMainID[i].value
		                                + jFldSep + document.Form1.hdSubID[i].value
		                                + jFldSep + document.Form1.txturFieldName[i].value; 
                               }
                        }
                document.Form1.hdSaveDtl.value = strAllCodeConfigString;
			    document.Form1.btnUpdate.click();
			}
		function Reset78CaptionConfiguration()
			{
			    if(confirm('This shall remove all settings and load factory defaults.\n\nPlease confirm?'))
			        document.Form1.btnDelete.click();
			}
        //--------- End - Caption Configuration ----------------------------------

        //--------- Rules & Policies ---------------------------------------------
		function Save79RulesNPolicies()
			{
                var i, strAllCodeConfigString='', objCbo, jFldSep='!~|';

                if(document.Form1.hdMainID == null) return;

                if(document.Form1.hdMainID.length == null)
                        {
                            objCbo = eval('document.Form1.cbo' + document.Form1.hdMainID.value + document.Form1.hdSubID.value);
                            strAllCodeConfigString = document.Form1.hdMainID.value
                                + jFldSep + document.Form1.hdSubID.value
                                + jFldSep + document.Form1.hdCbo.value; 
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.hdMainID.length;i++)
                                {
                                    objCbo = eval('document.Form1.cbo' + document.Form1.hdMainID[i].value + document.Form1.hdSubID[i].value);
		                            strAllCodeConfigString += ( IsBlank(strAllCodeConfigString) ? "" : "|~!")
		                                + document.Form1.hdMainID[i].value
		                                + jFldSep + document.Form1.hdSubID[i].value
		                                + jFldSep + document.Form1.hdCbo[i].value; 
                               }
                        }
                document.Form1.hdSaveDtl.value = strAllCodeConfigString;
			    document.Form1.btnUpdate.click();
			}
		function Reset79RulesNPolicies()
			{
			    if(confirm('This shall remove all settings and load factory defaults.\n\nPlease confirm?'))
			        document.Form1.btnDelete.click();
			}
        //--------- End - Rules & Policies ---------------------------------------

        //--------- Default Values -----------------------------------------------
		function SaveDefaultValues()
			{
                if(!DelayColorCode_SaveDelayDaysCriteriaDetails()) return;
			    document.Form1.btnUpdate.click();
			}

        <%
            strPLoadFx = Load01DefaultValues()
        %>
        //--------- End - Default Values -----------------------------------------

        //--------- Home Page Setting --------------------------------------------
		function SaveHomePageSetting()
			{
			    document.Form1.btnUpdate.click();
			}
        //--------- End - Home Page Setting --------------------------------------

        //--------- Email Setup --------------------------------------------------
		function SaveEmailSetup()
			{
			    document.Form1.btnUpdate.click();
			}
        //--------- End - Email Setup --------------------------------------------

        //--------- Weekly-off ---------------------------------------------------
		function SaveWeeklyOff()
			{
			    var str='';
               if(document.Form1.chkWeeklyOff != null && document.Form1.chkWeeklyOff.length != null)
                    {
                        for(i=0;i<document.Form1.chkWeeklyOff.length;i++) 
                            str += ( (document.Form1.chkWeeklyOff[i].checked) ? '1' : '0' );
                        document.Form1.hdSaveDtl.value = str;
                    }
			    document.Form1.btnUpdate.click();
			}
		function CallHolidays()
			{
				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Company/CompanyHolidays.aspx?OptionId=<%=strOptionID%>&Mode=<%=intMode%>&CompanyID=<%=strCompanyID%>&Param=","_blank","toolbar=no, status=yes, scrollbars, width=400, height=420");
			}
        //--------- End - Weekly-off ---------------------------------------------

        //--------- Password Policy ----------------------------------------------
		function SavePasswordPolicy()
			{
			    document.Form1.btnUpdate.click();
			}
        //--------- End - Password Policy ----------------------------------------

        //--------- User Preferences ---------------------------------------------
		function SaveUserPreferences()
			{
			    document.Form1.btnUpdate.click();
			}
	    function AlertNException(jRepID)
		    {
		        if(IsBlank(document.Form1.txtGroupEmailAddress.value))
		            {
		                alert("Error in sending the mail!\n\nPlease define in Group Email Address!");
		                document.Form1.txtGroupEmailAddress.focus();
		                return false;
		            }
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx?ParamInfo="+jRepID+"&OptionID=&setDefValue=&SetText=&SearchID=&SearchText=&MoreCriteria=&ReportMode=8&ReportAction=8&MailTo="+document.Form1.txtGroupEmailAddress.value+"");
		    }
	    function ResetSelectedUserPreference(sCaption, sFld, sVal) {
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserRightSaveAs.aspx?UID=&Mode=&OptionID=<%=strOptionID%>&OptionName="+sCaption+"&FieldName="+sFld+"&Value2Set="+sVal+"",'_blank','toolbars=no, scrollbars, status');
		}
	    function ResetUserAlertLevel(jFld, jVal)
	        {
	            if(!confirm('This shall set the ' + jFld + ' for ALL users.\n\nPlease confirm?')) return;
	            jSuccess = SystemConfigEntry.ResetUserAlertLevel(strTrans(jFld,' ',''), jVal).value;
	            if(jSuccess<0) alert('Could not complete the operation');
		    }
        //--------- End - User Preferences ---------------------------------------

        //--------- Home Page Navigation -----------------------------------------
		function SaveHomePageNavigation()
			{
                var i, strAllHomePageNavString='', jFldSep='!~|';

                if(document.Form1.chkIfNotLoggedIn == null || document.Form1.chkIfLoggedIn == null) return;

                if(document.Form1.chkIfLoggedIn.length == null)
                        {
                            if(document.Form1.chkInvoice.checked && getNumeric(document.Form1.txtDtlDNAmount.value) > 0)
                                jSelectedCount += 1;
                            strAllHomePageNavString = document.Form1.hdMainID.value
		                                + jFldSep + document.Form1.hdSubID.value
		                                + jFldSep + ( (document.Form1.chkIfNotLoggedIn.checked) ? 1 : 0)
		                                + jFldSep + ( (document.Form1.chkIfLoggedIn.checked) ? 1 : 0)
		                                + jFldSep + document.Form1.txturSubDescr.value
		                                + jFldSep + document.Form1.txturForm.value
		                                + jFldSep + document.Form1.hdurAddOnInfo.value; 
                        }
                    else
                        { 
                            for(i=0;i<document.Form1.chkIfLoggedIn.length;i++)
                                {
		                            strAllHomePageNavString += ( IsBlank(strAllHomePageNavString) ? "" : "|~!")
		                                + document.Form1.hdMainID[i].value
		                                + jFldSep + document.Form1.hdSubID[i].value
		                                + jFldSep + ( (document.Form1.chkIfNotLoggedIn[i].checked) ? 1 : 0)
		                                + jFldSep + ( (document.Form1.chkIfLoggedIn[i].checked) ? 1 : 0)
		                                + jFldSep + document.Form1.txturSubDescr[i].value
		                                + jFldSep + document.Form1.txturForm[i].value
		                                + jFldSep + document.Form1.hdurAddOnInfo[i].value; 
                                }
                        }
                document.Form1.hdSaveDtl.value = strAllHomePageNavString;
			    document.Form1.btnUpdate.click();
			}
		function ResetHomePageNavigation()
			{
			    if(confirm('This shall remove all settings and load factory defaults.\n\nPlease confirm?'))
			        document.Form1.btnDelete.click();
			}
		function SetApplicability(jIdx)
			{
                var IsSelected=false;
                if(document.Form1.chkIfNotLoggedIn == null || document.Form1.chkIfLoggedIn == null) return;
                
                if(document.Form1.chkIfLoggedIn.length == null)
                        {
                            IsSelected = document.Form1.chkIfNotLoggedIn.checked || document.Form1.chkIfLoggedIn.checked;
                            
                            document.Form1.txturSubDescr.style.visibility = (IsSelected && getNumeric(document.Form1.hdCanChangeCaption.value) ? '' : 'hidden');
                            document.Form1.txturForm.style.visibility = (IsSelected && getNumeric(document.Form1.hdCanChangeURL.value) > 0 ? '' : 'hidden');
                            document.all.imgAddOnInfo.style.visibility = (IsSelected && !IsBlank(document.Form1.hdAddOnInfo.value) ? '' : 'hidden');
                        }
                    else
                        {
                            IsSelected = document.Form1.chkIfNotLoggedIn[jIdx].checked || document.Form1.chkIfLoggedIn[jIdx].checked;
                            
                            document.Form1.txturSubDescr[jIdx].style.visibility = (IsSelected && getNumeric(document.Form1.hdCanChangeCaption[jIdx].value) > 0 ? '' : 'hidden');
                            document.Form1.txturForm[jIdx].style.visibility = (IsSelected && getNumeric(document.Form1.hdCanChangeURL[jIdx].value) > 0 ? '' : 'hidden');
                            document.all.imgAddOnInfo[jIdx].style.visibility = (IsSelected && !IsBlank(document.Form1.hdAddOnInfo[jIdx].value) ? '' : 'hidden');
                        }
			}
		function ChangeAddOnInfo(jIdx)
			{
			    var jConfigMainID='', jConfigSubID='', jContext='', jAddOnInfo='', jURAddOnInfo='', objURAddOnInfo='';
                if(document.Form1.chkIfLoggedIn.length == null)
                        {
                            jConfigMainID = document.Form1.hdMainID.value;
                            jConfigSubID = document.Form1.hdSubID.value;
                            jContext = document.Form1.hdMainDescr.value +' - '+ document.Form1.hdSubDescr.value;
                            jAddOnInfo = document.Form1.hdAddOnInfo.value;
                            jURAddOnInfo = document.Form1.hdurAddOnInfo.value;
                            objURAddOnInfo = document.Form1.hdurAddOnInfo;
                            jIdx = -1;
                        }
                    else
                        {
                            jConfigMainID = document.Form1.hdMainID[jIdx].value;
                            jConfigSubID = document.Form1.hdSubID[jIdx].value;
                            jContext = document.Form1.hdMainDescr[jIdx].value +' - '+ document.Form1.hdSubDescr[jIdx].value;
                            jAddOnInfo = document.Form1.hdAddOnInfo[jIdx].value;
                            jURAddOnInfo = document.Form1.hdurAddOnInfo[jIdx].value;
                            objURAddOnInfo = document.Form1.hdurAddOnInfo[jIdx];
                        }
                        
                // ------ Check the volume of Add-on Info --------
                var jInfo='', arr;
                jInfo = jURAddOnInfo;
                if(IsBlank(jInfo)) jInfo = jAddOnInfo;
                if(IsBlank(jInfo)) return;

                var jFormURL = jRootPath + '/Master/SystemConfig/SystemConfigEntryAddOn.aspx?OptionID=<%=strOptionID%>&ConfigID=<%=strConfigID%>'
                    + '&ConfigMainID='+jConfigMainID+'&ConfigSubID='+jConfigSubID+'&ContextString='+jContext+''
                    + '&AddOnInfo='+jAddOnInfo+'&URAddOnInfo='+jURAddOnInfo+'&Idx='+jIdx+'&Info='+ jInfo +'';

//                    if(jInfo.indexOf('I~') >= 0) window.open(jFormURL);
//                    else {
                            arr = jInfo.split('|');
                            jsC1Window_Show(jFormURL, 'Add-on Info' + ((jContext == ''), '', ' for ' + jContext + ''), 1, false, false,
                                        ((jInfo.indexOf('I~') >= 0) ? 500 :350 ),((jInfo.indexOf('I~') >= 0) ? 400 :150 ));
//                            jURAddOnInfo = window.showModalDialog(jFormURL,"windFCR",'dialogWidth:24;dialogHeight:'+(5+arr.length)+';scroll:yes; resizable:yes;edge:sunken;status:yes;');
//                            if(jURAddOnInfo != null) objURAddOnInfo.value = unescape(jURAddOnInfo);
//                        }
                // -----------------------------------------------
            }
        //--------- End - Home Page Navigation -----------------------------------

        //--------- Generic Text Open --------------------------------------------
        function openGenericText(jConfigMainID, jInfo)
        {
            var jFormURL = jRootPath + '/Master/SystemConfig/SystemConfigGenericText.aspx?OptionID=<%=strOptionID%>&ConfigID=<%=strConfigID%>&ConfigMainID='+jConfigMainID+'&Mode=<%=intMode %>&Info='+ jInfo +'&Position=center~bottom';
              jsC1Window_Show(jFormURL, 'Generic Text', 1, false, false, 1000, 400 );
//            OpenFormParamEx(jFormURL, 'OptionID=<%=strOptionID%>&ConfigID=<%=strConfigID%>&ConfigMainID='+jConfigMainID+'&Mode=<%=intMode %>&Info='+ jInfo +'', '', '', 1);

        }

        //--------- End - Generic Text Open --------------------------------------

        //--------- Home Page Content --------------------------------------------
        function chagefck(value)
        { 
                var Editor1 = FCKeditorAPI.GetInstance('FCKeditor1');
                Editor1.SetHTML(value);
                return false;   
        }
		function SaveHomePageContent()
			{
                var objFrame =  document.getElementById('frameEditor');
                var objPostData = objFrame.contentWindow.document.getElementById('postData');

                    if(objFrame != null && objPostData !=null)
		            {
                       var oEditorValue = objPostData.innerHTML;
                       document.Form1.txtCompanyDescrHTML.value = strTrans(strTrans(oEditorValue,"<","&lt;"),">","&gt;");
		            }
			    document.Form1.btnUpdate.click();
			}
        //--------- End - Home Page Content --------------------------------------

		function PublishNow()
			{
			    document.Form1.btnPublish.click();
			}

		function back()
			{
				window.close();
			}

		function pload()
			{
                var objFrame, objContentWin, objSetData, oPost;
            
                    objFrame =  document.getElementById('frameEditor');
                    if (objFrame != null)
                    objContentWin = objFrame.contentWindow;

                    if (objContentWin != null){
                        objSetData = objContentWin.document.getElementById('FCKeditor1');
                        oPost = objContentWin.document.getElementById('postData');
                   
                        if(oPost !=null && objSetData != null) {

                            var oEditorValue = oPost.innerHTML;
			                objSetData.value = document.Form1.txtCompanyDescrHTML.value;//.replace(/\n/g, "<br>")
                            if(oPost.innerHTML==''){
			                       oPost.innerHTML = document.Form1.txtCompanyDescrHTML.value;//.replace(/\n/g, "<br>")
                         }
                      }

				 }
				<%
				    Response.Write(strPLoadFx)
				%>
			}
        </script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
        <asp:ScriptManager ID="scmFeedBack" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		    <%
		        Dim strTableWidth as String
                Select Case Val(strConfigID)
		            Case 20             ' 20 - Home Page Content
		                strTableWidth = "100%"
		            Case 77, 79             ' 77 - Code Configuration; 79 - Rules & Policies
		                strTableWidth = "540px"
		            Case Else
		                strTableWidth = "400px"
		        End Select
		        Response.Write("<table cellspacing='0' cellpadding='1' width='" & strTableWidth & "' align='center' border='0'>")
			    
		     
		        Response.Write("<tr class='silver Bold' style='height:22'>")
		        Response.Write("<td noWrap align='left' colspan='6'><a name='Top'>&nbsp;" & Trim(strConfigDescr) & "</a></td>")
		        Response.Write("<td noWrap align='right'>&nbsp;")
		        If btnPublish.Visible Then
		            Response.Write("<input id='btnPublishNow' class='InputTopButton blackBold' style='width: 60px; height: 22px;' onclick='javascript:PublishNow()' type='button' value='Publish' name='btnPublishNow' tabindex='89' />")
		        End If
		        Response.Write("</td>")
		        Response.Write("</tr>")
				
		        Response.Write("<tr>")
		        Response.Write("<td colspan='7' align='left' valign='top' class=''>")

			    If Val(strConfigID) = 1 Then
			        Display01DefaultValues()
			    ElseIf Val(strConfigID) = 2 Then
			        Display02EmailSetup()
			    ElseIf Val(strConfigID) = 3 Then
			        Display03WeeklyOff()
			    ElseIf Val(strConfigID) = 9 Then
			        Display09PasswordPolicy()
		        ElseIf Val(strConfigID) = 10 Then
		            Display10UserPreferences()
		        ElseIf Val(strConfigID) = 17 Then
		            Display17HomePageNavigation()
		        ElseIf Val(strConfigID) = 20 Then
		            Display20HomePageContent()
		        ElseIf Val(strConfigID) = 35 Then
		            Display35RolesNResponsibilities()
		        ElseIf Val(strConfigID) = 77 Then
		            Display77CodeConfiguration()
		        ElseIf Val(strConfigID) = 78 Then
		            Display78CaptionConfiguration()
		        ElseIf Val(strConfigID) = 79 Then
		            Display79RulesNPolicies()
		        End If
		        Response.Write("</td>")
		        Response.Write("</tr>")
            
    	        If lblErrorMsg.Visible Then
    	            Response.Write("<tr>")
    	            Response.Write("<td align='left' colspan='7' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;")
			    %>
				    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			    <%
			        Response.Write("</td>")
			        Response.Write("</tr>")
				End If 
			    Response.Write("</table>")
			    
			    Response.Write("<input type='hidden' name='hdSaveDelayDaysCriteria' id='hdSaveDelayDaysCriteria' value='" & Trim(dtHdr.Rows(0).Item("DelayDaysCriteria")) & "' />")
				
			    Response.Write("<input type='hidden' id='hdSaveDtl' name='hdSaveDtl' value='" & dtHdr.Rows(0).Item("WeeklyOff") & "' />")
					    Response.Write("<input type='hidden' id='hdRowID' name='hdRowID' value='" & strCompanyID & "' />")
					    Response.Write("<input type='hidden' id='hdGroupMainID' name='hdGroupMainID' value='' />")
				%>
			
            <input id='btnUpdate' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Update' name='btnUpdate' runat='server' />
            <input id='btnDelete' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Delete' name='btnDelete' runat='server' />
            <input id='btnPublish' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Delete' name='btnPublish' runat='server' />

            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>

		</form>
	</body>
</html>
