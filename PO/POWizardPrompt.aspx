<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POWizardPrompt" CodeFile="POWizardPrompt.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<html>
	<head id="headerPage" runat ="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div id="divScript" runat = "server">
	    <script type="text/javascript" language="javascript">
            //=================== Add an Activity ======================//
            function SaveAddActivity() {
	            var jActType;
	            jActType = getNumeric(GetValue("hdNewActivityType"));

                if(IsBlank(GetValueByID('hdNewActivityID'))) {
                        alert("Please specify the Activity that needs to be added");
                        return false;
                }

                if( (jActType == 2 || jActType == 3) && IsBlank(GetValueByID('txtStartNewActivityDt'))) {
                        alert("Please specify the Activity Target Date");
                        SetAttributeByID('txtStartNewActivityDt','','focus','');
                        return false;
                    }

                if(IsBlank(GetValueByID('txtNewActivityDt'))) {
                        alert("Please specify the Activity Target Date");
                        SetAttributeByID('txtNewActivityDt','','focus','');
                        return false;
                    }

            var jRtnVal='', jFldSep='!~|';
            jRtnVal = GetValueByID('txtNewActivityDs')
            +jFldSep+ GetValueByID('hdNewActivityID')
            +jFldSep+ GetValueByID('cboTnATeams')
            +jFldSep+ GetValueByID('txtNewActivityDt');
	        
            jRtnVal += jFldSep;
            if(GetObjectByID('txtStartNewActivityDt')!= null)
            jRtnVal += GetValueByID('txtStartNewActivityDt')

            jRtnVal += jFldSep + GetValueByID('hdNewActivityType');

            ReturnValue(jRtnVal);

//                    window.returnValue = escape(jRtnVal);
//                    window.close();

        }

        function SetRadioValueX(rdVal, hdObj)
        {
            hdObj.value = rdVal;
        }

            function AddNewActivityFromHelp()
            {
	            var i, arrIDs, strIDs,jSubTeamType;
	            if(IsBlank(document.Form1.txtNewActivityDs2.value)) return;
	            document.Form1.txtNewActivityDs.value = document.Form1.txtNewActivityDs2.value;
	            document.Form1.txtNewActivityDs2.value = '';
	            // if(IsBlank(document.Form1.hdNewActivityID.value)) return;

	            strIDs=document.Form1.hdNewActivityID.value;
	            arrIDs = strIDs.split("|");
			
	            document.Form1.hdNewActivityID.value = arrIDs[0];
	            document.Form1.hdNewActivityType.value = arrIDs[2];
                jSubTeamType = arrIDs[3];

                // Set Date & Responsibility	
                // document.Form1.txtNewActivityDt.value = '<%=CommonFxn.DateCheck.DateToString(Now(),intDtFormat)%>';
                for(i=0;i<document.Form1.cboTnATeams.length;i++)
                    {
                        strIDs = document.Form1.cboTnATeams.children(i).value;
			            if(strIDs.substring(0,2) == jSubTeamType)
				            {
					            document.Form1.cboTnATeams.value = document.Form1.cboTnATeams.children(i).value;
                            }
                    }
                SetNewActivityFrom();
                return;
            }

            function SetNewActivityFrom()
            {
	            var jActType, objTD;
	            jActType = getNumeric(GetValue("hdNewActivityType"));

                objTD = GetValueObj("tdAddActivityStartCaption");
                if(objTD != null) {
                    objTD.style.display = ( (jActType==2 || jActType==3) ? "" : "none");
                    objTD.innerHTML = "&nbsp;" + ((jActType==2) ? "Submission" : "Start") + "&nbsp;";
                }

                objTD = GetValueObj("tdAddActivityStartDate");
                if(objTD != null) {
                    objTD.style.display = ( (jActType==2 || jActType==3) ? "" : "none");
                }

                objTD = GetValueObj("tdAddActivityEndCaption");
                if(objTD != null) {
                    objTD.style.display = ( (jActType==2 || jActType==3) ? "" : "none");
                    objTD.innerHTML = "&nbsp;&nbsp;&nbsp;" + ((jActType==2) ? "Approval" : "End") + "&nbsp;";
                }

            }
            //===========================================================//

            //=================== Generate TnA ==========================//
            function SaveTnA() {
            var jRtnVal;
                if(IsBlank(GetValueByID('txtTnAStartDt'))) {
                        alert("Please specify the TnA Start Date");
                        return false;
                    }

                if(IsBlank(GetValueByID('txtTnAEndDt'))) {
                        alert("Please specify the TnA End Date");
                        return false;
                    }
            jRtnVal = GetValueByID('txtTnAStartDt') +'!~|'+ GetValueByID('txtTnAEndDt');

            ReturnValue(jRtnVal);

        }

            function SelectTnADate(intRdValue, jDateType, jDateValue)
            {
                if(jDateType==1)
                        {
                            SelectTnARadio(document.Form1.rdDt1, intRdValue);
                            document.Form1.txtTnAEndDt.value = jDateValue;
                        }
                    else
                        {
                            SelectTnARadio(document.Form1.rdDt0, intRdValue);
                            document.Form1.txtTnAStartDt.value = jDateValue;
                        }
            }
            function SelectTnARadio(objRd, rdVal)
            {
                if(objRd == null) return;
                if(objRd.length == null) 
                    {
                        objRd.checked = true;
                        return;
                    }
                    var i;
                for(i=0;i<objRd.length;i++)
                    if(objRd[i].value == rdVal)
                        {
                            objRd[i].checked = true;
                            return;
                        }
            }
            //===========================================================//
	
            //================Call Form=================================//
            function CallForm(jGenID,jRowID, jType)
	            {
		            switch (jGenID) {
			            case 'CUS' :     // Customer
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            		            break;
			            case 'VEN' :     // Vendor
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            		            break;
                        case 'MR' :     // MR
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;
			            case 'TEM' :     // Team
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;
                        case 'LR' :     // LR
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;	
                        case 'ITEM' :     // LR
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;		
                        case 'SET':
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;	           	
                        case 'TNA':
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            		            break;	           	
                        case 'BPO':
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            		            break;	           	
                        case 'POI':
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            		            break;	           	
                        case 'CAL':
            		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            		            break;
                        case 'EXDLY':
        		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemDlyExtn.aspx?OptionID=301015000&POSetRowID="+jRowID+"");
            		            break;
			            default :
                                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=400");
			                }
		            return;
                }	
            function OpenHelp(jHelpID, TxtText, txtID, btnID)
	            {
    	            window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&ButtonOnSelction="+btnID+"&TextAlso=T");  //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
	            }
              //==========================================================//
            //===================Others=================================//
          
        </script>
    </div>
	<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
        <%
            ' ----------- Display Data --------------------------------------------
            DisplayData()
            ' ----------- End Display Data ----------------------------------------
                
            ' ----------- Additional Script ---------------------------------------
            If Not String.IsNullOrEmpty(sScript) Then Response.Write("<script language='javascript' type='text/javascript'>" & sScript & "</script>")
            ' ----------- End Additional Script -----------------------------------
        %>

        
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
    </form>
	</body>
</html>
