<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AssoEntry" CodeFile="AssoEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
    <div runat ="server" >
    <script language="javascript" type="text/javascript">

    //Function Added By Niraj for Validate Numeric Value without any other condition 25-Aprl-2015
    function ValidateNumeric(textFld, response)
	{
		if (textFld.readOnly) return;
		if (textFld.value == "" || isNaN(textFld.value))
			{
				switch (response) {
					case 2:	
							alert("Invalid number entered");
							break;
					case 1:
							textFld.style.fontStyle.fontColor = "Red";
							break;
					default:
							textFld.value = 0;
					}  // select
			}
		else {
				if (response==1) textFld.style.fontStyle.fontColor = "Black";
			}
	}


	    //======== Business Projections =====================================================================
	    function ChangeFiscalYear(jDir)
	        {
                var cboFY, sVal = '', sFY, sAssoTypeID = '';
                cboFY = GetObjectByID('<%=cboFiscalYear.ClientID%>');
                sAssoTypeID = <%=strAssociateTypeID%>;
	            if(cboFY == null) return;

                // ----- Increment / Decrement --------------------------------
	            if(jDir < 0 && cboFY.selectedIndex > 0)
	                cboFY.selectedIndex--;
	            else if(jDir > 0 && cboFY.selectedIndex < cboFY.length - 1)
	                cboFY.selectedIndex++;
                // ------------------------------------------------------------

	            sFY = GetValueByID('<%=cboFiscalYear.ClientID%>', 'cbo');
	            
                // ----- Set Buttons and Messages -----------------------------
                if(sAssoTypeID == '01'){
                    sVal = 'Business Projections in US $ for the year ' + sFY + '';
                }
                else{
                    sVal = 'Turnover in US $ for the year ' + sFY + '';
                }
                SetValueByID('txtFiscalYearMsg', '', sVal);
                SetValueByID('txtDeptFiscalYearMsg', '', sFY.split(' (')[0]);

                SetAttributeByID('btnFiscalYearBack', '', 'disabled', ( (cboFY.options.length > 0 && cboFY.selectedIndex > 0) ? false : true ));
                SetAttributeByID('btnFiscalYearNext', '', 'disabled', ( (cboFY.options.length > 0 && cboFY.selectedIndex < cboFY.length - 1) ? false : true ));
                // ------------------------------------------------------------

	            if(jDir == 0) return;

                // ----- Set Departmental value as ZERO -----------------------
                Department_ResetDeptBusinessProjection();
                // ------------------------------------------------------------

                // ----- Fetch Business Projections via AJAX ------------------
                // Load BusinessProjection for Asso &/| department and populate
                var jBussProj, jBussProjArray, jOneRow, jTotalProj = 0;
                jBussProj = AssoEntry.LoadBusinessProject('<%=strpRowID%>', cboFY.value, '<%=strAssociateTypeID%>').value;
                // ------------------------------------------------------------
                
                jBussProjArray = jBussProj.split('|');
                for(i = 0; i < jBussProjArray.length; i++) {
                       jOneRow = jBussProjArray[i].split('~');
                        jTotalProj += getNumeric(jOneRow[1]);
                        if(jOneRow.length < 2 || IsBlank(jOneRow[0]) || getNumeric(jOneRow[1]) == 0) continue;
                        Department_SetDeptBusinessProjection(jOneRow[0], getNumeric(jOneRow[1]));
                }
                SetValueByID('txtFiscalYearValue', '', jTotalProj);
	        }	
	//==== End - Business Projections ========================================

	//========To Check Shortage Quantity==================================
	function CheckShortageQty(objText, jType)
        {
         
            checkInteger(objText,0);
            if (objText.value < 0 || objText.value > 100) {
                    alert((jType>0 ? "Shortage" : "Excess") + " Allowed sholud be a valid percentage");
                    objText.value=0;
                    objText.focus();
                    return false;
                }
        }

    	 
    	function CallHistory()
    	    {
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=<%=strAssoType%>&Type=CH","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
    	    }

    // =========== Save Details =========================================================================
	function Savelink()
	    {
	    var i,str = '';
	    if ( document.Form1.HdLinks == null || document.Form1.txtLink == null ) return true;
	     for(i=0;i<document.Form1.txtLink.length;i++)
            {
            
            str = str  +  document.Form1.txtLink[i].value + "~" ;
            }
            document.Form1.HdLinks.value= str;
              return  true;
	    }
        // =========== End - Save Details ===================================================================

		// ===== Associate Address Details ==================================================================
		function AddrDtlEdit(strprowid, iaddtype)
			{
			    var iMode = ( IsBlank(strprowid) ? 1 : 0 );
				window.open("AddressDetail.aspx?GenTypeId=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&AssoType=<%=strAssociateTypeID%>&AssoID=<%=strpRowID%>&Param=&AssociateTypeID=<%=strAssociateTypeID%>&AddrType="+iaddtype+"&Mode="+iMode+"&pRowID="+strprowid+"&NumVal=","Addres_Details","toolbars=no, scrollbars, status, width=720, height=300");
			}
		// ===== End - Associate Address Details ============================================================

		// ===== Associate Contact Details ==================================================================
	     function ContactDtlEdit(strprowid, icontype)
		    {
			    var iMode = ( IsBlank(strprowid) ? 1 : 0 );
			    window.open("ContactDetail.aspx?GenTypeId=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&AssoType=<%=strAssociateTypeID%>&AssoID=<%=strpRowID%>&Param=&AssociateTypeID=<%=strAssociateTypeID%>&AddrType="+icontype+"&Mode="+iMode+"&pRowID="+strprowid+"&NumVal=");    //,"Contact_Details","toolbars=no, scrollbars, sizeable=yes, status, width=780, height=500");
		    }    
		// ===== End - Associate Contact Details ============================================================

		// ===== Calling Compliance, ==============
	     function ListBusinessForFinYear(jFinYrID)
		    {
		        <%
		            If Trim(strpRowID) = "" Then Response.Write("return;" & vbNewLine)
		            
		            Dim strILURL, strILParam1, strILParam2 as string
		            strILParam1 = "017IL||||||||||||||||||||||||||98|||||'+jFinYrID+'||||||||||||||||||||||||||||||||||||||||||||||||||"
		            strILParam2 = ""

		            If Val(strAssociateTypeID) = 1 Then         '' Customer
		                strILParam1 &= Trim(strpRowID) & "|||||"
		                strILParam2 &= Trim(dtHdr.Rows(0).Item("DisplayName")) & "|||||"
		            ElseIf Val(strAssociateTypeID) = 2 Or Val(strAssociateTypeID) = 91 Then     '' Vendor / Company
		                strILParam1 &= "|" & Trim(strpRowID) & "|||||"
		                strILParam2 &= "|" & Trim(dtHdr.Rows(0).Item("DisplayName")) & "|||||"
		            Else
		                Response.Write("return;" & vbNewLine)
		            End if
		            
                    strILURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/Reports/DtToHtml.aspx?ParamInfo=017IL&OptionID=401031000&CommunityID=" _
                        & "&setDefValue=" & strILParam1 & "|||||||||||||||" _
                        & "&SetText=" & Replace(Replace(Replace(strILParam2, "'", "%39"), "#", "%23"), "&", "%26") & "|||||||||||||||" _
                        & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
	                Response.Write("window.open('"& strILURL & "');" & vbNewLine)
		        %>
		    }    
		function EditGenDef(jGenID, jMainID)
			{
			    if (jMainID == undefined) jMainID = '';
			    window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}
	    function openProfile(jComm,jCont)
		    {		
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserMaster.aspx?OptionID=301083000&CommunityID="+jComm+"&ContactID="+jCont,"_blank","toolbar=no, status=yes, scrollbars");
		    }
		function CallCompliance()
		    {
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceTransNav.aspx?OptionID=301054000&VendorID=<%=strpRowID%>&AssoMainID=<%=strAssociateTypeID%>&Mode=<%=intMode%>&OpenMode=0");  //,"_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
		    }   
		function CallComplianceMaster()
		    {
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceSetup.aspx?OptionID=301084000&OpenMode=1");
		    }   
        function GroupHelp()
            {
			    window.open("../../helps/HelpForm.aspx?HelpNo=16&IdField=hdGroupID&TextField=hdGroup&TextAlso=T&SearchOn=MainID='<%=strAssociateTypeID%>'","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
			}

        function ShowGroup()
            {   
               if(!IsBlank(document.Form1.hdGroup.value))
                window.open("../../helps/HelpForm.aspx?HelpNo=17&IdField=&TextField=&TextAlso=T&SearchOn=GroupID='" + document.Form1.hdGroupID.value + "' and AssociateTypeID = '<% =strAssociateTypeID%>'","_blank","toolbars=no, scrollbars, status=no, width=300, height=300");
            } 
               
		function TeamAssociate(DeptID)
		    {
		       if(!IsBlank('<%=Trim(strpRowID)%>'))
		            {
		                window.open("../Team/TeamAssoEntry.aspx?OptionId=<%=strOptionID%>&AssoType=<%=strAssociateTypeID%>&AssoID=<%=Trim(strpRowID)%>&Mode=<%=intMode%>&DeptID="+DeptID+"","_blank","toolbar=no, status=yes, scrollbars");
		            }
		    }  
		function CommisionAssociate(DeptID)
		    {
		       if(!IsBlank('<%=Trim(strpRowID)%>'))
		            {
		                window.open("Commision.aspx?OptionId=<%=strOptionID%>&AssoType=<%=strAssociateTypeID%>&AssoID=<%=Trim(strpRowID)%>&Mode=0&DeptID="+DeptID+"","_blank","toolbar=no, status=yes, scrollbars");
		            }
		    }

		function Name()
			{
				if(IsBlank(document.Form1.txtDispName.value))
					document.Form1.txtDispName.value=document.Form1.txtName.value;
			}

		function checkAll(objCheck, Value2Set)
			{
				var I ;		
				if (objCheck.length == undefined)
						objCheck.checked = Value2Set;
				else					
					for (I=0; I < objCheck.length; I++)
						objCheck[I].checked = Value2Set;
			}
    	function CallHelp(xobj,jHelpNo,idFld,txtFld)
			{
				var xindex=getTextIndex(xobj)
				var hdObj=eval('document.Form1.hdCompID'+((tblCompliance1.records>1)?'['+xindex+']':''));
				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/HelpForm.aspx?HelpNo="+jHelpNo+"&IdField="+idFld+((tblCompliance1.records==1)?'':'['+xindex+']' )+"&TextField="+txtFld+((tblCompliance1.records==1)?'':'['+xindex+']')+"&TextAlso=T&SearchOn=HdrID='"+hdObj.value+"'","_blank","toolbar=no, status, scrollbar, width=400, height=400");
			}
		function getTextIndex(obj)
			{
				var xarray=eval('document.Form1.'+obj.id);
				if (xarray.length==undefined)
					{
						findex=1
					}
				else
					{
						for (i=0;i<xarray.length;i++)
			 			{
			 				if(xarray[i]==obj)
			 					{
			 					findex=i;			
			 					findex++;
			 					}
						}	
					}
				
				return findex -1;
			}
		//--Calling Selection Criteria for Printing Associate Profile-------------
		function CallPrintCriteria(jGenID, jRowID)
		    {
		  
		    switch(jGenID)
		        {
		        case 'ASSOCIATEPROFILE':
		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jGenID+"&setDefValue=<%=strSelectionCriteria%>&SetText=&SearchID="+jRowID+"&SearchText=&SearchGo=&MoreCriteria=<%=strAssociateTypeID%>");
		             break;
		        default :
		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID & "|" & strAssociateTypeID %>&rptType="+jGenID+"");
		               break;
		        }
		    }
		//------------------------------------------------------------------------				
	//======== Financial Year ============================================
	    function OpenFiscalYear()
	        {
		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/FiscalYear/FiscalMaster.aspx?OptionID=301072000");
	        }	
	//==== End - Financial Year ==========================================
       
        function OpenHelp(sHelpNo, sObjID, sObjDs, jType)
			{
                var jSearchOn = "TnA.ActivityCalendarType="+ jType +"";
				window.open("../../helps/HelpForm.aspx?HelpNo="+sHelpNo+"&IdField="+sObjID+"&TextField="+sObjDs+"&TextAlso=T&SearchOn="+jSearchOn+"","_blank","toolbars=no, scrollbars, status=yes, width=360, height=360");
			}	
    	function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
            		case 'ASSONAV':     // Associate Navigation
    		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jRowID+"&AssoType="+jRowID+"&AssoID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'ASSOENT':     // Associate Entry
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx"+"?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jType+"&AssoType="+jType+"&AssoID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
                            break;
            		case 'TEAMNAV':     // Team Navigation
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEAMENT':     // Team Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=99&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'SUBTEAMENT' :    // Sub Team Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
	                case 'USERENTRY':               // User Profile
	                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserEntry.aspx?OptionID=301083000&Mode=2&UserID="+jRowID+"&UserType="+jType+"&ContactID="+jType2+"","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TNAMASTERNAV' :     // T n A Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Tna/TnaNav.aspx?OptionID=301064000&ActivityCalendarType="+jRowID+"&intmode=2");
            				break;
				    case 'TNAMASTERENTRY' :     // T n A Master
                            if(jRowID == '10')
                                jType3 = document.Form1.hdSRWorkFlowID.value;
                            else jType3 = document.Form1.hdWorkFlowID.value;
                            if(!IsBlank(jType3))
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Tna/TnAMaster.aspx?OptionID=301064000&ActivityCalendarType="+jRowID+"&pRowID="+jType3+"&intmode=2");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }

        // ==================================================================================================
        </script>
    </div>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		<%Dim strValue, strValue2 As String%>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">
						<a id="Top">
							<%="&nbsp;" & Replace(strProfile, "'", "&#39;")%>
							Details</a>
					</td>
					<td nowrap align="right">
                                        <input type="button" id="btnRemImage" name="btnRemImage" value="Remove Image" class="inputButtonBorder XXSmall" runat="server" style=" visibility:hidden;" />
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='21' /> &nbsp;
					</td>
				</tr>
	             <tr height='28'>
		             <td align='left' colspan='5' valign='middle' class='BorderLeft BorderBottom'>&nbsp;
        			    <%
        			        If dtHdr.Rows(0).Item("pRowID") <> "" Then
        			            
        			            If strAssociateTypeID = "01" Or strAssociateTypeID = "02" Or strAssociateTypeID = "21" Or strAssociateTypeID = "91" Then
        			                
        			                If strAssociateTypeID = "02" Then
        			                    Response.Write("<a href='#MainClient' class='AncHomePage XXSmall' id='MainClient1'>Clients</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
        			                
        			                If InStr("__21__", strAssociateTypeID) > 1 Then
        			                    Response.Write("<a href='#Roles'  class='AncHomePage XXSmall' id='Liasion1'>Liasion(Ageny) 's Roles</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
        			                
        			                If InStr("__02__21__91__", strAssociateTypeID) < 1 Then
        			                    Response.Write("<a href='#Division' class='AncHomePage XXSmall' id='Division1'>Associated Divisions</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
        			              
        			                If InStr("__01__02__21__", strAssociateTypeID) > 1 Then
        			                    Response.Write("<a href='#RolesNResponsibilities'  class='AncHomePage XXSmall' id='Roles1'>Roles & Responsibilities</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
        			                
        			                If strAssociateTypeID = "01" Or strAssociateTypeID = "02" Then
        			                    Response.Write("<a href='#Product'  class='AncHomePage XXSmall' id='Product1'>Products</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
        			                
        			                If strAssociateTypeID = "01" Then
        			                    Response.Write("<a href='#Department' class='AncHomePage XXSmall' id='Department1'>Departments</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                    Response.Write("<a href='#Penalties'  class='AncHomePage XXSmall' id='Penalties1'>Delay Penalties</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                    Response.Write("<a href='#Compliance'  class='AncHomePage XXSmall' id='Compliance1'>Compliance</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                    
        			                ElseIf strAssociateTypeID = "02" Then
        			                    Response.Write("<a href='javascript:CallCompliance()' class='AncHomePage XXSmall'>Compliance</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			                End If
						            
        			            End If
				                
        			            If blnNominatedAlliancesApplicable Then
        			                Response.Write("<a href='#NominatedAlliance' class='AncHomePage XXSmall' id='NominatedAlliance1'>Alliances</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            If blnAddressApplicable Then
        			                Response.Write("<a href='#Address' class='AncHomePage XXSmall' id='Address1'>Addresses</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            If blnContactApplicable Then
        			                Response.Write("<a href='#Contact' class='AncHomePage XXSmall' id='Contact1'>Contacts</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            If dtHdr.Rows(0).Item("pRowID") <> "" And dtAssoLink.Rows.Count > 0 Then
        			                Response.Write("<a href='#Links' class='AncHomePage XXSmall' id='Links1'>Links</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            If InStr("__01__02__21__", strAssociateTypeID) > 1 Then
        			                Response.Write("<a href='#UDPs' class='AncHomePage XXSmall' id='Udps1'>UDPs</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            If False AndAlso strAssociateTypeID = "02" Then
        			                Response.Write("<a href='#ancAssoMachineInfo' class='AncHomePage XXSmall'>Machine</a><span class='questext2'>&nbsp;|&nbsp;</span>")
        			            End If
        			            Response.Write("<a href='#Remarks' class='AncHomePage XXSmall' id='Remarks1'>Remarks</a>")
        			        End If
		                %>
			        </td>
			        <td nowrap align='right' valign='middle' class='BorderRight BorderBottom'>
                        <table cellpadding="0" cellspacing="2" width="100%" border="0">
                            <tr>
					            <td nowrap align="right">&nbsp;
                                    <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' runat="server" value='Update' name='btnUpdate'  />
				                    <%  If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "ASSOENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
				                        Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
				                        %>
                                </td>
                                
			                    <%If mnuBusinessDone.DisplayVisible Then %>
				                    <td style="WIDTH: 80px; HEIGHT: 20px">
                                     <cc1:C1Menu ID="mnuBusinessDone" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                                    </td>
                                    <td nowrap align="right">&nbsp;</td>
			                    <%End If %>
					        </tr>
					    </table>
			        </td>
			     </tr>
		            		
				<%If lblErrorMsg.Visible Then%>
				<tr>
				    <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom BorderRight">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>
				<%End If%>
			</table>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<!-- Name, Short Name, Approve  ----------------------------->
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2" style="width:1%">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td nowrap width="70%" colspan='3' class="BorderRight BorderBottom" >
						<%Response.Write("<input id='txtName' name='txtName' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("Name"), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='11'>")%>
					</td>

					<td nowrap width="9%" colspan='2' align='right' class="BorderRight BorderBottom">&nbsp;
						<%
						    bVal = intMode <> 0
						    Response.Write("<input type='checkbox' id='chkEnable' name='chkEnable' " & IIf(bVal, "", "disabled") & " " & IIf(Val(dtHdr.Rows(0).Item("recEnable")) > 0, "checked", "") & " value='1' />")
						    Response.Write("&nbsp;<a class='questext2' " & IIf(bVal, "", "disabled") & " href=javascript:SetCheckBoxByID('chkEnable','',true) >Active</a>&nbsp;")

						    If dtHdr.Rows(0).Item("pRowID") <> "" And (strAssociateTypeID = "01" Or strAssociateTypeID = "02") Then
						        Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;")
						        bVal = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "037", strAssociateTypeID) And intMode <> 0
						        Response.Write("<input type='checkbox' id='ChkApprove' name='ChkApprove' " & IIf(bVal, "", "disabled") & " " & IIf(dtHdr.Rows(0).Item("ApproveDt") Is DBNull.Value, "", "Checked") & " value='1' />")
						        Response.Write("&nbsp;<a class='questext2' " & IIf(bVal, "", "disabled") & " href=javascript:SetCheckBoxByID('ChkApprove','',true) >Approve</a>&nbsp;")
						    End If
						%>
					</td>

					<td nowrap class="BorderRight BorderBottom questext2" width='2%'>&nbsp;Code&nbsp;</td>
					<td nowrap colspan='2' class="BorderRightSilver BorderBottom" width='2%'>
						<%Response.Write("<input id='txtAbb' name='txtAbb' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("Abbrv"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2 Bold' style='width:99%' TabIndex='13' />")%>
					</td>
                    <% 
                        If Val(strAssociateTypeID) = 91 Then
                       
                     Response.Write("<td rowspan='5' colspan='4' width='25%' align='center' valign='center' class='BorderRight'>")
       If Trim(strImageFileName) <> "" Then
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                   & "Images\AssoImage\" & Trim(dtHdr.Rows(0).Item("LogoImage"))
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                   "&Width=150&Height=100"
                            Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
        Else : Response.Write("&nbsp;")
        End If
                            Response.Write("</td>")
                        End If%>
				</tr>

				<!-- Display Name, Color Code, Group  ----------------------------->
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2">&nbsp;Display As&nbsp;</td>
					<td nowrap width="70%" colspan='<%=IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0,"3","5")%>' class="BorderRight BorderBottom" >
						<%Response.Write("<input id='txtDispName' name='txtDispName' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("DisplayName"), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode < 1 Or (Val(strAssociateTypeID) = 91 And Trim(dtHdr.Rows(0).Item("CoRowID")) <> ""), " readonly ", "") & " class='InputNoBorder questext2' style='width:100%' TabIndex='12'>")%>
					</td>

                    <%
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif"
                            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Color&nbsp;</td>")
                            Response.Write("<td nowrap width='8%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                        %>
                            <asp:dropdownlist id="CboColorCode"  runat="server" Height="22" Width="80px" CssClass="questext2"></asp:dropdownlist>
                        <%  
                            If Not CboColorCode.Visible And CboColorCode.Items.Count > 0 Then
                                Response.Write("&nbsp;<span class='questext2'>" & CboColorCode.SelectedItem.Text & "</span>")
                            End If
                            Response.Write("&nbsp;")

                            If dtHdr.Rows(0).Item("Count") <> 0 Then
                                Response.Write("<img style='cursor: pointer' alt='Color History' src='" & strValue & "' onclick='CallHistory()' />")
                            End If
                            Response.Write("</td>")
                        End If
                    %>

					<td nowrap class="BorderRight BorderBottom questext2" width='2%'>
						<%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "040" & Chr(34) & "," & Chr(34) & strAssociateTypeID & Chr(34) & ")'>Group</a>", "Group")%>
						&nbsp;</td>
					<td nowrap class="BorderRightSilver BorderBottom questext2" colspan='2'>
						<%
						    Response.Write("<input id='hdGroup' name='hdGroup' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("GroupName"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%; cursor:pointer' onclick='ShowGroup()'>")
						    Response.Write("<input type=hidden value='" & dtHdr.Rows(0).Item("GroupID") & "' id='hdGroupID' name='hdGroupID' TabIndex='15' > ")
						    If intMode <> 0 Then
						        Response.Write("<img style='cursor: pointer' onclick='GroupHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
						    End If
						%>
					</td>
				</tr>

				<!-- Email, Web URL, Category ---------------------------------->
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2">&nbsp;Email&nbsp;</td>
					<td nowrap colspan='3' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtMail' name='txtMail' readonly type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("Email"), "'", "&#39;") & "' onblur='checkEmail(this,1)'  class='InputNoBorder questext2' style='width:100%' />")%>
					</td>

					<td nowrap width="1%" class="BorderRight BorderBottom questext2">&nbsp;Web&nbsp;</td>
					<td nowrap width="8%" class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtUrl' name='txtUrl' Readonly  type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WebUrl"), "'", "&#39;") & "' onblur='checkWebURL(this,1)'  class='InputNoBorder questext2' style='width:240px' />")%>
					</td>

					<td nowrap width="2%" class="BorderRight BorderBottom questext2">
						    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "305" & Chr(34) & "," & Chr(34) & strAssociateTypeID & Chr(34) & ")'>Category</a>", "Category") & "&nbsp;"%>
						&nbsp;</td>
					<td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					    <asp:dropdownlist id="cboCategory" runat="server" Height="22" Width="180px" CssClass="questext2" TabIndex="17"></asp:dropdownlist>
						<%
						    If Not cboCategory.Visible And cboCategory.Items.Count > 0 Then
						        Response.Write("&nbsp;<span class='questext2'>" & cboCategory.SelectedItem.Text & "</span>&nbsp;")
						    ElseIf Not cboCategory.Visible Then
						        Response.Write("&nbsp;")
						    End If
						%>
					</td>
				</tr>

				<!-- Phone, Fax, IC Format ---------------------------------->
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2">&nbsp;Phone&nbsp;</td>
					<td nowrap colspan='3' class="BorderRight BorderBottom">
                        <%
                            strValue = ""
                            strValue = Trim(dtHdr.Rows(0).Item("PhoneNo1"))
                            If Trim(dtHdr.Rows(0).Item("PhoneNo2")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", " / ") & Trim(dtHdr.Rows(0).Item("PhoneNo2"))
                            If Trim(dtHdr.Rows(0).Item("PhoneNo3")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", " / ") & Trim(dtHdr.Rows(0).Item("PhoneNo3"))

                            If Trim(dtHdr.Rows(0).Item("CityCode")) <> "" Then strValue = Trim(dtHdr.Rows(0).Item("CityCode")) & IIf(Trim(strValue) = "", "", " - ") & strValue
                            If Trim(dtHdr.Rows(0).Item("CountryCode")) <> "" Then strValue = Trim(dtHdr.Rows(0).Item("CountryCode")) & IIf(Trim(strValue) = "", "", " - ") & strValue

                            Response.Write("<input id='txtPhoneInfo' name='txtPhoneInfo' type='text' readonly value='" & Replace(strValue, "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:100%' />")
                            Response.Write("<input type='hidden' id='txtCCode' name='txtCCode' value='" & Replace(dtHdr.Rows(0).Item("CountryCode"), "'", "&#39;") & "' />")
                            Response.Write("<input type='hidden' id='txtCityCode' name='txtCityCode' value='" & Replace(dtHdr.Rows(0).Item("CityCode"), "'", "&#39;") & "' />")
                            Response.Write("<input type='hidden' id='txtPhone1' name='txtPhone1' value='" & Replace(dtHdr.Rows(0).Item("PhoneNo1"), "'", "&#39;") & "' />")
                            Response.Write("<input type='hidden' id='txtPhone2' name='txtPhone2' value='" & Replace(dtHdr.Rows(0).Item("PhoneNo2"), "'", "&#39;") & "' />")
                            Response.Write("<input type='hidden' id='txtPhone3' name='txtPhone3' value='" & Replace(dtHdr.Rows(0).Item("PhoneNo3"), "'", "&#39;") & "' />")
                        %>
					</td>

					<%If Trim(strAssociateTypeID) = "01" Then%>
                     <td nowrap width="1%" class="BorderRight BorderBottom questext2">&nbsp;GST&nbsp;</td>
                     <%End If %>
                      <%If Trim(strAssociateTypeID) <> "01" Then%>
                      <td nowrap width="1%" class="BorderRight BorderBottom questext2">&nbsp;Fax&nbsp;</td>
                       <%End If %>
					<td nowrap width="8%" class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtFax' name='txtFax' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("Fax"), "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:99%' />")%>
					</td>
                    <%
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>")
                        If InStr("__91__", strAssociateTypeID) > 0 Then
                            Response.Write("&nbsp;Corporate Identity No.&nbsp;")
                        Else : Response.Write("&nbsp;TIN&nbsp;")
                        End If
                        Response.Write("</td>")
                        
                        Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderBottom questext2'>")
                        If InStr("__91__", strAssociateTypeID) > 0 Then
                            Response.Write("<input id='txtCIN' name='txtCIN' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("CIN")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " style='width:99%' class='InputNoBorder questext2' TabIndex='18' />")
                        Else : Response.Write("<input id='txtTIN' name='txtTIN' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("TIN")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
                        End If
                        Response.Write("</td>")
                    %>
				</tr>

				<!-- Introduced By, Introduced On, IC Number ---------------------------------->
                <%If InStr("__01__02__81__82__", strAssociateTypeID) > 0 Then%>
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2">&nbsp;Introduced by&nbsp;</td>
					<td nowrap colspan='3' class="BorderRight BorderBottom">
						<%Response.write("<input id='txtIntroBy' name='txtIntroBy' type='text' maxLength='50' value='" & dtHdr.rows(0).item("IntroBy") & "' " & iif(intMode>0,""," readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='19'>")%>
					</td>

					<td nowrap width="1%" class="BorderRight BorderBottom questext2">&nbsp;On&nbsp;</td>
					<td nowrap width="8%" class="BorderRight BorderBottom">
						   <%
						       Response.Write(FrontObject.GetC1DateTextHTML("txtIntroON", "hdIntroON", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("IntroON")), , intMode > 0, False, 0, True, "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
						   %>
					</td>

					<td nowrap width="2%" class="BorderRight BorderBottom questext2">&nbsp;</td>
					<td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">&nbsp;</td>
				</tr>
                <%End If %>

				<!-- Work Flow, Shipped Date ----------------------------------->
                <%If Trim(strAssociateTypeID) = "01" Then%>
				<tr>
					<td nowrap class="BorderLeftSilver BorderRight BorderBottom questext2 Bold">&nbsp;Work Flow&nbsp;</td>
					<td nowrap width="1%" class="BorderRight BorderBottom questext2">
                        <%
                            Response.Write("&nbsp;<a class='questions' href='javascript:CallForm(" & Chr(34) & "TNAMASTERNAV" & Chr(34) & "," & Chr(34) & "21" & Chr(34) & ")'>")
                            Response.Write("Purchase Order</a>&nbsp;")
                        %>
                    </td>
					<td nowrap colspan='2' class="BorderRight BorderBottom">
                        <%
                            Response.Write("<input id='hdWorkFlowDs' name='hdWorkFlowDs' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WorkFlowDs"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:180px; cursor :pointer' onclick='javascript:CallForm(" & Chr(34) & "TNAMASTERENTRY" & Chr(34) & "," & Chr(34) & "21" & Chr(34) & ")' />")
                            Response.Write("<input type='hidden' id='hdWorkFlowID' name='hdWorkFlowID' value='" & Trim(dtHdr.Rows(0).Item("WorkFlowID")) & "' />")
                            If intMode <> 0 Then
                                Response.Write("&nbsp;<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "229" & Chr(34) & "," & Chr(34) & "hdWorkFlowID" & Chr(34) & "," & Chr(34) & "hdWorkFlowDs" & Chr(34) & ",0)' alt='Select Purchase Order Activity Template' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='125' />")
                            End If
                        %>
					</td>

					<td nowrap width="1%" class="BorderRight BorderBottom questext2">
                        <%
                            Response.Write("&nbsp;<a class='questions' href='javascript:CallForm(" & Chr(34) & "TNAMASTERNAV" & Chr(34) & "," & Chr(34) & "10" & Chr(34) & ")'>")
                            Response.Write("Sampling</a>&nbsp;")
                        %>
                    </td>
					<td nowrap width="8%" class="BorderRightSilver BorderBottom">
                        <%
                            Response.Write("<input id='hdSRWorkFlowDs' name='hdSRWorkFlowDs' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("SRWorkFlowDs"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:160px; cursor :pointer' onclick='javascript:CallForm(" & Chr(34) & "TNAMASTERENTRY" & Chr(34) & "," & Chr(34) & "10" & Chr(34) & ")' />")
                            Response.Write("<input type='hidden' id='hdSRWorkFlowID' name='hdSRWorkFlowID' value='" & Trim(dtHdr.Rows(0).Item("SRWorkFlowID")) & "' />")
                            If intMode <> 0 Then
                                Response.Write("&nbsp;<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "229" & Chr(34) & "," & Chr(34) & "hdSRWorkFlowID" & Chr(34) & "," & Chr(34) & "hdSRWorkFlowDs" & Chr(34) & ",10)' alt='Select Sampling Activity Template' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='125' />")
                            End If
                        %>
					</td>

					<td nowrap width="2%" class="BorderRight BorderBottom questext2">&nbsp;Shipped Date&nbsp;</td>
					<td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					    <asp:dropdownlist id="cboShipmentActual" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						<%
						    If Not cboShipmentActual.Visible And cboShipmentActual.Items.Count > 0 Then
						        Response.Write("&nbsp;<span class='questext2'>" & cboShipmentActual.SelectedItem.Text & "</span>&nbsp;")
						    ElseIf Not cboShipmentActual.Visible Then
						        Response.Write("&nbsp;")
						    End If
						%>
					</td>
				</tr>
                <%End If %>

				<!-- Address, Currency / Turnover / RBI Code ------------------------------------>
				<tr>
					<td nowrap rowspan='<%=Iif(strAssociateTypeID = "02", 6, Iif(strAssociateTypeID = "01", 6, Iif(strAssociateTypeID = "91",6,1)))%>' valign='top' class="BorderLeftSilver BorderRight BorderBottom questext2">
					    <%="&nbsp;" & IIf(Trim(dtHdr.Rows(0).Item("pRowID")) <> "", "<a class='AncHomePage' href='javascript:AddrDtlEdit(" & Chr(34) & Trim(dtHdr.Rows(0).Item("AddressRowID")) & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")'>Address</a>", "Address") & "&nbsp;"%>
					</td>
					<td rowspan='<%=Iif(InStr("__01__02__", strAssociateTypeID) > 0, 6, Iif(strAssociateTypeID = "91", 6, 1))%>' colspan='<%=Iif(InStr("__01__02__91__", strAssociateTypeID) > 0, 5, 8)%>' valign='top' class="BorderRightSilver BorderBottom questext2">
						<%
						    strValue = Trim(Replace(dtHdr.Rows(0).Item("Address"), Chr(13), "<br>"))
						    strValue2 = Trim(dtHdr.Rows(0).Item("City"))
						    strValue2 &= IIf(strValue2 <> "" And Trim(dtHdr.Rows(0).Item("Zip")) <> "", "&nbsp;-&nbsp;", "")
						    strValue2 &= Trim(dtHdr.Rows(0).Item("Zip"))
						    strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						    strValue &= strValue2
						    strValue2 = Trim(dtHdr.Rows(0).Item("State"))
						    strValue2 &= IIf(strValue2 <> "" And Trim(dtHdr.Rows(0).Item("CountryName")) <> "", ",&nbsp;", "")
						    strValue2 &= Trim(dtHdr.Rows(0).Item("CountryName"))
						    strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
						    strValue &= strValue2
						    strValue &= IIf(strValue = "", "&nbsp;", "")
						    If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then Response.Write("<a class='questext' href='javascript:AddrDtlEdit(" & Chr(34) & Trim(dtHdr.Rows(0).Item("AddressRowID")) & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")'>")
						    Response.Write(strValue)
						%>
					</td>
					<%if strAssociateTypeID = "01" Then%> 
					    <td nowrap class="BorderRight BorderBottom questext2">
					        <%="&nbsp;" & Iif(CommonFxn.User.ContactType < 1,"<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "180" & Chr(34) & ")'>Currency</a>","Currency") & "&nbsp;"%>
					    </td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboCurrency" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboCurrency.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboCurrency.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
                    <%ElseIf strAssociateTypeID = "02" Then%> 
					    <td nowrap colspan='3' align="center" class="silver BorderTopSilver BorderRightSilver questext2 Bold">
					        &nbsp;Turnover&nbsp;
					    </td>
                    <%ElseIf strAssociateTypeID = "91" Then%>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;RBI Code&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtRBI' name='txtRBI' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("RBI")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " style='width:99%' class='InputNoBorder questext2' TabIndex='18' />")
					        %>
					    </td>
                    <%End If%> 
				</tr>

				<!-- Price Terms / Turnover in Rs / IEC --------------------------------->
				<%if strAssociateTypeID = "01" Then%> 
				    <tr>
					    <td nowrap class="BorderRight BorderBottom questext2">
					        <%="&nbsp;" & Iif(CommonFxn.User.ContactType < 1,"<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "165" & Chr(34) & ")'>Price Terms</a>","Price Terms") & "&nbsp;"%>
					    </td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboPriceTerm" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboPriceTerm.Visible And cboPriceTerm.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboPriceTerm.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboPriceTerm.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
				    </tr>
                <%ElseIf strAssociateTypeID = "02" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;In Rs.&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtTurnoverRs' name='txtTurnoverRs' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("RsTurnover")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " style='width:99%' class='InputNoBorder questext2' TabIndex='18' />")
					        %>
					    </td>
				    </tr>
                <%ElseIf strAssociateTypeID = "91" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;IEC&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtIEC' name='txtIEC' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("IEC")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " style='width:99%' class='InputNoBorder questext2' TabIndex='18' />")
					        %>
					    </td>
				    </tr>
                <%End If%> 

				<!-- Payment Terms / Turnover in US $ ------------------------------->
				<%if strAssociateTypeID = "01" Then%> 
				    <tr>
					    <td nowrap class="BorderRight BorderBottom questext2">
					        <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "170" & Chr(34) & ")'>Payment</a>", "Payment") & "&nbsp;"%>
					    </td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboPayTerm" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboPayTerm.Visible And cboPayTerm.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboPayTerm.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboPayTerm.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
                   </tr>
                <%ElseIf strAssociateTypeID = "02" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;In US $&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtTurnoverDollars' name='txtTurnoverDollars' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("DollarTurnover")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & "  style='width:99%' class='InputNoBorder questext2' TabIndex='17' />")
					        %>
					    </td>
				    </tr>
                <%ElseIf strAssociateTypeID = "91" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;PAN&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtPAN' name='txtPAN' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("PAN")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & "  style='width:99%' class='InputNoBorder questext2' TabIndex='17' />")
					        %>
					    </td>
				    </tr>
                <%End If%> 

				<!-- Ship Via / Turnover Year / TAN / CST / TIN ------------------>
				<%if strAssociateTypeID = "01" Then%> 
				    <tr>
					    <td nowrap class="BorderRight BorderBottom questext2">
					        <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "175" & Chr(34) & ")'>Ship Via</a>", "Ship Via") & "&nbsp;"%>
					    </td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboShipVia" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboShipVia.Visible And cboShipVia.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboShipVia.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboShipVia.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
                    </tr>
                <%ElseIf strAssociateTypeID = "02" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;For the year&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtYear' name='txtYear' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("TurnoverYear")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
					        %>
					    </td>
 				    </tr>
                <%ElseIf strAssociateTypeID = "91" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;TAN&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtTAN' name='txtTAN' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("TAN")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
					        %>
					    </td>
 				    </tr>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;CST&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtCST' name='txtCST' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("CST")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
					        %>
					    </td>
 				    </tr>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;TIN&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtTIN' name='txtTIN' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("TIN")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
					        %>
					    </td>
                        <%
                            If Val(strAssociateTypeID) = 91 Then
                                
                           
                                Response.Write("<td noWrap width='13%' colspan='2' align='right' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>")
                                If intMode <> 0 Then
    %>
    <input type="file" id="inpfileup" name="inpfileup" runat="server" class="InputButtonBorder"
        style="width: 70px;" />
    <%
    End If
    Response.Write("&nbsp;</td>")

    Response.Write("<td noWrap width='12%' colspan='2' align='right' valign='middle' class='BorderRight BorderTop BorderBottom questext2'>&nbsp;")
    'If btnRemImage.Visible Then
        
    'End If
    Response.Write("<input type='button' id='btnRemoveImage' name='btnRemoveImage' value='Remove' onclick='ClickButton(GetObjectByID(" & Chr(34) & "btnRemImage" & Chr(34) & "))' class='inputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
    Response.Write("</td>")
     End If
    %>
 				    </tr>
               <%End If%> 

				<!-- Shipment Term / Establishment Year ------------------------------>
				<%if strAssociateTypeID = "01" Then%> 
				    <tr>
					    <td nowrap class="BorderRight BorderBottom questext2">
					        <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "160" & Chr(34) & ")'>Shipment Term</a>", "Shipment Term") & "&nbsp;"%>
					    </td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboShipmentTerm" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboShipmentTerm.Visible And cboShipmentTerm.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboShipVia.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboShipmentTerm.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
                    </tr>
                <%ElseIf strAssociateTypeID = "02" Then%>
                    <tr>
                        <td nowrap colspan='3' align="center" class="silver BorderRightSilver questext2 Bold">
					        &nbsp;Establishment&nbsp;
					    </td>
				    </tr>
               <%End If%> 

				<!-- Container Info / Establishment Year ------------------------------>
				<%if strAssociateTypeID = "01" Then%> 
				    <tr>
					    <td nowrap class="BorderRight BorderBottom questext2">&nbsp;Container&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboContainerInfo" runat="server" CssClass="questext2" Height="22" Width="100%" TabIndex="15"></asp:dropdownlist>
						    <%
						        If Not cboContainerInfo.Visible And cboContainerInfo.Items.Count > 0 Then
						            Response.Write("&nbsp;<span class='questext2'>" & cboContainerInfo.SelectedItem.Text & "</span>&nbsp;")
						        ElseIf Not cboContainerInfo.Visible Then
						            Response.Write("&nbsp;")
						        End If
						    %>
					    </td>
                    </tr>
                <%ElseIf strAssociateTypeID = "02" Then%>
                    <tr>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;Year&nbsp;</td>
					    <td nowrap colspan='2' class="BorderRightSilver BorderBottom questext2">
					        <%
					            Response.Write("<input id='txtYearEst' name='txtYearEst' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("EstYear")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='15' />")
					        %>
					    </td>
 				    </tr>
               <%End If%> 

			    <!---------- Team, Commissions ---------------------------->
                <%
                    Dim strTeamAnchorString, strAssoSubTeamValue As String
                    Dim dblCommissionsPage, dblCommLeadTime As Double
                    If dtHdr.Rows(0).Item("pRowID") <> "" And (strAssociateTypeID = "01" Or strAssociateTypeID = "02") Then
                        Response.Write("<tr height='28'>")

                        ' -- Team -----------------------------------
                        strTeamAnchorString = "javascript:TeamAssociate(" & Chr(34) & Chr(34) & ")"

                        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderTop BorderBottom questext2'>&nbsp;Team - " & IIf(strAssociateTypeID = "01", "M R", "Q R") & "&nbsp;</td>")
                        Response.Write("<td colspan=" & IIf(blnCommissionView, 5, 8) & " align='left' class='BorderRightSilver BorderTop BorderBottom questext2 Bold'>")
                        If InStr("__000__100__", "_" & strTeamDef & "_") > 0 And intMode > 0 Then
                            strAssoSubTeamValue = ""
                            If dtTeamInfo.Rows.Count > 0 Then
                                strAssoSubTeamValue = dtTeamInfo.Rows(0).Item("SubTeamID")
                            End If
                            Response.Write("<select id='cboAssoTeam' name='cboAssoTeam' class='InputBorder' onclick='SetComboValue(this.value, document.Form1.hdAssoTeam)' ></select>")
                            Response.Write("<input type='hidden' name='hdAssoTeam' id='hdAssoTeam' value='" & strAssoSubTeamValue & "' />")
                            If dtProduct.Rows.Count > 1 Then Response.Write("&nbsp;<img style='cursor: pointer' src='../../sysImages/redo.gif' alt='Product wise Teams' onclick='" & strTeamAnchorString & "'>")
                                                                                           ElseIf strAssociateTypeID = "02" Or (strAssociateTypeID = "01" And InStr("__101__", "_" & strTeamDef & "_") > 0) Then
                                                                                               Response.Write("<a class='AncHomePage' href='" & strTeamAnchorString & "'>" & strDisplayTeam & "</a>")
                                                                                           Else
                                                                                               Response.Write("" & strDisplayTeam & "")
                                                                                           End If
                                                                                           ' -------------------------------------------

                                                                                           ' -- Commission -----------------------------
                                                                                           If blnCommissionView Then
                                                                                               strTeamAnchorString = "javascript:CommisionAssociate(" & Chr(34) & Chr(34) & ")"
                                                                                               Response.Write("<td nowrap class='BorderRight BorderBottom BorderTop questext2'>&nbsp;Commissions&nbsp;</td>")
                                                                                               If InStr("__000__100__", "_" & strCommDef & "_") > 0 And intMode > 0 Then
                                                                                                   dblCommissionsPage = 0 : dblCommLeadTime = 0
                                                                                                   If dtCommInfo.Rows.Count > 0 Then
                                                                                                       dblCommissionsPage = dtCommInfo.Rows(0).Item("Commissions")
                                                                                                       dblCommLeadTime = dtCommInfo.Rows(0).Item("LeadTime")
                                                                                                   End If
                                                                                                   Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom questext2'>")
                                                                                                   Response.Write("<input id='txtAssoCommissionsPage' name='txtAssoCommissionsPage' type='text' maxLength='10' value='" & Format(dblCommissionsPage, "0.##") & "' " & IIf(intMode > 0, " onblur='checkPercentage(this)' ", " readonly ") & " class='InputBorder questext2' style='width:60px; text-Align:right' />&nbsp;%&nbsp;")
                                                                                                   Response.Write("</td>")
                                
                                                                                                   Response.Write("<td nowrap class='BorderRightSilver BorderTop BorderBottom questext2'>&nbsp;In&nbsp;")
                                                                                                   Response.Write("<input id='txtAssoCommissionsLeadTime' name='txtAssoCommissionsLeadTime' type='text' maxLength='10' value='" & Format(dblCommLeadTime, "0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,2)' ", " readonly ") & " class='InputBorder questext2' style='width:40px; text-Align:right' />&nbsp;days")
                                                                                                   If dtProduct.Rows.Count > 1 Then Response.Write("&nbsp;&nbsp;<img style='cursor: pointer' src='../../sysImages/redo.gif' alt='Product wise Commission Rate' onclick='" & strTeamAnchorString & "'>")
                                                                                                   Response.Write("</td>")
                                                                                               ElseIf strAssociateTypeID = "02" Or (strAssociateTypeID = "01" And InStr("__101__", "_" & strCommDef & "_") > 0) Then
                                                                                                   Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderTop BorderBottom questext2'>&nbsp;")
                                                                                                   Response.Write("<a class='AncHomePage' href='" & strTeamAnchorString & "'>" & strDisplayComm & "</a>")
                                                                                                   Response.Write("</td>")
                                                                                               Else
                                                                                                   Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderTop BorderBottom questext2 Bold'>&nbsp;")
                                                                                                   Response.Write("" & strDisplayComm & "")
                                                                                                   Response.Write("</td>")
                                                                                               End If
                                                                                           End If
                        ' -------------------------------------------

                        Response.Write("</tr>")
                    End If
                %>

                <!---------- Vendor Production Capacity ---------------------------->
                <%
                    Response.Write("<tr style ='display:" & IIf(strAssociateTypeID = "01", "none", "") & " '>")
                    Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderBottom questext2'>&nbsp;Production Capacity&nbsp;</td>")
                    Response.Write("<td nowrap width='70%' colspan='5' class='BorderRightSilver BorderBottom'>")
                    Response.Write("<input id='txtvendorprod' name='txtvendorprod' type='text' onblur='ValidateNumeric(this,0)' value='" & dtHdr.Rows(0).Item("VendorProCapcity") & "' class='InputNoBorder questext2' style='width:20%' TabIndex='50'>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>&nbsp;GSTIN &nbsp;</td>")
                    Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderBottom'>")
                    Response.Write("<input id='txtST' name='txtST' type='text' maxLength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("ST")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:99%' TabIndex='16' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    %>

                <!---------- Division wise commission % for INdian Inc ---------------------------->
                <%  If CommonFxn.GetValidationValue("111") > 0 Then
                        Response.Write("<tr style ='display:" & IIf(strAssociateTypeID = "01", "", "none") & " '>")
                        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderBottom questext2'>&nbsp;&nbsp;</td>")
                        Response.Write("<td nowrap width='70%' colspan='5' class='BorderRightSilver BorderBottom'>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>&nbsp;DC%&nbsp;</td>")
                        Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderBottom'>")
                        Response.Write("<input id='txtDCPage' name='txtDCPage' type='text' onblur='checkInteger(this,0)' value='" & dtHdr.Rows(0).Item("DCPage") & "' class='InputNoBorder questext2' style='width:20%; text-align:right;' TabIndex='50'>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("<tr style ='display:" & IIf(strAssociateTypeID = "01", "", "none") & " '>")
                        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderBottom questext2'>&nbsp;&nbsp;</td>")
                        Response.Write("<td nowrap width='70%' colspan='5' class='BorderRightSilver BorderBottom'>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>&nbsp;PM %&nbsp;</td>")
                        Response.Write("<td nowrap colspan='2' class='BorderRightSilver BorderBottom'>")
                        Response.Write("<input id='txtPMPage' name='txtPMPage' type='text' onblur='checkInteger(this,0)' value='" & dtHdr.Rows(0).Item("PMPage") & "' class='InputNoBorder questext2' style='width:20%; text-align:right;' TabIndex='50'>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("<tr style ='display:" & IIf(strAssociateTypeID = "01", "", "none") & " '>")
                        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderBottom questext2'>&nbsp;&nbsp;</td>")
                        Response.Write("<td nowrap width='70%' colspan='5' class='BorderRightSilver BorderBottom'>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap colspan='3' class='BorderRightSilver BorderBottom'>")
                        Response.Write("<input type='checkbox' id='chkGSTApplicable' name='chkGSTApplicable' " & IIf(Val(dtHdr.Rows(0).Item("GSTApplicable")) > 0, "checked", "") & " value='1' />")
                        Response.Write("&nbsp;<a class='questext2' href=javascript:SetCheckBoxByID('chkGSTApplicable','',true) >&nbsp;GST Applicable On Debit Note&nbsp;</a>&nbsp;")
                        
                        ' Response.Write("<input type='checkbox' id='chkGSTApplicable' name='chkGSTApplicable' checked=''  value='" & dtHdr.Rows(0).Item("GSTApplicable") & "' class='InputNoBorder questext2' style='width:20%; text-align:right;' TabIndex='51'>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                End If  %>

              
				<!-- Business Target, Shortage Allowed ------------------------------------>
               <%if strAssociateTypeID = "01" OrElse strAssociateTypeID = "02" Then%> 
				    <tr>
                        <td align="center" class="silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold" colspan='6' nowrap="nowrap">
						    <%Response.Write("<input id='txtFiscalYearMsg' name='txtFiscalYearMsg' type='text' value='" & IIf(strAssociateTypeID = "01","Business Projections ","Turnover ") & "for the year' readonly onclick='OpenFiscalYear()' style='width:99%; text-align:center; cursor:pointer' class='InputNoBorder silver questext2 Bold' />")%>  
                        </td>
                        <td align="center" class="silver BorderTopSilver BorderRightSilver questext2 Bold" colspan='3' nowrap="nowrap">
                            &nbsp;Shortage Allowed&nbsp;</td>
                    </tr>

				    <tr>
					    <td nowrap colspan='6' align='center' class="BorderLeftSilver BorderRightSilver BorderBottom questext2">
					        <asp:dropdownlist id="cboFiscalYear" runat="server" CssClass="questext2" Height="22" Width="0px" TabIndex="15" style="visibility: hidden"></asp:dropdownlist>
					        <%
					            Response.Write("<input type='button' id='btnFiscalYearBack' name='btnFiscalYearBack' value='<' onclick='ChangeFiscalYear(-1)' class='InputButtonBorder XXSmall' style='WIDTH: 24px; HEIGHT: 18px' />")
					            Response.Write("<input type='text' id='txtFiscalYearValue' name='txtFiscalYearValue' value='" & Format(dtHdr.Rows(0).Item("BusinessProjection"), "0.##") & "' " & IIf(intMode > 0 And dtDept.Rows.Count < 1, " onblur='checkNumeric(this,1)' ", " readonly ") & " style='width:120px; text-align:center' class='InputNoBorder questext2 Bold' />")
					            Response.Write("<input type='button' id='btnFiscalYearNext' name='btnFiscalYearNext' value='>' onclick='ChangeFiscalYear(1)' class='InputButtonBorder XXSmall' style='WIDTH: 24px; HEIGHT: 18px' />")
						    %>  
                        </td>
                        <td nowrap class="BorderRight BorderBottom questext2">&nbsp;Deviation&nbsp;</td>
					    <td nowrap align='right' class="BorderRight BorderBottom">
					       <%Response.Write("&nbsp;<span class='Bold'>-</span>&nbsp;<input id='txtShortageAllowed' name='txtShortageAllowed' type='text' maxLength='6' value='" & Format(dtHdr.Rows(0).Item("ShortageAllowed"), "0.##") & "' " & IIf(intMode > 0, " onblur='CheckShortageQty(this,0)' ", " readonly ") & " style='width:40px; text-align:right' class='InputBorder' />&nbsp;%")%>  
					    </td>
					    <td nowrap class="BorderRightSilver BorderBottom">
					       <%Response.Write("&nbsp;<span class='Bold'>+</span>&nbsp;<input id='txtExcessAllowed' name='txtExcessAllowed' type='text' maxLength='6' value='" & Format(dtHdr.Rows(0).Item("ExcessAllowed"), "0.##") & "' " & IIf(intMode > 0, " onblur='CheckShortageQty(this,1)' ", " readonly ") & " style='width:40px; text-align:right' class='InputBorder' />&nbsp;%")%>  
					    </td>
                    </tr>
               <%End If%> 

				<!-- GAP ---->
				<tr><td nowrap colspan='9' class="BorderTopSilver FourPX" >&nbsp;</td></tr>

            <!---------- Yellow Band ---------------------------------------------->
                <%
                    Dim strCommText, strCommStyle, sContext As String
                    If dtHdr.Rows(0).Item("pRowID") <> "" Then
                        sContext = Trim(strProfile) & ": " & Trim(dtHdr.Rows(0).Item("DisplayName"))
                        sContext = FrontObject.FixURL(sContext, False)

                        Response.Write("<tr><td colspan='9' class='FourPX'>&nbsp;</td></tr>")
                        Response.Write("<tr bgcolor='lightyellow'><td nowrap align='center' colspan='9' valign='top'>&nbsp;")
                        If strAssociateTypeID = "01" Or strAssociateTypeID = "02" Then
                            'sdfsdfs
                        Else
                            strValue = "jsCallMasterForm(" & Chr(34) & "UDP" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(strAssociateTypeID) & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & ")"
                            Response.Write("<a id='bottom' href='javascript:" & strValue & "' class='questions'>More Details</a>")
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        End If

                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText(strAssociateTypeID, strpRowID, strCommStyle, CommonFxn.User.ID, False)
                        strValue = "jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(strAssociateTypeID) & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        Response.Write("<a href='javascript:" & strValue & "' class='" & strCommStyle & "'>" & strCommText & "</a>")

                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        strValue = "jsCallMasterForm(" & Chr(34) & "MAN_ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(strAssociateTypeID) & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        Response.Write("<a href='javascript:" & strValue & "' class='questions" & IIf(dtHdr.Rows(0).Item("MandatoryEnclCount") > 0, " Bold", "") & "'>")
                        Response.Write("" & Format(dtHdr.Rows(0).Item("MandatoryEnclCount"), "0") & " Mandatory Enclosure(s)</a>")

                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        strValue = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(strAssociateTypeID) & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        Response.Write("<a href='javascript:" & strValue & "' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                        Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")

                        '----------------------------------------------------------------------------------------
                        If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                            Response.Write("<a href='javascript:CallPrintCriteria(" & Chr(34) & "ASSOCIATEPROFILE" & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & ")' class='questext XXSmall'>Print Profile</a>")
                            ' Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='CallPrintCriteria(" & Chr(34) & "ASSOCIATEPROFILE" & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                        End If

                        If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "039", "02") And strAssociateTypeID = "02" Then
                            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                            Response.Write("<a href='javascript:CallPrintCriteria(" & Chr(34) & "VENDORPROFILE" & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & ")' class='questext XXSmall'>Vendor Profile</a>")
                        End If

                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
                        Response.Write("</td></tr>")
                    End If
	            %>    	
				<tr><td colspan="9" class='FourPX'>&nbsp;</td></tr>
			</table>
			<!--=====================================================================================================-->
            
            <!--===== TabList Div =====================================================================================-->
            <div style="padding:0 4px 0 4px;">
             <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                    <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                        <ul id="tabUL1">                                
                            <li><a id = "exHdrICFormats_a" onclick="MakeMeSelected(this.id,'exHdrICFormats')"; ><strong>Inspection Certificate</strong></a></li>
                            <li><a id = "exHdrDivision_a" onclick="MakeMeSelected(this.id,'exHdrDivision')"; ><strong>Associated Divisions</strong></a></li>
                            <li><a id = "exHdrRoles_a" onclick="MakeMeSelected(this.id,'exHdrRoles')"; ><strong>Liasion Ageny's Roles</strong></a></li>
                            <li><a id = "exHdrVendorClients_a" onclick="MakeMeSelected(this.id,'exHdrVendorClients')"; ><strong>Clients</strong></a></li>
                            <li><a id = "exHdrRolesNResponsibilities_a" onclick="MakeMeSelected(this.id,'exHdrRolesNResponsibilities')"; ><strong>Roles & Responsibilities</strong></a></li>
                            <li><a id = "exHdrProduct_a" onclick="MakeMeSelected(this.id,'exHdrProduct')"; ><strong>Products</strong></a></li>
                            <li><a id = "exHdrDepartment_a" onclick="MakeMeSelected(this.id,'exHdrDepartment')"; ><strong>Departments</strong></a></li>
                            <li><a id = "exHdrPenalties_a" onclick="MakeMeSelected(this.id,'exHdrPenalties')"; ><strong>Delay Penalties</strong></a></li>
                            <li><a id = "exHdrCustCompliance_a" onclick="MakeMeSelected(this.id,'exHdrCustCompliance')"; ><strong>Compliance</strong></a></li>
                            <li><a id = "exHdrNominatedAlliances_a" onclick="MakeMeSelected(this.id,'exHdrNominatedAlliances')"; ><strong>Nominated Alliances</strong></a></li>
                            <li><a id = "exHdrAssoAddress_a" onclick="MakeMeSelected(this.id,'exHdrAssoAddress')"; ><strong>Addresses</strong></a></li>
                            <li><a id = "exHdrAssoContact_a" onclick="MakeMeSelected(this.id,'exHdrAssoContact')"; ><strong>Contact Persons</strong></a></li>
                            <li><a id = "exHdrAssoLink_a" onclick="MakeMeSelected(this.id,'exHdrAssoLink')"; ><strong>Links</strong></a></li>
                            <li><a id = "exHdrAssoMachineInfo_a" onclick="MakeMeSelected(this.id,'exHdrAssoMachineInfo')"; ><strong>Machine Details</strong></a></li>
                            <li><a id = "exHdrUDPs_a" onclick="MakeMeSelected(this.id,'exHdrUDPs')"; ><strong>User Defined Values</strong></a></li>
                            <li><a id = "exHdrRemarks_a" onclick="MakeMeSelected(this.id,'exHdrRemarks')"; ><strong>Remarks</strong></a></li>
                        </ul>
                    </div>
                </td>
                <td class="scrollBtnContainer" style="display:none;" align="left" valign="bottom"> 
                    <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
                    <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
                </td>                    
               </tr>
            </table>
            </div>
            <!--===== TabList Container Div Start =====================================================================-->
            <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
            <%
                Dim intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
                
                If strAssociateTypeID = "01" AndAlso dtHdr.Rows(0).Item("pRowID") <> "" Then
                    
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ICFormats")
                    '================= ICFormats =============================================================
                    Response.Write("<table name='exHdrICFormats' id='exHdrICFormats' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr class='silver' height='24'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "ICFormats" & Chr(34) & ")' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgICFormats' id='exImgICFormats' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;<a id='ICFormats' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ICFormats" & Chr(34) & ")'>")
                    Response.Write("Inspection Certificate</a>&nbsp;</td>")
                    Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                    If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
                    Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ICFormats" & Chr(34) & ",true)' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                        " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr name='exICFormats' id='exICFormats' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    Response.Write("<td nowrap width='100%' colspan='6' class='BorderRight BorderLeftSilver BorderBottom questext2'>")
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>&nbsp;IC Format&nbsp;</td>")
                    Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>")
                    
                    %>
                        <asp:dropdownlist id='cboICFormat' runat='server' Height='22' Width='100%' CssClass='questext2'></asp:dropdownlist>
                    <%
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' id='tdICNumberCaption'>&nbsp;IC Number&nbsp;</td>")
                        Response.Write("<td nowrap class='BorderRight BorderBottom questext2' id='tdICNumberValue'>")
                    %>
					    <asp:dropdownlist id="cboICNumber" runat="server" Height="22" Width="100%" CssClass="questext2"></asp:dropdownlist>
                    <%   
                        Response.Write("</td>")
                        
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' id='tdICSignCaption0'>")
                        Response.Write("&nbsp;&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "076" & Chr(34) & ")'>Signatory</a>", "Signatory") & "&nbsp;&nbsp;")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='1%' align='right' class='BorderBottom questext2' id='tdICSignCaption1'>&nbsp;# 1&nbsp;</td>")
                        Response.Write("<td nowrap class='BorderRightSilver BorderBottom questext2' id='tdICSignValue1'>&nbsp;")
                    %>
					    <asp:dropdownlist id="cboICSign1" runat="server" Height="22" Width="100%" CssClass="questext2"></asp:dropdownlist>
                    <%    
                        If Not cboICSign1.Visible And cboICSign1.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboICSign1.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboICSign1.Visible Then
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td nowrap width='1%' align='right' class='BorderBottom questext2' id='tdICSignCaption2'>&nbsp;&nbsp;&nbsp;# 2&nbsp;</td>")
                        Response.Write("<td nowrap class='BorderRightSilver BorderBottom questext2' id='tdICSignValue2'>&nbsp;")
                    %>
					    <asp:dropdownlist id="cboICSign2" runat="server" Height="22" Width="100%" CssClass="questext2"></asp:dropdownlist>
                    <%   
                        If Not cboICSign2.Visible And cboICSign2.Items.Count > 0 Then
                            Response.Write("&nbsp;<span class='questext2'>" & cboICSign2.SelectedItem.Text & "</span>&nbsp;")
                        ElseIf Not cboICSign2.Visible Then
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("&nbsp;</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                        Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                        Response.Write("<tr>")
                        Response.Write("<td nowrap width='2%' class='BorderRight questext2'>&nbsp;IC Date Caption&nbsp;</td>")
                        Response.Write("<td nowrap class='BorderRight questext2'>")
                        Response.Write("<input id='txtICDateCaption' name='txtICDateCaption' type='text' maxLength='50' value='" & dtHdr.Rows(0).Item("ICDateCaption") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' >")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight questext2'>&nbsp;Inspection Date Caption&nbsp;</td>")
                        Response.Write("<td nowrap class='BorderRight questext2'>")
                        Response.Write("<input id='txtICInspDateCaption' name='txtICInspDateCaption' type='text' maxLength='50' value='" & dtHdr.Rows(0).Item("ICInspDateCaption") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' >")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                        Response.Write("</table>")
                End If 
                
                    DisplayDivisions()
                    DisplayLiasionAgencyRoles()
                    DisplayVendorClientDetails()
                    DisplayRolesNResponsibilities()
                    DisplayProducts()
                    DisplayCustomerDepartment()
                    DisplayCustomerPenalties()
                    DisplayCustomerCompliance()

                    '================= Nominated Alliances =================================================
                    intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "NominatedAlliances")
                    If dtHdr.Rows(0).Item("pRowID") <> "" And blnNominatedAlliancesApplicable Then
                        Response.Write("<table name='exHdrNominatedAlliances' id='exHdrNominatedAlliances' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='0' width='480px' border='0'>")
                        Response.Write("<tr class='silver' height='24'>")
                        Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                        Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ")' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgNominatedAlliances' id='exImgNominatedAlliances' />")
                        Response.Write("</td>")

                        Response.Write("<td nowrap colspan='2' width='92%' align='left' valign='middle' class='BorderTopSilver'>")
                        Response.Write("&nbsp;<a id='NominatedAlliance' class='questext Bold SmallCaps' " _
                            & " href='javascript:ShowTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ")'>")
                        Response.Write("Nominated Alliances")
                        If dtNominatedAlliances.Rows.Count > 0 Then Response.Write(" [" & Format(dtNominatedAlliances.Rows.Count, "##,##0") & "]")
                        Response.Write("</a>")
                        '' Response.Write("<input id='hdNominatedAlliancesID' type='hidden' name='hdNominatedAlliancesID' />")
                        Response.Write("<input type='button' name='btnNominatedAlliances_AddRow' id='btnNominatedAlliances_AddRow' onclick='NominatedAlliances_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                        Response.Write("<input type='hidden' name='hdNominatedAlliances_AddRowDs' id='hdNominatedAlliances_AddRowDs' />")
                        Response.Write("<input type='hidden' name='hdNominatedAlliances_AddRowID' id='hdNominatedAlliances_AddRowID' />")
                        Response.Write("<input type='hidden' name='hdNominatedAlliances_Save' id='hdNominatedAlliances_Save' />")
                        Response.Write("</td>")
                        Response.Write("<td name='exNominatedAlliances' id='exNominatedAlliances' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                            & " nowrap ' align='right' width='120px' valign='middle' class='BorderTopSilver'>")
                        If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
                        If intMode <> 0 Then%>

                     <cc1:C1Menu ID="mnuNominatedAlliances" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
	                    
                    <%
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ",true)' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                        " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr name='exNominatedAlliances' id='exNominatedAlliances' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
                    Response.Write("<table id='NominatedAlliances_Table' name='NominatedAlliances_Table' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'></table>")
                    Response.Write("</td></tr>")
                    Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                    Response.Write("</table>")
                End If
                '================= End - Nominated Alliances ===========================================

                '================= Address Types =======================================================
                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "AssoAddress")
                If dtHdr.Rows(0).Item("pRowID") <> "" And blnAddressApplicable Then
                    Response.Write("<table name='exHdrAssoAddress' id='exHdrAssoAddress' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr class='silver' height='24'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "AssoAddress" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgAssoAddress' id='exImgAssoAddress' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;<a id='Address' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "AssoAddress" & Chr(34) & ")'>")
                    Response.Write("Addresses")
                    If dtAdd.Rows.Count > 0 Then Response.Write(" [" & Format(dtAdd.Rows.Count, "##,##0") & "]")
                    Response.Write("</a></td>")
                    Response.Write("<td name='exAssoAddress' id='exAssoAddress' nowrap " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                        & " width='150px' align='right' valign='middle' class='BorderTopSilver'>")
                    If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
                    If intMode <> 0 Then%>

                     <cc1:C1Menu ID="mnuAddressType" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
	                    
                    <%
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "AssoAddress" & Chr(34) & ",true)' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                        " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr name='exAssoAddress' id='exAssoAddress' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    Response.Write("<td colspan='6' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
                    DisplayAddressDetails()
                    Response.Write("</td></tr>")
                    Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                    Response.Write("</table>")
                End If
                '================= End - Address Types =================================================

                '================= Contact Types =======================================================
                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "AssoContact")
                If dtHdr.Rows(0).Item("pRowID") <> "" And blnContactApplicable Then
                    Response.Write("<table name='exHdrAssoContact' id='exHdrAssoContact' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                        & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr class='silver' height='24'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                    Response.Write("<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "AssoContact" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgAssoContact' id='exImgAssoContact' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;<a id='Contact' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "AssoContact" & Chr(34) & ")'>")
                    Response.Write("Contact Persons")
                    If dtCont.Rows.Count > 0 Then Response.Write(" [" & Format(dtCont.Rows.Count, "##,##0") & "]")
                    Response.Write("</a></td>")
                    Response.Write("<td name='exAssoContact' id='exAssoContact' nowrap " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                        & " width='150px' align='right' valign='middle' class='BorderTopSilver'>")
                    If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
                    If intMode <> 0 Then%>

                     <cc1:C1Menu ID="mnuContactType" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                            
                        <%
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                        Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                        Response.Write("</td>")
                        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "AssoContact" & Chr(34) & ",true)' " & _
                            " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                            " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                        Response.Write("</tr>")

                        Response.Write("<tr name='exAssoContact' id='exAssoContact' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                        Response.Write("<td colspan='6' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
                        DisplayContactDetails()
                        Response.Write("</td></tr>")
                        Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                        Response.Write("</table>")
                    End If
                    '================= End - Contact Types =================================================

                '================= Links =======================================================
                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "AssoLink")
                If dtHdr.Rows(0).Item("pRowID") <> "" and dtAssoLink.Rows.Count > 0 Then
                        Response.Write("<table name='exHdrAssoLink' id='exHdrAssoLink' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr class='silver' height='24'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                        Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "AssoLink" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgAssoLink' id='exImgAssoLink' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
                        Response.Write("&nbsp;<a id='Links' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "AssoLink" & Chr(34) & ")'>")
                    Response.Write("Links")
                    Response.Write("</a></td>")
                        Response.Write("<td name='exAssoLink' id='exAssoLink' nowrap style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' width='1%' align='right' valign='middle' class='BorderTopSilver'>")
                    Response.Write("&nbsp;")
                    Response.Write("</td>")
                        Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                        If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
                    Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                    Response.Write("</td>")
                        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "AssoLink" & Chr(34) & ",true)' " & _
                                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")

                        Response.Write("<tr name='exAssoLink' id='exAssoLink' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    Response.Write("<td colspan='6' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")
                    Displaylinks()
                    Response.Write("</td></tr>")
                    Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                    Response.Write("</table>")
                    End If
                    '================= End - Links =================================================
            
                    DisplayAssoMachineInfo()
                    DisplayUDPs()
                    DisplayRemarks()
                    '----------------------------------------------------------------------                        
		    %>
			<!--===== TabList Container Div Close =============================================================-->
            </div>
            <!--===============================================================================================-->
     
			<!--=====================================================================================================-->
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr>
					<td colspan="5" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td width='1%'colspan="1" class="BorderPageBottom silver XXSmall" height="20">&nbsp;<a class="AncHomePage XXSmall" href="#Top">Top</a>&nbsp;</td>
				</tr>	
				<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>
			</table>
			
			<input id="hdApprove" type="hidden" name="hdApprove" />	
			<input type="hidden" name="hdColorValue" id="hdColorValue" value="<%=dtHdr.Rows(0).Item("ColorID") %>" />
			<input type="hidden" name="hdColorRemarks" id="hdColorRemarks" value=""/> 

			<input type="hidden" name="hdAssoID" id="hdAssoID" value="<%=strpRowID%>"/>
			<input type="hidden" name ="HdLinks" id ="HdLinks" value='' />

            
             <!-- Used in Asso Contact Details -->
			<input type="hidden" name ="HdActive" id ="HdActive" value="true" />
			<input type="hidden" name ="HdSaveActive" id ="HdSaveActive" value='' />

             <!-- Used in Asso Address Details -->
			<input type="hidden" name ="HdSaveShipTo" id ="HdSaveShipTo" value='' />

            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
            
            <!-- --------------C1 Window--------------------------------------------------- -->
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
            <!-- -------------------------------------------------------------------------- -->
		</form> 
	</body>
</html>
