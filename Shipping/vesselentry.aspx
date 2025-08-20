<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VesselEntry" CodeFile="VesselEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">
	//========================= Start Other Functions ==========================================
    function checkDateInterval(oText, sHd, iMust)
         { 
            ValidatingDateField(oText, 0, sHd, 0, iMust);
    	    
    	    //For ETA(Origin) And ETD
            calcDateInterval(document.Form1.txtETAOriginDays, document.Form1.txtETD, document.Form1.txtETAOrigin);

    	    //For ETD And ETA(Destination)
	        calcDateInterval(document.Form1.txtETADays, document.Form1.txtETA, document.Form1.txtETD);
             
            //For ETA(Destination) And In-DC
	        calcDateInterval(document.Form1.txtDCDays, document.Form1.txtInDC, document.Form1.txtETA);

            //For In-DC and In-Store 
	        calcDateInterval(document.Form1.txtInStoreDays, document.Form1.txtInStore, document.Form1.txtInDC);

         }

	function calcDateInterval(oDay, oDt1, oDt2)
	    {
            if(oDay == null) return;
            if(oDt1 == null || IsBlank(oDt1.value) || oDt2 == null || IsBlank(oDt2.value))
                oDay.value = '';
            else
                oDay.value = DateDifferenceV5( oDt1.value, oDt2.value, 0);
         }

	function CheckShippedQty()
	    {
	        if(document.Form1.txtShippedQty == null) return;
	        var i, jSumShip=0, jSumCBM=0, jSumWt=0, jSumOPCBM=0;
	        if(document.Form1.txtShippedQty.length == null) 
                    {
                        document.Form1.txtShippedQty.value = getInteger(document.Form1.txtShippedQty.value);
                        document.Form1.txtCBMPerUnit.value = getNumeric(document.Form1.txtCBMPerUnit.value);
                        document.Form1.txtWtPerUnit.value = getNumeric(document.Form1.txtWtPerUnit.value);
                        
                        jSumShip = getInteger(document.Form1.txtShippedQty.value);
                        jSumCBM = ( getInteger(document.Form1.txtShippedQty.value) * getNumeric(document.Form1.txtCBMPerUnit.value) );
                        jSumOPCBM = ( getInteger(document.Form1.txtShippedQty.value) * getNumeric(document.Form1.txtOPCBMPerUnit.value) );
                        jSumWt = ( getInteger(document.Form1.txtShippedQty.value) * getNumeric(document.Form1.txtWtPerUnit.value) );
                        document.Form1.txtShippedQty.style.color = ( (getInteger(document.Form1.txtShippedQty.value) > getInteger(document.Form1.txtOrderQty.value) - getInteger(document.Form1.txtPlannedTD.value)) ? "#ef5518" : "");
                    }
                else
                    {    
                        for(i=0;i<document.Form1.txtShippedQty.length;i++)
                            {   
                                document.Form1.txtShippedQty[i].value = getInteger(document.Form1.txtShippedQty[i].value);
                                document.Form1.txtCBMPerUnit[i].value = getNumeric(document.Form1.txtCBMPerUnit[i].value);
                                document.Form1.txtWtPerUnit[i].value = getNumeric(document.Form1.txtWtPerUnit[i].value);
                                
                                jSumShip += getInteger(document.Form1.txtShippedQty[i].value);
                                jSumCBM += ( getInteger(document.Form1.txtShippedQty[i].value) * getNumeric(document.Form1.txtCBMPerUnit[i].value) );
                                jSumOPCBM += ( getInteger(document.Form1.txtShippedQty[i].value) * getNumeric(document.Form1.txtOPCBMPerUnit[i].value) );
                                document.Form1.txtTtlOPCBMPerUnit[i].value =  ( getInteger(document.Form1.txtShippedQty[i].value) * getNumeric(document.Form1.txtOPCBMPerUnit[i].value) );
                                jSumWt += ( getInteger(document.Form1.txtShippedQty[i].value) * getNumeric(document.Form1.txtWtPerUnit[i].value) );
                                document.Form1.txtShippedQty[i].style.color = ( (getInteger(document.Form1.txtShippedQty[i].value) > getInteger(document.Form1.txtOrderQty[i].value) - getInteger(document.Form1.txtPlannedTD[i].value)) ? "#ef5518" : "");
    	                    }  
                   }
            document.Form1.txtGShippedQty.value = roundfloat(jSumShip,0);
            document.Form1.txtGCBMPerUnit.value = roundfloat(jSumCBM,3);
            document.Form1.txtGOPCBMPerUnit.value = roundfloat(jSumOPCBM,3);
            document.Form1.txtGTtlOPCBMPerUnit.value = roundfloat(jSumOPCBM,3);
            document.Form1.txtGWtPerUnit.value = roundfloat(jSumWt,3);
	    }
	
    function CheckClickDate(objChk, objTxt, sHd)
        {
             if(objChk == null) return;
             
             if(objTxt != null ) 
					{
						if(objChk.checked)
						    objTxt.value = GetSystemDateV5(0);
						else
							objTxt.value="";
					}
			checkDateInterval(objTxt, sHd, 0);
        }
        
//    function CalTotal()
//        {
//             var i;
//             var f = document.Form1;
//             var TotCartons = 0;
//             var TotCBM = 0;
//             var TotGrossWt = 0;
//             var TotLoaded = 0; 
//             var TotPcs = 0; 
//                              
//             if(f.txtSumCartons == null) return;
//             
//             if(f.txtSumCartons.length == null ) 
//			    {
//	               TotCartons = f.txtSumCartons.value ;
//		           TotCBM =  f.txtSumCBM.value ; 
//		           TotGrossWt = f.txtSumGrossWt.value ;
//		           TotLoaded =  f.txtSumLoadCartons.value ;
//		           TotPcs =  f.txtSumPcs.value ;
//		           
//		           if (f.txtSumLoadCartons.value > 0)
//		                f.chkAWBRemove.disabled = true;
//				}
//		     else
//                {    
//                    for(i=0;i<f.txtSumCartons.length;i++)
//                        { 
//                            TotCartons += getInteger(f.txtSumCartons[i].value) ;
//		                    TotCBM +=  getNumeric(f.txtSumCBM[i].value) ; 
//		                    TotGrossWt += getNumeric(f.txtSumGrossWt[i].value) ;
//		                    TotLoaded +=  getInteger(f.txtSumLoadCartons[i].value) ;
//		                    TotPcs +=  getInteger(f.txtSumPcs[i].value) ;
//		                    
//		                    if (f.txtSumLoadCartons[i].value > 0)
//		                          f.chkAWBRemove[i].disabled = true;
//				               
//                        }  
//                }
//                
//           f.txtTotCartons.value = TotCartons ;
//           f.txtTotCBM.value = TotCBM ; 
//           f.txtTotGrossWt.value = TotGrossWt ;
//           f.txtTotLoadCartons.value = TotLoaded ;   
//           f.txtTotPcs.value = TotPcs ;   
//        }    		        
	//========================= End Other Functions=============================================    	
	
	// ===== Save =================================================================================	
	function CallSubmit()					
		{	
            var msg='';
		    // -- Client side Validation ------------------------------------ 
		     if(IsBlank(document.Form1.txtVessel.value) )
			    {
				    alert("Please specify Vessel!"); 
				    document.Form1.txtVessel.focus();			
				    return false;
			    }

			 if(IsBlank(document.Form1.txtLoading.value) )
			    {
				    alert("Please specify Port of Loading!"); 
				    document.Form1.txtLoading.focus();			
				    return false;
			    } 
			 if(IsBlank(document.Form1.txtDischarge.value) )
			    {
				    alert("Please specify Port of Discharge!"); 
				    document.Form1.txtDischarge.focus();			
				    return false;
			    }
			 if(IsBlank(document.Form1.txtETD.value) )
			    {
				    alert("Please specify ETD!"); 
				    document.Form1.txtETD.focus();			
				    return false;
			    } 
//			 if(IsBlank(document.Form1.txtETAOrigin.value) )
//			    {
//				    alert("Please specify ETA (Origin)!"); 
//				    document.Form1.txtETAOrigin.focus();			
//				    return false;
//			    }    
			if(<%=intSailedOut%> < 1 && document.Form1.chkSailed != null && document.Form1.chkStore != null)
			    {
			        if(document.Form1.chkStore.checked && !document.Form1.chkSailed.checked)
			            {
			                alert("Cannot mark Vessel ETA without Sailing it out!"); 
				            document.Form1.chkSailed.focus();			
				            return false;
			            }
			        if(document.Form1.chkSailed.checked && document.Form1.hdAWBCartons != null)
			            {
			                if(getNumeric(document.Form1.hdAWBCartons.value) <= 0 )
			                    {
                                    msg = "No carton has been added to vessel!";
                                    msg += "\n\nDo you still wish to sail-out the Vessel?";
				                    if(!confirm(msg)) return false;
			                    }
			                //if(getNumeric(document.Form1.hdAWBCartons.value) > getNumeric(document.Form1.hdContainerCartons.value) )
			                if(getNumeric(document.Form1.hdCartonsBalanceToLoad.value) > 0 )
			                    {
				                    msg = getNumeric(document.Form1.hdAWBCartons.value) + " cartons has being packed as per Invoice, whereas only " + getNumeric(document.Form1.hdContainerCartons.value) + " cartons has been loaded into container(s)!"; 
				                    msg += "\n\nDo you still sail-out the Vessel?";
                                    if(!confirm(msg)) return false;
			                    }
			            }
			    }
		    // -------------------------------------------------------------- 
		    
		    if(!SaveInitialConsolidation()) return false;
		    if(!RemoveAWBDetails()) return false;
		    if(!RemoveContainerDetails()) return false;
		    return true;
        }			 
			 
    function SaveInitialConsolidation()
        {
			var k, str = '', jFldSep = '!~|';
            if(document.Form1.txtShippedQty == null) return true;

            if(document.Form1.txtShippedQty.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID.value 
                            + jFldSep + document.Form1.hdPOItemHdrRowID.value
                            + jFldSep + document.Form1.txtShippedQty.value
                            + jFldSep + document.Form1.txtCBMPerUnit.value
                            + jFldSep + document.Form1.txtWtPerUnit.value
                            + jFldSep + ((document.Form1.chkRemove.checked) ? 1 : 0);
                    }
                else
                    {
                        for(k=0;k<document.Form1.txtShippedQty.length;k++)
                           {  
                                str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID[k].value 
                                    + jFldSep + document.Form1.hdPOItemHdrRowID[k].value
                                    + jFldSep + document.Form1.txtShippedQty[k].value
                                    + jFldSep + document.Form1.txtCBMPerUnit[k].value
                                    + jFldSep + document.Form1.txtWtPerUnit[k].value
                                    + jFldSep + ((document.Form1.chkRemove[k].checked) ? 1 : 0);
                          }
                    }
            document.Form1.hdDtlValues.value = str;	   
		    return true;
        }			 
			 
    function RemoveAWBDetails()
        {
		    var k, str='', jFldSep = '!~|';
		    if(document.Form1.chkAWBRemove == null) return true;

            if(document.Form1.chkAWBRemove.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.chkAWBRemove.value
                            + jFldSep + ((document.Form1.chkAWBRemove.checked) ? 1 : 0);
                    }
                else
                    {
                        for(k=0;k<document.Form1.chkAWBRemove.length;k++)
                           {  
                                str += ((str=='') ? "" : "|~!") + document.Form1.chkAWBRemove[k].value
                                    + jFldSep + ((document.Form1.chkAWBRemove[k].checked) ? 1 : 0);
                          }
                    }
            document.Form1.hdAWBDtl.value = str;	  
		    return true;
        }			 
			 
    function RemoveContainerDetails()
        {
            var k, str='', jFldSep = '!~|';
		    if(document.Form1.chkContainerRemove == null) return true;

            if(document.Form1.chkContainerRemove.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.chkContainerRemove.value
                            + jFldSep + ((document.Form1.chkContainerRemove.checked) ? 1 : 0);
                    }
                else
                    {
                        for(k=0;k<document.Form1.chkContainerRemove.length;k++)
                            {  
                                str += ((str=='') ? "" : "|~!") + document.Form1.chkContainerRemove[k].value
                                    + jFldSep + ((document.Form1.chkContainerRemove[k].checked) ? 1 : 0);
                            }
                    }
            document.Form1.hdContainerDtl.value = str;	  
		    return true;
		}	
	// ===== End - Save ===========================================================================

    //=== Open Masters / Help ============================================================
    	function CallHelp(jHelpNo, TxtText, txtID)
	        {   
				window.open("../helps/HelpForm.aspx?HelpNo="+jHelpNo+"&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=350, height=360");
	        }    
	
	    function OpenDtlHelp(jHelpType, jRowID) 
	        {
	            if (jHelpType == 'INITIAL') //Open PO Item Help
			        window.open("POItemHelp.aspx?OptionID=<%=strOptionID%>&HdrID=<%=strpRowID%>"); //,"_blank","toolbars=no, scrollbars, status=no, width=350, height=360");
			    else if (jHelpType == 'AWB') // Open AWB Entry Form 	    
			        window.open("VesselAWBEntry.aspx?OptionID=<%=strOptionID%>&HdrID=<%=strpRowID%>&pRowID="+jRowID+"&Mode=<%=intMode%>");      //,"AWB_Details","toolbars=no, scrollbars, status, width=720, height=300");
			    else if (jHelpType == 'CONT') // Open Container Entry Form 	    
			        window.open("VesselContainerEntry.aspx?OptionID=<%=strOptionID%>&HdrID=<%=strpRowID%>&pRowID="+jRowID+"&Mode=<%=intMode%>");        //,"Cont_Details","toolbars=no, scrollbars, status, width=720, height=300");    
	        }
    	function CallForm(jGenID,jRowID, jType) 
			{
				switch (jGenID) {
			        case 'ASSR' :     // Associate Right
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jRowID+"&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'ASSE' :     // Associate Entry
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jRowID+"&AssoType=04&AssoID="+jType+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'TEAM' :     // LR
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
        		    case 'SUBT' :     // LR
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType="+jRowID+"&pRowID="+jType+"&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jType+"&DtlID="+jRowID+"&ItemID=");
            				    break;	           	
            		case 'INVENT' :     // Invoice Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;				
            		case 'AWBENT' :     // AWB Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&HdrID="+jType+"&Mode=1&Param=");       //,"_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'VESSELCONSOLIDATION':       //  Generate Consolidation's Crystal Report
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jGenID+"");
            				break;	
            		case 'SERVICEPROVIDER':		//To open Service provider Master
            		         window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jRowID+"&MainID="+jType+"&pRowID=&GenTypeID=05&OptionID=301085000","ListServiceProvider","toolbars=no, scrollbars, status=no, width=560, height=400");   
            		         break;
            		default :
            		        window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }	
    	//---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
	    function SwitchEntryMode(jEntryMode)
		    {
		        parent.location = "VesselEntry.aspx?OptionId=<%=strOptionID%>&pRowID=<%=strpRowID%>&EntryMode=" + jEntryMode;
    	    }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=67&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=67&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=67&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=67&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
    //=== End Masters / Help =============================================================

	//========================= Start pLoad ====================================================      
				
	function pload()
		{
		    //== Enable/Disable AWB Remove CheckBox=============================================
		    if(document.Form1.chkAWBRemove != null) 
		        {
		            if(document.Form1.chkAWBRemove.length == null)
                        {
                            if (getInteger(document.Form1.hdAWBLoaded.value) > 0)
                                document.Form1.chkAWBRemove.disabled = true;
                        }
                        else
                            {
                                for(k=0;k<document.Form1.chkAWBRemove.length;k++)
                                   {  
                                        if (getInteger(document.Form1.hdAWBLoaded[k].value) > 0)
                                            document.Form1.chkAWBRemove[k].disabled = true;
                                  }
                            }
		        }
            //== End Enable/Disable AWB Remove CheckBox==========================================
            
		    if(<%=intSaveSuccess%> > 0)
			    {
					if(window.opener != null && window.opener.document.Form1 != null)
						{
						    if(window.opener.document.Form1.hdpRowID != null)
							    window.opener.document.Form1.hdpRowID.value ="<%=strpRowID%>";
							if(window.opener.document.Form1.Buttgo != null)
							    window.opener.document.Form1.Buttgo.click();
						}		
			        if(<%=intSaveSuccess%>==7) window.close();			
				}							
		
            <%
	            If intOpenMode <> 1 AND Not Page.IsPostBack Then
        	        Response.Write("   jsSetWindowPosition(800, screen.availHeight - 40, true);" & vbNewLine)
                    Response.Write("   if(document.Form1.txtVessel != null) document.Form1.txtVessel.focus();" & vbNewLine)
	            End If
            %>
		   
		}
	//========================= End pLoad ====================================================      
	
        </script>    
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table width="100%" cellspacing="0" cellpadding="2" border="0" style="HEIGHT: 18px">
             <%  'Apply Header Footer 23June2015(By DK)
                 FrontObject.GetPageHeader("VesselEntry", False, False, 10, 1, "<a id='Top'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~01")) & IIf(intEntryMode = 1, "", " - " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~02"))) & "</a>", IIf(intOpenMode <> 1, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;", ""))%>
				
				<tr>
				    <td align="left" colspan="6" valign="middle" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				    <td nowrap colspan="3" align="right" valign="middle" class="BorderBottom BorderRight">&nbsp;
				        <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Update' name='btnUpdate' TabIndex='20' />
				        <input id='btnDelete' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Delete' name='btnDelete' TabIndex='20' />
                        <%  
                            If(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "VESSELENTRY" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                            Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
				                      
                            If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                                Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='CallForm(" & Chr(34) & "VESSELCONSOLIDATION" & Chr(34) & "," & Chr(34) & strpRowID & "|" & intEntryMode & Chr(34) & ")' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                            End If
                        %>
                        
				    </td>
				</tr>

    		    <!-- ============================= Header ========================== -->
				<!--Vessel & LR Cbo------------------------>
			    <tr>    
					<td nowrap width='2%' colspan='3' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Vessel<sup>*</sup>&nbsp;</td>
					<td nowrap width='68%' colspan='3' class='BorderBottom BorderRight questext2'>
					    <%
					        Response.Write("<input id='txtVessel' name='txtVessel' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("VesselDescr")), "'", "&#39;") & "' " & IIf(intMode > 0 And intVesselHasData = 0 And intSailedOut = 0, "", " readonly ") & "  class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='2'>")
					    %>
					</td>
					<td nowrap width='2%' class='BorderRight BorderBottom questext2'>
                        <%
    			            Response.Write("&nbsp;")
                            If Trim(strpRowID) = "" Then
    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='AncHomePage'>")
                            End If
    			            Response.Write("L R</a>&nbsp;")
                        %>
					</td>
					<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>
					    <asp:DropDownList id="cboLR" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="9"></asp:DropDownList>
					    <%
					        If Not cboLR.Visible Then 
					            If cboLR.Items.Count > 0 Then Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SUBT" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & cboLR.SelectedValue & Chr(34) & ")'>" & cboLR.SelectedItem.Text & "</a>") 
					            Response.Write("&nbsp;")
					        End If
					    %>
					</td>
			    </tr>

				<!---- Service Provider & Ship Mode ------------------>
			    <tr>
				    <td nowrap width='2%' colspan='3' class='BorderLeft BorderRight BorderBottom questext2'>
					     <%  
					         Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "SERVICEPROVIDER" & Chr(34) & ", " & Chr(34) & "335" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='AncHomePage'>")
					         Response.Write("Service Provider</a>&nbsp;")
					    %>
					</td>
					<td nowrap width='68%' colspan='3' class='BorderBottom BorderRight questext2'>
				        <%
				            Response.Write("<input type='text' name='txtServiceProvider' id='txtServiceProvider' value='" & Replace(Trim(dtHdr.Rows(0).Item("ServiceProvider")), "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:90%' >")
				            Response.Write("<input type='hidden' name='hdServiceProviderID' ID='hdServiceProviderID' value='" & Trim(dtHdr.Rows(0).Item("ServiceproviderID")) & "' /> ")
				            If intMode > 0 Then
				                Response.Write("<IMG style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "352" & Chr(34) & ", " & Chr(34) & "txtServiceProvider" & Chr(34) & ", " & Chr(34) & "hdServiceProviderID" & Chr(34) & ")' alt='Click here to select Service Provider' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='15'>")
				            End If
					    %>
				    </td>
					<td nowrap width='2%' class='BorderRight BorderBottom questext2'>
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('175','')">Ship Via</a>&nbsp;
					</td>
					<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>
					    <asp:DropDownList id="cboShipVia" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="3"></asp:DropDownList>
					    <%
					        If Not cboShipVia.Visible Then 
					            If cboShipVia.Items.Count > 0 Then Response.Write(cboShipVia.SelectedItem.Text) 
					            Response.Write("&nbsp;")
					        End If
					    %>
					</td>
			    </tr>
			    
			    <!-- Sailed-out, Port of Loading, Port of Discharge  --------------->
			    <%
			        Response.Write("<tr>")
			        If Trim(strpRowID) <> "" And intEntryMode = 1 And intVesselHasData > 0 Then
					    Response.Write("<td nowrap width='3%' colspan='2' class='BorderLeft BorderBottom questext2'>&nbsp;Sailed-out</td>")
					    Response.Write("<td nowrap width='1%' align='right' class='BorderRight BorderBottom questext2'>")
			            Response.Write("<input type='checkbox' name='chkSailed' id='chkSailed' value='1' " & IIf(intMode > 0 And dtHdr.Rows(0).Item("IsCommissioned") = 0 And CommonFxn.User.ContactType < 1, "", " disabled ") & "  " & IIf(IsDBNull(dtHdr.Rows(0).Item("ActETD")), "", " checked ") & "  onclick='CheckClickDate(document.Form1.chkSailed, document.Form1.txtSailedOut, " & Chr(34) & "hdSailedOut" & Chr(34) & ")' />")
					    Response.Write("</td>")
					    Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2'>")
			            Response.Write(FrontObject.GetC1DateTextHTML("txtSailedOut", "hdSailedOut", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETD")), , _
			              intMode > 0 And dtHdr.Rows(0).Item("IsCommissioned") = 0 And CommonFxn.User.ContactType < 1, , , , _
			              "checkDateInterval(this," & Chr(34) & "hdSailedOut" & Chr(34) & ",0)", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
			            Response.Write("</td>")
					    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>")
				        Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'>Port of Loading</a><sup>*</sup>&nbsp;")
					    Response.Write("</td>")
					    Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2'>")
			        Else
					    Response.Write("<td nowrap width='3%' colspan='3' class='BorderLeft BorderRight BorderBottom questext2'>")
				        Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'>Port of Loading</a><sup>*</sup>&nbsp;")
					    Response.Write("</td>")
					    Response.Write("<td nowrap width='68%' colspan='3' class='BorderRight BorderBottom questext2'>")
			        End If
			        Response.Write("<input id='txtLoading' name='txtLoading' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("PortofLoading")), "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:80%'>")
			        Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("PortLoadingID")) & "' name='hdLoadingID' id='hdLoadingID'> ")
			        If intMode > 0 And intVesselHasData = 0 And intSailedOut = 0 Then
			            Response.Write("<IMG style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtLoading" & Chr(34) & ", " & Chr(34) & "hdLoadingID" & Chr(34) & ")' alt='Click here to select Port of Loading' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='15'>")
			        End If
					Response.Write("</td>")
					 
					Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>")
					    Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'>Port of Discharge</a><sup>*</sup>&nbsp;")
                    Response.Write("</td>")
					Response.Write("<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>")
			        Response.Write("<input id='txtDischarge' name='txtDischarge' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("PortofDischarge")), "'", "&#39;") & "' readonly  class='InputNoBorder questext2' style='width:80%' >")
			        Response.Write("<input type='hidden' name='hdDischargeID' id='hdDischargeID' value='" & Trim(dtHdr.Rows(0).Item("PortDischargeID")) & "' /> ")
			        If intMode > 0 And intVesselHasData = 0 And intSailedOut = 0 Then
			            Response.Write("<IMG style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtDischarge" & Chr(34) & ", " & Chr(34) & "hdDischargeID" & Chr(34) & ")' alt='Click here to select Port of Discharge' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='15'>")
			        End If
                    Response.Write("</td>")
				    Response.Write("</tr>")

			        DisplayVoyage()
			        
				    If dtHdr.Rows(0).Item("pRowID") <> "" Then
                        Response.Write("<tr><td class='FourPX' colspan='9'>&nbsp;</td></tr>")
                        Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='9'>")
			            Response.Write("<a href='javascript:SwitchEntryMode(" & IIf(intEntryMode = 1, "0", "1") & ")' class='questext'>" & IIf(intEntryMode = 1, "Planning", "Final Consolidation") & "</a><span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
			            Response.Write("<a href='javascript:CallMoreDetails()' class='questext'>More Details</a><span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
		                
			             Dim strCommText, strCommStyle as String
                         strCommText = "" : strCommStyle = ""
                         strCommText = POFxn.GetCommentText("67", strPRowID, strCommStyle, CommonFxn.User.ID, False)
		                 Response.Write("<a href='javascript:CallComments()' class='" & strCommStyle & "'>" & strCommText & "</a>")
		                 Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

			            Response.Write("<a href='javascript:CallEnclosures()' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                        Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"),"0") & " Enclosure(s)</a>")

                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & Iif(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length>0, "", "hidden") & "' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
			            Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
			            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
			            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
			            Response.Write("</td></tr>")
                    End if
			        Response.Write("<tr><td colspan='9' class='FourPX'>&nbsp;</td></tr>")
                %>
	    	<!-- ========================== End Header ========================== -->
			</table>  
		 <!--===== TabList Div =====================================================================================-->
            <div style="padding:0 4px 0 4px;">
            <table border="0" cellpadding="0" cellspacing="0" width="100%" >
                <tr>
                 <td class="tablistWrapper" >
                    <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                        <ul id="tabUL1"> 
                            <li><a id = "exHdrIinitialConsolidation_a" onclick="MakeMeSelected(this.id,'exHdrIinitialConsolidation')"; ><strong>PO Item Details</strong></a></li>
                            <li><a id = "exHdrBL_AWB_a" onclick="MakeMeSelected(this.id,'exHdrBL_AWB')"; ><strong><% Response.Write("" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & " Details")%></strong></a></li>
                            <li><a id = "exHdrContainer_a" onclick="MakeMeSelected(this.id,'exHdrContainer')"; ><strong>Container Details</strong></a></li>
                            <li><a id = "exHdrRemarks_a" onclick="MakeMeSelected(this.id,'exHdrRemarks')"; ><strong>Remarks</strong></a></li>                    
                        </ul>
                    </div>
                </td>
                 <td class="scrollBtnContainer" align="left" style="display:none;" valign="bottom"> 
                    <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
                    <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
                </td>                    
                </tr>
            </table>
            </div>
            <!--===== TabList Container Div Start =====================================================================-->
            <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
			<!-- ========================== Details ============================= -->
		    <%
		        FillInitialGrid()
		        FillAWBGrid()
    		    FillContainerGrid()
    		    DisplayRemarks()
            %>
			<!-- ========================== End Details ========================= -->
            
            <!--===== TabList Container Div Close =============================================================-->
            </div>
            <!--===============================================================================================-->
     
	    	<!-- ========================== Remarks & Audit Trails ============== -->
	        <br /><br />
             <% 'Apply Header Footer 23June2015(By DK)
                 FrontObject.GetPageFooter("VesselEntry", False, True, 1, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
                 %>
	    	<!-- ========================== End - Remarks & Audit Trails ======== -->
			
		<!--Hidden---------------------------------------------->
		<input type="hidden" name="hdRowID" id="hdRowID" value="<%=strpRowID%>" />
		<input type="hidden" name="hdDtlValues" id="hdDtlValues" />		    
		<input type="hidden" name="hdAWBDtl" id="hdAWBDtl" />	
		<input type="hidden" name="hdContainerDtl" id="hdContainerDtl" />	
		
		<input type="hidden" name='hdAddPOItemID' id='hdAddPOItemID'/>
		<!------------------------------------------------------>
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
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


                