<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VesselContainerEntry" CodeFile="VesselContainerEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrvesselcontainerentry" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" topmargin="0" leftmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
		<script type="text/javascript" language="javascript">
			
		
	//========================= Calculations====================================================== 	
	    function CalValues()
	        {
                var i, TotNoofCarton = 0, TotCBM = 0, TotWeight = 0;
                                               
                if(document.Form1.txtNoofCarton == null) return;

                if(document.Form1.txtNoofCarton.length == null ) 
    			        {
				            document.Form1.txtNoofCarton.value = getInteger(document.Form1.txtNoofCarton.value);
				            if(getInteger(document.Form1.txtNoofCarton.value) > getInteger(document.Form1.txtPackCarton.value) - getInteger(document.Form1.txtLoadedCarton.value)) 
				                    document.Form1.txtNoofCarton.value = getInteger(document.Form1.txtPackCarton.value) - getInteger(document.Form1.txtLoadedCarton.value);

			                document.Form1.txtCalCBM.value = getInteger(document.Form1.txtNoofCarton.value) * getNumeric(document.Form1.txtCBMPerCarton.value);
				            document.Form1.txtCalWeight.value = getNumeric(document.Form1.txtNoofCarton.value) * getNumeric(document.Form1.txtGrossWtPerCarton.value); 
                           
				            TotNoofCarton = document.Form1.txtNoofCarton.value;
				            TotCBM = document.Form1.txtCalCBM.value;
				            TotWeight = document.Form1.txtCalWeight.value;
                        }
			        else
                        {    
                            for(i=0;i<document.Form1.txtNoofCarton.length;i++)
                                { 
				                    document.Form1.txtNoofCarton[i].value = getInteger(document.Form1.txtNoofCarton[i].value);
				                    if(getInteger(document.Form1.txtNoofCarton[i].value) > getInteger(document.Form1.txtPackCarton[i].value) - getInteger(document.Form1.txtLoadedCarton[i].value)) 
				                            document.Form1.txtNoofCarton[i].value = getInteger(document.Form1.txtPackCarton[i].value) - getInteger(document.Form1.txtLoadedCarton[i].value);

			                        document.Form1.txtCalCBM[i].value = getInteger(document.Form1.txtNoofCarton[i].value) * getNumeric(document.Form1.txtCBMPerCarton[i].value);
				                    document.Form1.txtCalWeight[i].value = getNumeric(document.Form1.txtNoofCarton[i].value) * getNumeric(document.Form1.txtGrossWtPerCarton[i].value); 
                                   
				                    TotNoofCarton += getInteger(document.Form1.txtNoofCarton[i].value);
				                    TotCBM += getNumeric(document.Form1.txtCalCBM[i].value);
				                    TotWeight += getNumeric(document.Form1.txtCalWeight[i].value);
					            }  
                        }
               
                document.Form1.txtTotalNoofCarton.value = TotNoofCarton;
                document.Form1.txtTotalCalCBM.value = TotCBM; 
	            document.Form1.txtTotalCalWeight.value = TotWeight;
	           
	            document.Form1.txtTotalCalCBM.style.color = ( (getNumeric(document.Form1.txtTotalCalCBM.value) > getNumeric(document.Form1.txtCBM.value)) ? "#ef5518" : "");
                document.Form1.txtTotalCalWeight.style.color = ( (getNumeric(document.Form1.txtTotalCalWeight.value) > getNumeric(document.Form1.txtWeight.value)) ? "#ef5518" : "");
	       }
	   
    function CheckAwbChildren(AWBID,obj)
		{
		    if (document.Form1.chkInvoice == null ) return;
		    var i;
		    if (document.Form1.chkInvoice.length == null )
			    {
				    strArr = document.Form1.chkInvoice.value;
				    strArr = strArr.split("|");
				    if( strArr[0] == AWBID)
					    {
						    document.Form1.chkInvoice.checked=obj; 
						    CheckInvChildren(strArr[1],document.Form1.chkInvoice.checked,0);
					    }
			    }
		    else
		        {	
			        for(i=0;i<document.Form1.chkInvoice.length;i++)
				        {
				            strArr = document.Form1.chkInvoice[i].value;
				            strArr = strArr.split("|");
				            if( strArr[0] == AWBID)
					            {
						            document.Form1.chkInvoice[i].checked=obj; 
						            CheckInvChildren(strArr[1],document.Form1.chkInvoice[i].checked,0);
					            }
				        }
			    }
			CalValues();    
		}
		
	function CheckInvChildren(InvID,obj,jCalcTotal)
		    {
		    var i;
		    if (document.Form1.chkCarton.length == undefined )
			        {
			        strArr = document.Form1.chkCarton.value;
			        strArr = strArr.split("|");
			        if( strArr[1] == InvID)
				        document.Form1.chkCarton.checked=obj; 
				        LoadCartonBalance(0,0);
			        }
		        else
		            {
		                for(i=0;i<document.Form1.chkCarton.length;i++)
			                {
			                    strArr = document.Form1.chkCarton[i].value;
			                    strArr = strArr.split("|");
			                    if(strArr[1] == InvID) 
			                        {
			                            document.Form1.chkCarton[i].checked=obj; 
				                        LoadCartonBalance(i,0);
				                    }
			                 }
			    }
			   if(jCalcTotal>0) CalValues(); 
		    }
		    
	function LoadCartonBalance(jRowNo, jCalcTotal)
		{
                if(document.Form1.txtNoofCarton == null) return;

                if(document.Form1.txtNoofCarton.length == null ) 
    			        {
				            if(document.Form1.chkCarton.checked == true)
				                    document.Form1.txtNoofCarton.value = getInteger(document.Form1.txtPackCarton.value) - getInteger(document.Form1.txtLoadedCarton.value);
				                else document.Form1.txtNoofCarton.value = 0;
                        }
			        else
                        {    
				            if(document.Form1.chkCarton[jRowNo].checked == true)
		                            document.Form1.txtNoofCarton[jRowNo].value = getInteger(document.Form1.txtPackCarton[jRowNo].value) - getInteger(document.Form1.txtLoadedCarton[jRowNo].value);
		                        else document.Form1.txtNoofCarton[jRowNo].value = 0;
                        }
               
			if(jCalcTotal>0) CalValues();
		}    
	//===============End Calculations=============================================================	    
	
	// ===== Save =================================================================================	
	function CallSubmit()					
		{
           var ShipMode=document.Form1.txtShipMode.value;
         if(ShipMode.toString().toUpperCase() !="AIR")
         {	
		    if(IsBlank(document.Form1.txtContanier.value) )
			    {
				    alert("Please specify Contanier!"); 
				    document.Form1.txtContanier.focus();			
				    return false;
			    }
			 if(IsBlank(document.Form1.txtContType.value) )
			    {
				    alert("Please specify Type of Container!"); 
				    document.Form1.txtContType.focus();			
				    return false;
			    } 
            } 
             
			 if(!SaveCartonDetails()) return false;
		     return true;
        }
    function SaveCartonDetails()
        {
			 var k, str = '', jFldSep = '!~|';
		     if(document.Form1.txtNoofCarton != null) 
		        {
		    
		             if(document.Form1.txtNoofCarton.length == null)
		                    {
                                str += ((str=='') ? "" : "|~!")
                               
                                if(document.Form1.hdpRowID != null) 
					                str += document.Form1.hdpRowID.value;
					            str += jFldSep;    
                                if(document.Form1.hdPackRowID != null) 
					                str += document.Form1.hdPackRowID.value;
					            str += jFldSep;    
					            if(document.Form1.txtNoofCarton != null) 
					                str += document.Form1.txtNoofCarton.value; 
					        }
		                else
		                    {
		                        for(k=0;k<document.Form1.txtNoofCarton.length;k++)
		                           {  
                                        str += ((str=='') ? "" : "|~!")
        		                        
		                                if(document.Form1.hdpRowID != null && document.Form1.hdpRowID[k] != null) 
							                str += document.Form1.hdpRowID[k].value;
							            str += jFldSep;
		                                if(document.Form1.hdPackRowID != null && document.Form1.hdPackRowID[k] != null) 
							                str += document.Form1.hdPackRowID[k].value;
							            str += jFldSep;
		                                if(document.Form1.txtNoofCarton != null && document.Form1.txtNoofCarton[k] != null) 
							                str += document.Form1.txtNoofCarton[k].value;  
        							    
							        }
		                    }
		             document.Form1.hdCartonDtl.value = str;	   
		        }     
			 return true;
		}	
	// ===== End - Save ===========================================================================
	
	//========================= Open Helps========================================================  
	    function CallHelp(jHelpID)
            {   
		        window.open("../helps/HelpForm.aspx?HelpNo="+jHelpID+"&IdField=hdContID&TextField=hdContIDDtl&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=350, height=360");
            }    
            
	    function AddContValue()
	        {
	           if(IsBlank(document.Form1.hdContIDDtl.value)) return;
				var ContName=document.Form1.hdContIDDtl.value;
				var ContIDDtl=document.Form1.hdContID.value;
				document.Form1.hdContIDDtl.value = '';
																	
				arrContDtl = ContIDDtl.split('|');
								
				document.Form1.hdContID.value = arrContDtl[0];
				document.Form1.txtContType.value = arrContDtl[1];
				if(document.Form1.txtCBM != null)
				    document.Form1.txtCBM.value = arrContDtl[2];
				if(document.Form1.txtWeight != null)
				    document.Form1.txtWeight.value = arrContDtl[3];
	        }

    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
            		case 'INVENT' :     // Invoice Entry
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=1|");       //,"list","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'AWBENT' :     // AWB Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&HdrID="+jType+"&Mode=1&Param=");       //,"_blank","toolbar=no, status=yes, scrollbars");
            				break;					
            		default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","list","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }	
		
	//========================= End Open Helps =================================================== 	

	//==== pLoad =================================================================================
		function back()
			{
				window.close();
			}	
		function pload()
			{
			    var index;
			    CalValues();
			    //-------------------------------------------------------------
			    if (document.Form1.hdCartonID != null)
			        {
			            if (document.Form1.hdCartonID.length == null )
			                {
			                    if(document.Form1.hdCartonID.value == "")
			                        {
			                            document.Form1.chkCarton.disabled = true;
        						        document.Form1.txtInvPackDim.value = "";	
        						    }   
			                }
			            else
			                {
			                    for(index=0;index<document.Form1.hdCartonID.length;index++)
                                 { 
                                    if(document.Form1.hdCartonID[index].value == "")
                                        {
                                            document.Form1.chkCarton[index].disabled = true;
                                            document.Form1.txtInvPackDim[index].value = "";
                                        }    
                                 }
			                }    
			        }
			    //-------------------------------------------------------------
			    
			    if(<%=intSaveSuccess%>==1) 
					{
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.btnUpdate !=null)
								window.opener.document.Form1.btnUpdate.click();
						//window.close();
					}	
                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(800, screen.availHeight - 40, true);" & vbNewLine)
	                End If
                %>

				if(document.Form1.txtContanier != null) document.Form1.txtContanier.focus();
			}
    //====End pLoad===============================================================================         
		</script>
    </div>
		<form id="Form1" method="post" runat="server" >
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td noWrap align='left' colspan='4'>&nbsp;Container Details</td>
										
					<td noWrap colspan='2' align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" TabIndex='20' />&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom ">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap align="right" colspan='2' valign="top" class="BorderRight BorderBottom">&nbsp;
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px" type="submit" value="Update" name="btnUpdate" runat="server" TabIndex='19' />&nbsp;
					</td>
				</tr>

    		    <!-- ============================== Header ================================== -->
				<!--Vessel, Ship Mode & LR ------------------>
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" style="width:2%">&nbsp;Vessel&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight questext2" style="width:38%" >
					    <%
					        Response.Write("<input id='txtVessel' name='txtVessel' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("VesselDescr")), "'", "&#39;") & "' readonly class='InputNoBorder questext2 Bold' style='width:100%'>")
					    %>
					</td>

					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;Ship Via&nbsp;</td>
					<td nowrap class="BorderBottom BorderRight questext2 Bold" style="width:28%">
					    <%
					        Response.Write(Replace(Trim(dtHdr.Rows(0).Item("ShipModeDescr")), "'", "&#39;"))
					        Response.Write("<input id='txtShipMode' name='txtShipMode' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("ShipModeDescr")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%;display:none'>")
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;L R&nbsp;</td>
					<td nowrap class="BorderBottom BorderRight questext2 Bold" style="width:28%">
					    <%
					        Response.Write(Replace(Trim(dtHdr.Rows(0).Item("LR")), "'", "&#39;")) 
					    %>
					</td>
			    </tr>
			    
			    <!--Port of Loading, ETD / Sailed-out, & Container No. --------------->
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" style="width:2%">&nbsp;Port of Loading&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight questext2" style="width:38%">
					    <%
					        Response.Write(Replace(Trim(dtHdr.Rows(0).Item("PortofLoading")), "'", "&#39;")) 
					    %>
					&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;<%=IIf(IsDBNull(dtHdr.Rows(0).Item("ActETD")),"ETD","Sailed-out")%>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
                            If IsDBNull(dtHdr.Rows(0).Item("ActETD")) Then
    					        Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat, True))
                            Else
					            Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETD"), intDtFormat, True))
                            End If					        
					   %>
					&nbsp;</td>   
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;Container No.<sup>*</sup>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
					       Response.Write("<input id='txtContanier' name='txtContanier' type='text' maxlength='150' value='" & Replace(Trim(dtHdr.Rows(0).Item("ContainerNo")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%' TabIndex='1'>")
					   %>
					</td>   
				</tr>
				
				<!--Port of Discharge, ETA / In-store, & Container Type -------------->
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" style="width:2%">&nbsp;Port of Discharge&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight questext2" style="width:38%">
					    <%
					        Response.Write(Replace(Trim(dtHdr.Rows(0).Item("PortofDischarge")), "'", "&#39;")) 
					    %>
					&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;<%=IIf(IsDBNull(dtHdr.Rows(0).Item("ActETA")),"ETA","In-store")%>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
                            If IsDBNull(dtHdr.Rows(0).Item("ActETA")) Then
    					        Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETA"), intDtFormat, True))
                            Else
					            Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETA"), intDtFormat, True))
                            End If					        
					   %>
					&nbsp;</td>   
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;<a class='AncHomePage' href="javascript:CallForm('325','','')">Container Type</a><sup>*</sup>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
                            Response.Write("<input id='txtContType' name='txtContType' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("ContTypeDecsr")), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:80%' >")
                            Response.Write("<input id='hdContIDDtl' type='text' name='hdContIDDtl' style='WIDTH: 0px; HEIGHT: 0px' onfocus='AddContValue()' />")
                            Response.Write("<input id='hdContID' type='hidden' name='hdContID' value='" & Replace(Trim(dtHdr.Rows(0).Item("ContainerTypeID")), "'", "&#39;") & "' />")
                            If intMode > 0 Then
					           Response.Write("<IMG style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "35" & Chr(34) & ")' alt='Click here to select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
                            End If
					   %>
					</td>   
				</tr>
            </table>
	    	<!-- ============================== End Header ============================== -->
				
			<%
			    FillCartonGrid()
			%>

			<table cellspacing="0" cellpadding="0" width="100%" border="0">
	            <tr><td colspan="6" class="FourPX">&nbsp;</td></tr>
			    <tr>
				    <td colspan='4' class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
				    <td colspan='2' class="BorderPageBottom silver XXSmall Italic" align='right'>
					    <%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
				    </td>
			    </tr>
	        </table>
			<!---Hidden Fields-------------------------------->
			<input type="hidden" name="hdRowID" id="hdRowID" value="<%=strpRowID%>" />
			<input type="hidden" name="hdCartonDtl" id="hdCartonDtl" />		
			<!------------------------------------------------>
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
		</form>
	</body>
</HTML>
