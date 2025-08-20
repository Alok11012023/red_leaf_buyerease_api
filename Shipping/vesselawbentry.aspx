<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VesselAWBEntry" CodeFile="VesselAWBEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrvesselawbentry" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script type="text/javascript" language="javascript">
			
        function CalTotal()
            {
                 var i;
                 var f = document.Form1;
                 var TotInvoice=0, TotPieces = 0, TotCartons = 0, TotLoadedCarton = 0, TotCBM = 0, TotGrossWt = 0;
                                  
                 if(document.Form1.chkInvoice == null) return;
                 
                 if(document.Form1.chkInvoice.length == null ) 
				    {
				        if(document.Form1.chkInvoice.checked)
					        {
					            TotInvoice = 1;
					           TotPieces =  document.Form1.txtNoOfPcs.value ;
					           TotCartons = document.Form1.txtNoOfCarton.value ;
					           TotLoadedCarton = document.Form1.txtLoadedCarton.value ;
					           TotCBM =  document.Form1.txtCBM.value ; 
					           TotGrossWt = document.Form1.txtGrossWt.value ;
					        }   
					}
			     else
                    {    
                        for(i=0;i<document.Form1.chkInvoice.length;i++)
                            { 
                                if(document.Form1.chkInvoice[i].checked)
                                    {
					                    TotInvoice += 1;
					                    TotPieces +=  getInteger(document.Form1.txtNoOfPcs[i].value) ;
                                        TotCartons += getInteger(document.Form1.txtNoOfCarton[i].value) ;
					                    TotLoadedCarton += document.Form1.txtLoadedCarton[i].value ;
					                    TotCBM +=  getNumeric(document.Form1.txtCBM[i].value) ; 
					                    TotGrossWt += getNumeric(document.Form1.txtGrossWt[i].value) ;
					                }
                            }  
                    }
                    
	           document.Form1.txtSumInvoice.value = TotInvoice + ' Invoice'; 
	           document.Form1.txtSumNoOfPcs.value = TotPieces;   
	           document.Form1.txtSumNoOfCarton.value = TotCartons;   
	           document.Form1.txtSumLoadedCarton.value = TotLoadedCarton;   
	           document.Form1.txtSumCBM.value = TotCBM; 
	           document.Form1.txtSumGrossWt.value = TotGrossWt;
            }		    
			
		function CheckClickEPCopyDt(jIdx)
            {
                 if(document.Form1.chkEPCopy == null) return;
                 if(document.Form1.chkEPCopy.length == null ) 
				        document.Form1.txtEPCopy.value = ( (document.Form1.chkEPCopy.checked) ? GetSystemDateV5(0) : "");
			        else document.Form1.txtEPCopy[jIdx].value = ( (document.Form1.chkEPCopy[jIdx].checked) ? GetSystemDateV5(0) : "");
            }	
        function CheckClickGSPCelarixCopDt(jIdx)
            {
                 if(document.Form1.chkGSPCelarix == null) return;
                 if(document.Form1.chkGSPCelarix.length == null ) 
				        document.Form1.txtGSPCelarixDt.value = ( (document.Form1.chkGSPCelarix.checked) ? GetSystemDateV5(0) : "");
			        else document.Form1.txtGSPCelarixDt[jIdx].value = ( (document.Form1.chkGSPCelarix[jIdx].checked) ? GetSystemDateV5(0) : "");
            }	
        
	// ===== Save =================================================================================	
	    function CallSubmit()					
		    {	
		        if(IsBlank(document.Form1.txtCustomer.value) )
			        {
				        alert("Please specify Customer!"); 
				        document.Form1.txtCustomer.focus();			
				        return false;
			        }
			     if(IsBlank(document.Form1.txtVendor.value) )
			        {
				        alert("Please specify Vendor!"); 
				        document.Form1.txtVendor.focus();			
				        return false;
			        }   
		         if(IsBlank(document.Form1.txtAWBNo.value) )
			        {
				        alert('Please specify <%=Iif(Val(dtHdr.Rows(0).Item("ShipMode")) = 0,"AWB","BL")%> No.!'); 
				        document.Form1.txtAWBNo.focus();			
				        return false;
			        }
			     if(IsBlank(document.Form1.txtAWBDt.value) )
			        {
				        alert('Please specify <%=Iif(Val(dtHdr.Rows(0).Item("ShipMode")) = 0,"AWB","BL")%> Date!'); 
				        document.Form1.txtAWBDt.focus();			
				        return false;
			        } 
			     if (document.Form1.txtHouseAWB != null && <%=Val(dtHdr.Rows(0).Item("ShipMode"))%> == 0)   
			        {
			            if(IsBlank(document.Form1.txtHouseAWB.value) )  //Val(dtHdr.Rows(0).Item("ShipMode")) = 0   
			                {
				                alert('Please specify <%=Iif(Val(dtHdr.Rows(0).Item("ShipMode")) = 0,"HAWB","Master BL")%> No.!'); 
				                document.Form1.txtHouseAWB.focus();			
				                return false;
			                }    
			        }
			     
			    
			    if(!SaveInvoiceDetails()) return false;
			    
                return true;
            }
        function SaveInvoiceDetails()
            {
			     var k, str = '', jFldSep = '!~|';
			     
		         if(document.Form1.chkInvoice != null) 
		            {
        		        if(document.Form1.chkInvoice.length == null)
	                        {
                                str += ((str=='') ? "" : "|~!")
                               
                                if(document.Form1.hdInvoiceRowID != null) 
				                    str += document.Form1.hdInvoiceRowID.value;
				                str += jFldSep;    
				                if(document.Form1.txtSBNo != null) 
				                    str += document.Form1.txtSBNo.value;  
				                str += jFldSep;    
				                if(document.Form1.txtSBDate != null) 
				                    str += document.Form1.txtSBDate.value; 
				                str += jFldSep;    
				                if(document.Form1.txtSBRemarks != null) 
				                    str += document.Form1.txtSBRemarks.value; 
				                str += jFldSep;    
				                if(document.Form1.txtEPCopy != null) 
				                    str += document.Form1.txtEPCopy.value;             
					            str += jFldSep;
					         
					            if(document.Form1.chkInvoice != null) 
				                    str += ((document.Form1.chkInvoice.checked) ? 1 : 0);
				                str += jFldSep; 
				                
				                if(document.Form1.txtGSPCelarixDt != null) 
				                    str += document.Form1.txtGSPCelarixDt.value;             

						        str += jFldSep;
	                            if(document.Form1.txtFCRNo != null) 
						            str += document.Form1.txtFCRNo.value;
						        str += jFldSep;
	                            if(document.Form1.txtFCRDate != null) 
						            str += document.Form1.txtFCRDate.value; 

	                        }
	                    else
	                        {
	                            for(k=0;k<document.Form1.chkInvoice.length;k++)
	                               {  
                                        str += ((str=='') ? "" : "|~!")
        		                        
	                                    if(document.Form1.hdInvoiceRowID != null && document.Form1.hdInvoiceRowID[k] != null) 
						                    str += document.Form1.hdInvoiceRowID[k].value;
						                str += jFldSep;
	                                    if(document.Form1.txtSBNo != null && document.Form1.txtSBNo[k] != null) 
						                    str += document.Form1.txtSBNo[k].value;
						                str += jFldSep;
	                                    if(document.Form1.txtSBDate != null && document.Form1.txtSBDate[k] != null) 
						                    str += document.Form1.txtSBDate[k].value; 
						                str += jFldSep;
	                                    if(document.Form1.txtSBRemarks != null && document.Form1.txtSBRemarks[k] != null) 
						                    str += document.Form1.txtSBRemarks[k].value;  
						                str += jFldSep;
	                                    if(document.Form1.txtEPCopy != null && document.Form1.txtEPCopy[k] != null) 
						                    str += document.Form1.txtEPCopy[k].value;             
							            str += jFldSep;
							            
	                                    if(document.Form1.chkInvoice != null && document.Form1.chkInvoice[k] != null) 
						                    str += ((document.Form1.chkInvoice[k].checked) ? 1 : 0);
						                 str += jFldSep;
						                 
						                if(document.Form1.txtGSPCelarixDt != null && document.Form1.txtGSPCelarixDt[k] != null) 
						                    str += document.Form1.txtGSPCelarixDt[k].value;             

						                str += jFldSep;
	                                    if(document.Form1.txtFCRNo != null && document.Form1.txtFCRNo[k] != null) 
						                    str += document.Form1.txtFCRNo[k].value;
						                str += jFldSep;
	                                    if(document.Form1.txtFCRDate != null && document.Form1.txtFCRDate[k] != null) 
						                    str += document.Form1.txtFCRDate[k].value; 
							               
                                  }
	                        }
		              document.Form1.hdInvoiceDtl.value = str;
		            }   	   
			     return true;
		    }	
	// ===== End - Save ===========================================================================

	//========================= Open Helps========================================================  
	    function CallHelp(jHelpID,TxtText, txtID, serchOn)
	        {   
				window.open("../helps/HelpForm.aspx?HelpNo="+jHelpID+"&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon="+serchOn+"","_blank","toolbars=no, scrollbars, status=no, width=350, height=360");
	        }    
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
            		case 'ASSONAV' :     // Asso Nav
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID="+((jType=='91') ? "90" : "10")+"&OptionID="+((jType=='91') ? "301087000" : "301052000")+"AssociateTypeID="+jType+"&AssoType=04&AssoID=&Mode=1&Param=1|","list","toolbar=no, status=yes, scrollbars");
            				break;			
            		case 'ASSOENT' :     // Asso Entry
            		        if(!IsBlank(jRowID))
            		           window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID="+((jType=='91') ? "90" : "10")+"&OptionId="+((jType=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jType+"&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","list","toolbar=no, status=yes, scrollbars");
            				break;	
            		case 'INVENT' :     // Invoice Entry
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=1|","list","toolbar=no, status=yes, scrollbars");
            				break;				
            		default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","list","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }	
		
	
	//========================= End Open Helps =================================================== 	
	
		function back()
			{
				window.close();
			}	
		
		function pload()
			{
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

				if(document.Form1.txtAWBNo != null) document.Form1.txtAWBNo.focus();
			}

        </script>
    </div>
		<form id="Form1" method="post" runat="server" >
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
             <%  'Apply Header Footer 23June2015(By DK)
                 FrontObject.GetPageHeader("VesselAWBEntry", False, False, 4, 2, "<a id='Top'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & " Details</a>", "<input type='button' id='btnBack' name='btnBack' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:back() />&nbsp;")%>
        
				
				<tr>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom ">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap colspan='2' align="right" valign="top" class="BorderRight BorderBottom">&nbsp;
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
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;L R&nbsp;</td>
					<td nowrap class="BorderBottom BorderRight questext2 Bold" style="width:28%">
					    <%
					        Response.Write(Replace(Trim(dtHdr.Rows(0).Item("LR")), "'", "&#39;")) 
					    %>
					</td>
			    </tr>
			    
			    <!--Port of Loading, ETD / Sailed-out, & AWB No. --------------->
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
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;<%=IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB No.", "BL No.")%><sup>*</sup>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
					        Response.Write("<input id='txtAWBNo' name='txtAWBNo' type='text' maxlength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("AWBNo")), "'", "&#39;") & "' " & Iif(intMode > 0 And intSailedOut = 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%' TabIndex='1'>")
					   %>
					</td>   
				</tr>
				
				<!--Port of Discharge, ETA / In-store, & AWB Date --------------->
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
					<td nowrap class="BorderRight BorderBottom questext2" style="width:2%">&nbsp;<%=IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB Date", "BL Date")%><sup>*</sup>&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2">                          
					   <% 
					       Response.Write(FrontObject.GetC1DateTextHTML("txtAWBDt", "hdAWBDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate")), , intMode > 0 And intSailedOut = 0, True, , ,,BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver , , , ))
					   %>
					</td>   
				</tr>

		   
			   <!--Customer, Vendor, & HAWB No ------------------------>
			    <tr>    
					<td nowrap class="BorderLeft BorderRight questext2" style="width:2%">&nbsp;
					    <%
					        If Trim(strpRowID) = "" And Trim(strInvoiceHdrID) = "" And CommonFxn.User.ContactType < 1 Then
					            Response.Write("<a class='AncHomePage' href=javascript:CallForm('ASSONAV','','01')'>")
					        End If
                            Response.Write(IIf(Val(dtHdr.Rows(0).Item("CustomerTypeID")) > 90, "Company", "Customer") & "&nbsp;<sup>*</sup></a>&nbsp;")
					    %>
					</td>
					<td nowrap class="BorderRight questext2" style="width:38%">
					    <%
					        Response.Write("<input type='text' id='txtCustomer' name='txtCustomer' value='" & Replace(Trim(dtHdr.Rows(0).Item("CustomerName")), "'", "&#39;") & "' readonly  class='InputNoBorder AncHomePage' style='width:80%; CURSOR: pointer' onClick='javascript:CallForm(" & Chr(34) & "ASSOENT" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerTypeID")) & Chr(34) & ")'>")
					        Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' /> ")
						    If intMode > 0 And Trim(strpRowID) = "" And Trim(strInvoiceHdrID) = "" Then
					            Response.Write("<img style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "792" & Chr(34) & "," & Chr(34) & "txtCustomer" & Chr(34) & "," & Chr(34) & "hdCustomerID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' alt='Click here to select Customer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
						    End If
						%>
					</td>

					<td nowrap class="BorderRight questext2" style="width:2%">&nbsp;
					    <%
					        If Trim(strpRowID) = "" And Trim(strInvoiceHdrID) = "" And CommonFxn.User.ContactType < 1 Then
					            Response.Write("<a class='AncHomePage' href=javascript:CallForm('ASSONAV','','02')'>")
					        End If
                            Response.Write(IIf(Val(dtHdr.Rows(0).Item("VendorTypeID")) > 90, "Company", "Vendor") & "&nbsp;<sup>*</sup></a>&nbsp;")
					    %>
					</td>
					<td nowrap class="BorderRight questext2" style="width:28%">
					    <%
					        Response.Write("<input type='text' id='txtVendor' name='txtVendor' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorName")), "'", "&#39;") & "' readonly  class='InputNoBorder AncHomePage' style='width:80%; CURSOR: pointer' onClick='javascript:CallForm(" & Chr(34) & "ASSOENT" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorTypeID")) & Chr(34) & ")' />")
					        Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' /> ")
						    If intMode > 0 And Trim(strpRowID) = "" And Trim(strInvoiceHdrID) = "" Then
					            Response.Write("<img style='CURSOR: pointer' onclick='CallHelp(" & Chr(34) & "790" & Chr(34) & "," & Chr(34) & "txtVendor" & Chr(34) & "," & Chr(34) & "hdVendorID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' alt='Click here to select Customer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
						    End If
						%>
					</td>
					<td nowrap class="BorderRight questext2" style="width:2%">&nbsp;<%=IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "HAWB No.<sup>*</sup>", "Master BL")%>&nbsp;</td>
					<td noWrap class="BorderRight questext2">                          
					   <% 
					        ' If True Or Val(dtHdr.Rows(0).Item("ShipMode")) = 0 Then
					            Response.Write("<input id='txtHouseAWB' name='txtHouseAWB' type='text' maxlength='50' value='" & Replace(Trim(dtHdr.Rows(0).Item("HAWBNo")), "'", "&#39;") & "' " & Iif(intMode > 0 And intSailedOut = 0, "", " readonly ") & " class='InputNoBorder Question Bold' style='width:100%' TabIndex='3' />")
					        ' Else
					            Response.Write("&nbsp;")
					        ' End If					        
					   %>
					</td>   
			   </tr>
  			</table>
	    	<!-- ============================== End Header ============================== -->
	    	
			<%
			    FillInvoiceGrid()
			%>
			
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
	            <tr><td colspan="6" class="FourPX">&nbsp;</td></tr>
			   
                  <% 'Apply Header Footer 23June2015(By DK)
                      FrontObject.GetPageFooter("VesselAWBEntry", False, False, 4, 2, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
                 %>
	        </table>
          
           

			<!---Hidden Fields-------------------------------->
			<input type="hidden" name="hdRowID" id="hdRowID" value="<%=strpRowID%>" />
			<input type="hidden" name="hdInvoiceDtl" id="hdInvoiceDtl" />		    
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
