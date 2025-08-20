<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PMEntry" CodeFile="PMEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPMEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
 
        function Close()
            {
	            window.close();
            }
        
        //---Calling Masters ----------------------------------------------------        
	    function CallForm(jGenID, jRowID, jType, jIndex)
		    {
		       	//alert(jRowID);
        		switch (jGenID) {
			        case 'ASSR' :     // Associate Nav
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jType+"&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        			case 'TEAM' :   //Team Nav
        			        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        			        break;
        			case 'CUST' :   // Associate Entry
        			        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jType+"&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        			        break;
        			        
        		    default:        // Team Entry
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=99&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
	               
		               }
			    return;
	        }
	     //-----------------------------------------------------------------------           
	     
	     //---Open Help ----------------------------------------------------------        
         function OpenHelp(jHelpID, objTextID, objText)
            {
                window.open("../helps/HelpForm.aspx?HelpNo="+ jHelpID +"&IdField="+objTextID+"&TextField="+objText+"&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
            }
    	       
    	//-----------------------------------------------------------------------
    	
    	//--Vendor HTC fxn-------------------------------------------------------
    	function LoadVendorDetail()
    	    {
    	        <%
    	            Dim n as integer
    	            Dim strVendorRowID, strVendorRowDescr as string
                    
    	            '' -- Put Column Headings ------------------------
                    strVendorRowDescr = "S No." _
                        & "|<A class=""AncHomePage XXSmall"" href=javascript:CallForm(" & Chr(34) & "ASSR" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "02" & Chr(34) & ")>Vendor†</a>" _
                        & "|Active|Remove"
    	            Response.Write("tblVendor.heading = '" & strVendorRowDescr & "';")
    	            '' -----------------------------------------------

    	            '' -- Put Row Details ----------------------------
					for n = 0 to dtVendor.Rows.count-1
				        strVendorRowID = Iif(Trim(dtVendor.rows(n).item("pRowID"))="","New " & n, Trim(dtVendor.rows(n).item("pRowID")))
                        strVendorRowDescr = Trim(dtVendor.rows(n).item("VendorID")) _
                            & "|" & Replace(Trim(dtVendor.rows(n).item("VendorName")), "'", "&#39;") _
                            & "|" & strVendorRowID _
                            & "|" & Val(dtVendor.rows(n).item("chkActive")) _
                            & "|" & Val(dtVendor.rows(n).item("RemoveFlag")) 
				        response.write("tblVendor.addItem('" & strVendorRowDescr & "', '" & strVendorRowID & "'," & intmode & ");" & vbnewline)
				    Next
    	            '' -----------------------------------------------
    	      %>
    	    }               
    	
    	function AddVendor()
    	    {
    	        window.open("../helps/HelpForm.aspx?HelpNo=354&IdField=hdVenID&TextField=hdVendorIDDtl&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
    	    }
    	
    	function ShowVendors()
    	    {
    	        if(IsBlank(document.Form1.hdVenID.value)) return;
				var VendorName=document.Form1.hdVendorIDDtl.value;
				var VendorID=document.Form1.hdVenID.value;
														
				document.Form1.hdVenID.value="";
				document.Form1.hdVendorIDDtl.value="";
				
				var i;
				
				if(tblVendor.records > 0)
					{
					    if (tblVendor.records==1)
					        { 
					            if(document.Form1.hdVendRowID.value==VendorID)	
							        {
							            tblVendor.listIndex=1;
									    return false;
								    }
							}
						else
								{
									for(i=1;i<=tblVendor.records;i++)
										{
											if(document.Form1.hdVendRowID[i-1].value==VendorID)	
												{
													tblVendor.listIndex = i-1;
													return false;
												}
										}
								}
					}
				tblVendor.addItem(strTrans(VendorID, "'", "&#39;")+'|'+ strTrans(VendorName, "'", "&#39;")+'|New '+tblVendor.records +'|0|0','New '+tblVendor.records,<%=intMode%>);
    	    }  
    	
    	function SaveVendorDetails()
		    {
		        var f=document.Form1 ;
			    var i, strVendDetail='';
    			
    			if (document.Form1.hdPMVpRowID == null) return true;

    			if (document.Form1.hdPMVpRowID.length == null)
	                    {
		                    strVendDetail = f.hdPMVpRowID.value + 
			                    '|' + f.hdVendRowID.value +
			                    '|' + f.txtVendorDescr.value +
			                    '|' + ((f.ChkActive.checked) ? 1 : 0) +
			                    '|' + ((f.ChkVendRem.checked) ? 1 : 0); 
	                    }
	                else
		                {	
			                for(i=0;i<document.Form1.hdPMVpRowID.length;i++)
			                    {
				                    strVendDetail = strVendDetail  + ((strVendDetail=='') ? "" : "~") +
				                        f.hdPMVpRowID[i].value + 
				                        '|' + f.hdVendRowID[i].value +
				                        '|' + f.txtVendorDescr[i].value +
				                        '|' + ((f.ChkActive[i].checked) ? 1 : 0) +
				                        '|' + ((f.ChkVendRem[i].checked) ? 1 : 0);
			                    }
	                    }
		        f.hdVendorDetail.value= strVendDetail;	
		    	return true; 	
			}      
    	//-----------------------------------------------------------------------
    	
    	//--MR HTC fxn-----------------------------------------------------------
    	function LoadMRDetail()
    	    {
    	        <%
    	            Dim k as integer
    	            Dim strMRRowID, strMRRowDescr as string
                    
    	            '' -- Put Column Headings ------------------------
                    strMRRowDescr = "S No." _
                        & "|<A class=""AncHomePage XXSmall"" href=javascript:CallForm(" & Chr(34) & "TEAM" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")>M R†</a>" _
                        & "|Project Lead|Remove"
    	            Response.Write("tblMR.heading = '" & strMRRowDescr & "';")
    	            '' -----------------------------------------------

    	            '' -- Put Row Details ----------------------------
					for k = 0 to dtMRTeam.Rows.count-1
					    strMRRowID = Iif(Trim(dtMRTeam.rows(k).item("pRowID"))="","New " & k,Trim(dtMRTeam.rows(k).item("pRowID")))
					    strMRRowDescr = Trim(dtMRTeam.rows(k).item("MRID")) _
					        & "|" & Replace(Trim(dtMRTeam.rows(k).item("MRTeamName")), "'", "&#39;") _
					        & "|" & strMRRowID _
					        & "|" & Val(dtMRTeam.rows(k).item("ProjectLead")) _
					        & "|" & Val(dtMRTeam.rows(k).item("RemoveFlag")) 
						response.write("tblMR.addItem('" & strMRRowDescr & "', '" & strMRRowID &"'," & intmode & ");" & vbnewline)
					Next
    	            '' -----------------------------------------------
    	      %>
    	    } 
    	
    	function AddMRTeam()
    	    {
    	        window.open("../helps/HelpForm.aspx?HelpNo=355&IdField=hdMID&TextField=hdMRIDDtl&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
    	    }    
    	
    	function ShowMRTeam()
    	    {
    	        if(IsBlank(document.Form1.hdMID.value)) return;
				var MRName=document.Form1.hdMRIDDtl.value;
				var MRID=document.Form1.hdMID.value;
				var intPrjLead = 0;
														
				document.Form1.hdMID.value="";
				document.Form1.hdMRIDDtl.value="";
				
				var i;
				
				if(tblMR.records > 0)
					{
					    if (tblMR.records==1)
					        { 
					            if(document.Form1.hdMRRowID.value==MRID)	
							        {
							            tblMR.listIndex=1;
									    return false;
								    }
							}
						else
								{
									for(i=1;i<=tblMR.records;i++)
										{
											if(document.Form1.hdMRRowID[i-1].value==MRID)	
												{
													tblMR.listIndex = i-1;
													return false;
												}
										}
								}
					}
				if (tblMR.records==0)
				    intPrjLead = 1;
				else
				    intPrjLead=0;
				    
				tblMR.addItem(strTrans(MRID, "'", "&#39;")+'|'+ strTrans(MRName, "'", "&#39;")+'|New '+tblMR.records +'|'+intPrjLead+'|0','New '+tblMR.records,<%=intMode%>);
    	    } 
    	
    	function SaveMRTeamDetails()
    	    {
    	        var f=document.Form1 ;
			    var i, strMRTeamDetail='';
    			
    			if (document.Form1.hdPMMRpRowID == null) return true;

    			if (document.Form1.hdPMMRpRowID.length == null)
	                    {
		                    strMRTeamDetail = f.hdPMMRpRowID.value + 
			                    '|' + f.hdMRRowID.value +
			                    '|' + f.txtMRTeamDescr.value +
			                    '|' + ((f.optPrjLead.checked) ? 1 : 0) +
			                    '|' + ((f.ChkMRRem.checked) ? 1 : 0); 
	                    }
	                else
		                {	
			                for(i=0;i<document.Form1.hdPMMRpRowID.length;i++)
			                    {
				                    strMRTeamDetail = strMRTeamDetail  + ((strMRTeamDetail=='') ? "" : "~") +
				                        f.hdPMMRpRowID[i].value + 
				                        '|' + f.hdMRRowID[i].value +
				                        '|' + f.txtMRTeamDescr[i].value +
				                        '|' + ((f.optPrjLead[i].checked) ? 1 : 0) +
				                        '|' + ((f.ChkMRRem[i].checked) ? 1 : 0);
			                    }
	                    }
		        f.hdMRTeamDetail.value= strMRTeamDetail;	
		    	return true;
    	    }               
    	//-----------------------------------------------------------------------  
    	
    	//--Activity Related fxn-------------------------------------------------
    	function OpenActivityForm(pRowID, jID)
    	    {
    	        window.open("PMActivityEntry.aspx?OptionId=<%=strOptionID%>&HdrID=<%=strpRowID%>&RowID="+pRowID+"&Mode=<%=intMode%>");
    	        //parent.location="PMActivityEntry.aspx?OptionId=<%=strOptionID%>&HdrID=<%=strpRowID%>&RowID="+pRowID+"&Mode=<%=intMode%>";
    	    }   
    	
    	function OpenSeqForm()
    	    {
    	        window.open("PMGroupSeqEntry.aspx?OptionId=<%=strOptionID%>&HdrID=<%=strpRowID%>&Mode=<%=intMode%>","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
    	    }        
    	    
    	//Date Calnder Function
        function MyShowCalendar(txtFld,jIdx)
		    {
	            if(txtFld == null)  return ;
	            
	            if(txtFld.length== null) 
	                        txtFld = txtFld ;
	                else txtFld = txtFld + '['+(jIdx)+']' ;

                ShowCalendar('D',txtFld,'../Helps/');  
		    }
		 // ------------------------------     
		 
		//Function to call comments
	    function CallComments(jContID, jContType, jContString)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jContID+"&ContextType="+jContType+"&ContextString="+jContString+"&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
    	    //-----------------------------------------------------------------------
    	
    	//---Form Submit --------------------------------------------------------    
        function callSubmit()
            {
                if(IsBlank(document.Form1.txtProject.value) )
                    {
                        alert('Please specify Project!');
                        document.Form1.txtProject.focus();
                        return false;
                    }
                if(IsBlank(document.Form1.txtCDate.value) )
                    {
                        alert('Creation Date Can not be Blank!');
                        document.Form1.txtCDate.focus();
                        return false;
                    }
                if(IsBlank(document.Form1.txtCustomer.value) )
                    {
                        alert('Customer Can not be Blank!');
                        document.Form1.txtCustomer.focus();
                        return false;
                    }

                if("<%=Trim(strpRowID)%>" != '')
		            {
		                if(!SaveVendorDetails()) return false;
		                if(!SaveMRTeamDetails()) return false;
		            }    
            
                return true;          
            }
        //-----------------------------------------------------------------------        
                
        //---pLoad --------------------------------------------------------------        
        function pLoad()
		    {
		        if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.btnSearchGo.click();
    			
			    if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
		//-----------------------------------------------------------------------        	
        </script>
    </div>
		<form id='Form1' method='post' runat='server'>
	    <!--============== PM Header =================================================-->
			<table cellpadding='2' cellspacing='0' width='100%' border='0'>
				<tr class='GroupHead' style="height:22">
					<td nowrap align='left' colspan='3'>
					    <a id='Top' class='GroupHead'>&nbsp;
					    <%=iif(Trim(dtHdr.Rows(0).Item("TeamID"))="","Product Development Group",Trim(dtHdr.Rows(0).Item("Team"))) %>
					    </a>
					</td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>

				<tr style="height:26">
					    <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
					        <%
					        if Trim(dtHdr.Rows(0).Item("pRowID")) <> "" then
					                Response.Write("<a href='#Vendor' class='AncHomePage XXSmall' id='Vendor1'>Vendor</a><span class='questions'>&nbsp;|&nbsp;</span>")
					                Response.Write("<a href='#MR' class='AncHomePage XXSmall' id='MR1'>M R </a><span class='questions'>&nbsp;|&nbsp;</span>")
					            
					            '[Lalit      26-May-2008         Commented code Replaced with uncommented]
					            ''Response.Write("<a href='javascript:CallComments(" & Chr(34) & Trim(strpRowID) & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & Chr(34) & ")' class='AncHomePage XXSmall'>Comments...</a>")
					            Dim strCommText, strCommStyle as String
                                strCommText = "" : strCommStyle = ""
                                strCommText = POFxn.GetCommentText("91", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, False)
	                            Response.Write("<a href='javascript:CallComments(" & Chr(34) & Trim(strpRowID) & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & Chr(34) & ")' class='" & strCommStyle & "'>" & strCommText & "</a>")
					                Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
					            '-----------------------------------------------------------------------------
					        End if
                            %>
                            &nbsp;
					    </td>				    
					    <td align="right" colspan="2" nowrap class="BorderRight BorderBottom">&nbsp;
						    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
						    <input type="submit" id="btnClose" name="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
						    <input type="submit" id="btnFile" name="btnFile" value="File" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
						    <input type="submit" id="btnFuture" name="btnFuture" value="Futuristic" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
    					    <input type="button" id="btnReOpen" name="btnReOpen" value="Re-Open" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
                        </td>
			    </tr>
			    <%If lblErrorMsg.Visible Then%>
			        <tr>
			            <td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom BorderRight">
			                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
			            </td>
			        </tr>
			    <%End if %>
			    

				<!----- Project & Date ----------------------->
				<tr>
				    <td class="BorderLeft BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Project&nbsp;<sup>*</sup></td>
				    <td class="BorderRight BorderBottom" width="48%" >
				        <%Response.Write("<input type='text' id='txtProject' name='txtProject' maxlength='100' class='InputNoBorder Bold' " & IIf(intMode > 0 and trim(strpRowID) = "", " ", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & "' style='width: 100%'/>")%>
				    </td>
				   <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Date<sup>*</sup></td>
					<td class="BorderRight BorderBottom" >
						<%
						    Response.Write("<input id='txtCDate' name='txtCDate' type='text' maxLength='10' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CreationDate"), intDtFormat) & "' " & IIf(intMode > 0 and trim(strpRowID) = "", " onblur='checkDate(this," & intDtFormat & ",1)' ", " readonly ") & " class='InputNoBorder' style='width:90%' TabIndex='4'/>")
						    If Trim(strpRowID) = "" And intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtCDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
						    End If
							Response.write("&nbsp;")
						%>
					</td> 
				</tr>
				<!-------------------------------------------->
				
				<!----- Customer & Buyer --------------------->
				<tr>
				    <td class="BorderLeft BorderRight BorderBottom questions" style="font-size :x-small " nowrap="nowrap" valign="middle" width="2%">
                        <%
    			            Response.Write("&nbsp;")
                            If Trim(strpRowID) = "" Then
    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "ASSR" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")' class='AncHomePage'>Customer<sup>*</sup></a>&nbsp;")
    				        Else
    				            Response.Write("Customer<sup>*</sup>&nbsp;")
                            End If
    			        %>
                    </td>
				    <td class="BorderRight BorderBottom" width="48%" >
                        <%
                            Response.Write("<input type='hidden' name='txtCustomerID' id='txtCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
                            Response.Write("<input type='text' name='txtCustomer' id='txtCustomer' value='" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:90%; CURSOR: pointer' onclick='javascript:CallForm(" & Chr(34) & "CUST" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")'/>")
                            If Trim(strpRowID) = "" And intMode <> 0 Then
                                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "230" & Chr(34) & "," & Chr(34) & "txtCustomerID" & Chr(34) & ", " & Chr(34) & "txtCustomer" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
                            End If
                        %>
				    </td>
				    <td class=" BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Buyer&nbsp;</td>
				    <td class="BorderRight BorderBottom" width="48%" style="font-size :x-small ">
				            <%Response.Write("<input type='text' id='txtBuyer' name='txtBuyer' maxlength=100 class='InputNoBorder' " & IIf(intMode > 0, " ", "readonly") & " value='" & Replace(Trim(dtHdr.Rows(0).Item("BuyerContact")), "'", "&#39;") & "' style='width: 100%'/>")%>
				    </td>
				</tr>
				<!-------------------------------------------->
				
				<!----- Target Date & Team ------------------->
                <tr>
				    <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Target Date</td>
					<td class="BorderRight BorderBottom" width="48%" >
						<%
						    Response.Write("<input id='txtTDate' name='txtTDate' type='text'  value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TargetDate"), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readonly ") & " class='InputNoBorder' style='width:90%' TabIndex='4'/>")
						    If intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtTDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
						    End If
							Response.write("&nbsp;")
						%>
					</td> 
				    <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">
                    <%
                        Response.Write("&nbsp;")
                        If Trim(strpRowID) = "" Then
                            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "99" & Chr(34) & ")' class='AncHomePage'>Team</a>&nbsp;")
                        Else
                            Response.Write("Team&nbsp;")
                        End If
                    %>
				    </td>
					<td class="BorderRight BorderBottom" width="48%" >
					    <%
					        Response.Write("<input type='hidden' name='txtTeamID' id='txtTeamID' value='" & Trim(dtHdr.Rows(0).Item("TeamID")) & "' />")
					        Response.Write("<input type='text' name='txtTeam' id='txtTeam' value='" & Replace(Trim(dtHdr.Rows(0).Item("Team")), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:90%; CURSOR: pointer' onClick='javascript:CallForm(" & Chr(34) & "TEAMENTRY" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("TeamID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' />")
					        If intMode <> 0 Then
					            Response.Write("<IMG style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "247" & Chr(34) & "," & Chr(34) & "txtTeamID" & Chr(34) & ", " & Chr(34) & "txtTeam" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
					        End If
						    Response.write("&nbsp;")
					    %>
					</td>
				</tr>
				<!-------------------------------------------->
				
				<!----- Status Remarks ----------------------->
				<%
				    Dim blnShow as Boolean 
				    
				    if dtHdr.Rows(0).Item("Status") = "20" then
				        blnShow = blnFile				    
				    Else if dtHdr.Rows(0).Item("Status") = "30" then
				        blnShow = blnClose				    
				    Else if dtHdr.Rows(0).Item("Status") = "60" Then 
				        blnShow = blnFuturistic
				    End if
				%>
				<%if (dtHdr.Rows(0).Item("Status") = "20" Or dtHdr.Rows(0).Item("Status") = "30" Or dtHdr.Rows(0).Item("Status") = "60") then%>
                <tr>
				    <td class="BorderRight BorderBottom questions" nowrap valign="middle" style="font-size :x-small;width:2%" >
				        &nbsp;Remarks
				    </td>
					<td class="BorderRight BorderBottom" colspan="3" style="width:98%" >
						<%
						    Response.Write("<input type='text' name='txtStatusRemarks' id='txtStatusRemarks' " & iif(blnShow,"","readonly") & " value='" & Replace(trim(dtHdr.Rows(0).Item("StatusRemarks")), "'", "&#39;") & "' maxlength='100' class='InputNoBorder' style='width:87%' />")
						%>
						<%if blnShow then %>
						    <input type="submit" name="btnStatusUpdate" id="btnStatusUpdate" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
						<%End if %>    
					    &nbsp;
					</td>
				</tr>
				<%End if %>
				<!-------------------------------------------->
				
				<tr>
				  	<td colspan="4" class='FourPX'>&nbsp;</td>
				</tr>	
				
			</table>
		<!--============== End PM Header =============================================-->
		
		
		<%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
			
		<!--============== Activities ================================================-->
		    <%FillActivityGrid()%>  
		<!--============== End Activities ============================================-->    
		
		<!--============== Vendor & MR================================================-->
		    <table cellspacing="0" cellpadding="1" width="100%" border="0">
		        <tr class="silver" style="height:24">
		            <!--Vendor Add-------------------------------->
		            <td nowrap align="left" valign='middle' colspan="3" class='BorderTopSilver BorderLeftSilver'>&nbsp;
		                <a id="Vendor" class="questions Bold SmallCaps" href="#Top">Vendor(s)</a>
		            </td>
		            <td nowrap align="right" valign="middle" class="BorderTopSilver BorderRightSilver" colspan="1">&nbsp;
		                <input id="hdVendorIDDtl" type="text" name="hdVendorIDDtl" style="WIDTH: 0px; HEIGHT: 0px" onfocus="ShowVendors()" />
		                <input id="hdVenID" type="hidden" name="hdVenID" />
		                    <%If intMode <> 0 then 	%>
						       <input id="btnAddVendor" class="InputButton AncHomePage" type="button" value="Add" onclick="javascript:AddVendor()" name="btnAddVendor" />
						    <%End If%>
						<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;
            		</td>
            		<!-------------------------------------------->
            		
            		<!--MR Add------------------------------------>
            		<td nowrap align="left" valign='middle' colspan="3" class='BorderTopSilver BorderLeftSilver'>&nbsp;
            		    <a id ="MR" class="questions Bold SmallCaps" href="#Top">M R</a>
            		</td>
            		<td nowrap align="right" valign="middle" colspan="1" class='BorderTopSilver BorderRightSilver'>&nbsp;
            		    <input id="hdMRIDDtl" type="text" name="hdMRIDDtl" style="WIDTH: 0px; HEIGHT: 0px" onfocus="ShowMRTeam()" />
            		    <input id="hdMID" type="hidden" name="hdMID" />
            		    <%If intMode <> 0 then 	%>
            		        <input id="btnAddMR" class="InputButton AncHomePage" type="button" value="Add" onclick="javascript:AddMRTeam()" name="btnAddMR" />
            		    <%End If%>
					    <a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;
            		</td>
            		<!-------------------------------------------->
            	</tr>
            	    
        	    <tr>
        	        <!--Vendor HTC-------------------------------->
			        <td valign="top" class="BorderLeftSilver BorderRightSilver BorderBottomSilver silver" colspan="4">
				        <table class="MultiListVendor" id="tblVendor" name="tblVendor" onload="LoadVendorDetail()" cellspacing="0" cellpadding="1" width="100%" border="1" borderColor="silver">
				        </table>
			        </td>
			        <!-------------------------------------------->
			        
			        <!--MR HTC------------------------------------>
			        <td valign="top" class="BorderLeftSilver BorderRightSilver BorderBottomSilver silver" colspan="4">
				        <table class="MultiListMR" id="tblMR" name="tblMR" onload="LoadMRDetail()" cellspacing="0" cellpadding="1" width="100%" border="1" borderColor="silver">
				        </table>
			        </td>
			        <!-------------------------------------------->
			    </tr>	
			    <tr>
				    <td colspan="8" class='FourPX'>&nbsp;</td>
			    </tr>	
		    </table>
		<!--============== End Vendor & MR============================================-->
		<%End if%>
		
		    <table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr>
					<td colspan="5" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td width='1%'colspan="1" class="BorderPageBottom silver XXSmall" height="20">&nbsp;
					    <a class="AncHomePage XXSmall" href="#Top">Top</a>&nbsp;
					</td>
				</tr>	
				<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>
			</table>
		
		    <!--Hidden Field------------------------------>
            <input type='hidden' id='hdPMRowID' name='hdPMRowID' value='<%=strpRowID%>' />
            <input id="hdVendorDetail" type="hidden" name="hdVendorDetail" />
            <input id="hdMRTeamDetail" type="hidden" name="hdMRTeamDetail" />
            
            <!-------------------------------------------->
        </form>
	</body>
</html>
