<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POAddEntry" CodeFile="POAddEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOAddEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
    <div runat="server">
      <script src="../Scripts/jquery-1.10.2.js" type="text/javascript"></script>
    <script src="../Scripts/jquery-ui.js" type="text/javascript"></script>
    <link href="../Scripts/jquery-ui.css" rel="stylesheet" type="text/css" />
    <script type="text/javascript" language="javascript">
		
    // =================== Customer Combo ===========================================================================
			function Buy(id, id_type, buy)
				{
					this.id = id;
					this.id_type = id_type;
					this.buy = buy;
				}
			BuyArray = new Array(
                <%
    				Dim i as integer
	    			If cboMRTeam.Items.Count > 0 And cboTeam.SelectedValue <> "" Then 
				        If Not isNothing(dtCust) then 
				            For i = 0 to dtCust.Rows.Count - 1
					            Response.Write("new Buy(" & Chr(34) & dtCust.Rows(i).Item("CustomerID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptDescr") & Chr(34) & ")" _
					                & Iif(i <> dtCust.Rows.Count - 1, ", ", "") )
				            Next
				        End If
				    End If
				   %>
				);
	
		
		function Customer(xobj)
		    {
		        var j=0;
		        var sel_type_index;
	            sel_type_index = xobj;
				var temp;
				for (i = document.Form1.cboDept.options.length; i >= 0; i--) 
				    document.Form1.cboDept.options[i] = null; 

				for (i=0;i<BuyArray.length;i++)
					{
						if(BuyArray[i].id==sel_type_index)
						{
							document.Form1.cboDept.options[j] = new Option(BuyArray[i].buy);	
				            //alert(BuyArray[i].id_type);
				            document.Form1.cboDept.options[j].value = BuyArray[i].id_type;
				            j++;
						}
					}
				document.Form1.cboDept.disabled = (document.Form1.cboDept.options.length < 2)
				document.Form1.cboDept.style.visibility = ( (document.Form1.cboDept.options.length < 1) ? 'hidden' : '');
                <%If blnPOAdvance Then%>
                    CheckForCancelledPO(xobj);
                <% End If %>
		    }
    // =================== End - Customer Combo =====================================================================

    function CheckForCancelledPO(CustomerID){
        var str, str1, val;
        str = POAddEntry.CheckCancelledPOAdvance(CustomerID).value;
        if(IsBlank(str))
            SetAttributeByID('trPOAdvance','','display','none');
        else{
            str = str.split('!|!');
            val = str[0];
            str = str[1].split('~');
            SetValueByID('spPOAdvanceList','html','');
            for(var i=0; i < str.length; i++)
            {
                str1 = str[i].split('|');
                str1 = "<a href=javascript:jsCallMasterForm('BPO','" + str1[0] + "','301015000')>" + str1[1] + "</a> &nbsp;";
                SetValueByID('spPOAdvanceList','html',GetValueByID('spPOAdvanceList','html') + str1);
            }
            str1 = " (Amt. - " + val + ')&nbsp;' ;
            SetValueByID('spPOAdvanceList','html', GetValueByID('spPOAdvanceList','html') + str1);
            SetAttributeByID('trPOAdvance','','display','');
        }
    }
    function OnPOAdvanceYesNo(val){
        SetValueByID('hdPOAdvanceYesNo','',val);
    }

    // =================== Save Validations =========================================================================
		function CallSubmitButton()
		    {
		        if(<%=Iif(blnShowVendor,1,0)%> > 0 && IsBlank(document.Form1.hdVendor.value))
		            {
		               alert("Please select Vendor!");
		               return false;
		            }
		        if(document.Form1.cboDept != null) document.Form1.cboDept.disabled = false;
		        return true;
		    }
    // =================== End - Save Validations ===================================================================

    // =================== Help & masters ===========================================================================
     function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
		function OpenVendorHelp()
		    {
			        window.open("../helps/HelpForm.aspx?HelpNo=209&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 1 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=01&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		   	        break;
    		        case 2 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=99&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 3 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 4 : 
				        var jCustID=''
				        if(document.Form1.cboCustomer != null) jCustID = document.Form1.cboCustomer.value;
				            else if( document.Form1.hdCustomerID != null) jCustID = document.Form1.hdCustomerID.value;
				        if(!IsBlank(jCustID))
    		                window.open("../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jCustID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 5 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 6 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        default:	
    		            break;	
    		        }		
    		        	
		    }	
    // =================== End - Help & masters =====================================================================

		function Close()
			{
				window.close();
			}

		function pload()
			{
				<%
				    If intCloseMe = 1 Then
				        Response.Write("parent.location = 'POEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strpRowID & "';" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
				    End If
				    
				    If cboMRTeam.Items.Count > 0 And blnShowCustomer Then
				        Response.Write("if(document.Form1.cboCustomer != null)" & vbNewLine)
				        Response.Write("Customer(document.Form1.cboCustomer.value);" & vbNewLine)
				        Response.Write("else if( document.Form1.hdCustomerID != null && !IsBlank(document.Form1.hdCustomerID.value))" & vbNewLine)
				        Response.Write("Customer(document.Form1.hdCustomerID.value);" & vbNewLine)
				    End If

	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(560, 440, true);" & vbNewLine)
	                End If
				%>
			}
        </script>
    </div>

		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager runat="server"  ID="PO"  ></asp:ScriptManager>
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
            <%  FrontObject.GetPageHeader("POAddEntry", False, False, 3, 1, strPOTypesDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
				
				<tr height='26'>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom" align="left">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>

				<tr>
					<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;
					    <a href="javascript:CallForms(1)" id="aMRTeam" class="questions">MR Team&nbsp;</a>
					</td>
					<td width='90%' colspan="3" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMRTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="True" ></asp:dropdownlist>
					    <%
					        If Not cboMRTeam.Visible And cboMRTeam.Items.Count > 0 Then
					            Response.Write("&nbsp;" & cboMRTeam.SelectedItem.Text & "&nbsp;")
					        ElseIf Not cboMRTeam.Visible Then : Response.Write("&nbsp;")
					        End If
					    %>
					</td>			
				</tr>

				<%If cboMRTeam.Items.Count > 0 Then%>
				    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;
					        <a href="javascript:CallForms(2)" id="aTeam" class="questions">Team&nbsp;</a>
					    </td>
					    <td colspan="3" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="41" AutoPostBack="False" ></asp:dropdownlist>
					        <%
					            If Not cboTeam.Visible And cboTeam.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboTeam.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboTeam.Visible Then : Response.Write("&nbsp;")
					            End If
					        %>
					    </td>	
				    </tr>

				    <%If blnShowCompany Then %>
				    <tr>
					    <td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;
					        <a href="javascript:CallForms(6)" id="aCompany" class="questions">Company&nbsp;</a>
					    </td>
					    <td width='90%' colspan="3" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
					        <%
				        If Not cboCompany.Visible And cboCompany.Items.Count > 0 Then
				            Response.Write("&nbsp;" & cboCompany.SelectedItem.Text & "&nbsp;")
				        ElseIf Not cboCompany.Visible Then : Response.Write("&nbsp;")
				        End If
					        %>
					    </td>			
				    </tr>
    				<%End if %>

				    <%If blnShowCustomer Then %>
				    <tr>				
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;
					        <a href="javascript:CallForms(3)" id="aCustomer" class="questions">Customer&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <asp:dropdownlist id="cboCustomer" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" onchange='javascript:Customer(this.value)'></asp:dropdownlist>
					        <%
					            If Not cboCustomer.Visible And cboCustomer.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboCustomer.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboCustomer.Visible Then : Response.Write("&nbsp;")
					            End If
				                Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & cboCustomer.SelectedValue & "' />")
					        %>
					    </td>
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;
					        <a href="javascript:CallForms(4)" id="aDept" class="questions" >Department&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <%
						        Response.Write("<select id='cboDept' name='cboDept' Font-Size='X-Small' style='WIDTH: 100%; visibility: hidden'></select>")
					        %>
					    </td>
                    </tr>	
    				<%End if %>


				  <%--  <%If blnShowVendor Then %>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;
                            <a id="LblVendor" class="questions" href="javascript:CallForms(5)">Vendor&nbsp;</a>
					    </td>
					    <td colspan="2"  class="BorderBottom">
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' readonly class='InputNoBorder' style='width:100%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
                            %>
 					    </td>
					    <td align="left"  class="BorderRight BorderBottom">
				        <%
				            If intMode > 0 Then
				                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenVendorHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				            End If
					    %>
					    </td>
				    </tr>
				    <%End If %>--%>

                    <%--Added By Niraj for Auto Complete Vendor 27 May 2015--%>

                     <%If blnShowVendor Then %>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;
                            <a id="LblVendor" class="questions" href="javascript:CallForms(5)">Vendor&nbsp;</a>
					    </td>
					    <td colspan="2"  class="BorderBottom">
                        <!-----Section Modified By Niraj for Autocomplete setting - 27 Mar 2015------>
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' ' " & IIf(intVendorHelp = 2, "readonly", "") & " ' class='InputNoBorder' style='width:100%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
                            %>
 					    </td>
					    <td align="left"  class="BorderRight BorderBottom">
				        <%
				            If intMode > 0 Then
				                Response.Write("<IMG style='CURSOR: pointer; display: " & IIf(intVendorHelp = 1, "none", "") & "' onclick='OpenVendorHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				            End If
					    %>
					    </td>
				    </tr>
				    <%End If %>

                    <%--End--%>

                    <%-- <tr>
                 <td class="BorderLeft BorderRight BorderBottom" width="10%" valign="middle">&nbsp;
                  <%
                      
                      If strOptionID = "302015000" Then
						        
                          If intSizegroupwithbarcodeanditemID <> 0 Then
                              Response.Write("<input  type='label' value='Customer PO File No'  class='InputNoBorder' style='width:90px;font-size: 11px' TabIndex='7' />")
                                End If
                                
                            End If
                                 %>
                                    </td>
                 <td colspan="4"  class="BorderBottom">
                        <input id='txtFileNumber' runat='server'  name='txtFileNumber' type='text'  class='InputNoBorder' style='width:90px' TabIndex='7' />
                        <%
                       
                            If strOptionID = "302015000" Then
						        
                                If intSizegroupwithbarcodeanditemID <> 0 Then
                                   
                                    Response.Write("<img style='cursor: pointer'    onclick='OpenHelp(" & Chr(34) & "1070" & Chr(34) & ", " & Chr(34) & "txtFileNumber" & Chr(34) & ", " & Chr(34) & "txtFileNumber" & Chr(34) & ")' alt='Select PO File No' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
                                End If
                                
                            End If
                                 %>
						   
                        </td>
                </tr>--%>

                    <%--End--%>


                    <%--Added By Mohit for Adjust PO Advance from any previous cancelled PO in this PO for Ablaze - 17 Oct 2015--%>

                     <%If blnPOAdvance Then %>
                    <tr id='trPOAdvance' style='display:none;'>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" colspan="3" valign="middle">&nbsp;
                        Adjust PO advance from cancelled PO (<span id='spPOAdvanceList'></span>) to this PO
                            <%--<a id="A1" class="questions" href="javascript:CallForms(5)">Vendor&nbsp;</a> --%>                     
					        <%
					            Response.Write("<input id='rdPOAdvanceYes' name='chkAdjustPOAdvance' onchange='OnPOAdvanceYesNo(this.value)' type='radio' value='1' checked /> Yes")
					            Response.Write("<input id='rdPOAdvanceNo' name='chkAdjustPOAdvance' onchange='OnPOAdvanceYesNo(this.value)' type='radio' value='2' /> No")
					            Response.Write("<input id='hdPOAdvanceYesNo' name='hdPOAdvanceYesNo' type='hidden' value='1' />")
                            %>
 					    </td>
					    <td align="left"  class="BorderRight BorderBottom">
					    </td>
				    </tr>
				    <%End If %>
				    
				    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;</td></tr>
				    
    				<% If cboTeam.Items.Count > 0 And (Not blnShowCustomer Or cboCustomer.Items.Count > 0) Then%>
				        <tr>
				            <td colspan="4" align="center" nowrap>&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit" value="Generate Purchase Order" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 360px; HEIGHT: 20px"/>
					        </td>
				        </tr>
    				<%End if %>
				<%End if %>

			    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;<br /><br /><br /><br /><br /><br /><br /><br /></td></tr>
			    
                  <%  FrontObject.GetPageFooter("PoAddEntry", False, False, 3, 1, "&nbsp;Use the above links to navigate to the respective masters and add particular(s).<br /> &nbsp;Refresh the page to proceed further.", "")%>
			</table>
		</form>
	</body>
</HTML>
