<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SampleInvoiceAddEntry" CodeFile="SampleInvoiceAddEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSampleInvoiceAddEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
    <div runat="server">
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
				for (i = GetObjectByID('cboDept').options.length; i >= 0; i--) 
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
//				document.Form1.cboDept.disabled = (document.Form1.cboDept.options.length < 2)
                SetAttributeByID('cboDept','','disabled', (GetObjectByID('cboDept').options.length < 2));
                SetAttributeByID('cboDept','','visibility', ((GetObjectByID('cboDept').options.length < 1) ? 'hidden' : ''));
//				document.Form1.cboDept.style.visibility = ( (document.Form1.cboDept.options.length < 1) ? 'hidden' : '');
		    }
    // =================== End - Customer Combo =====================================================================

    // =================== Save Validations =========================================================================
		function CallSubmitButton()
		    {
		        if(<%=Iif(blnShowVendor,1,0)%> > 0 && IsBlank(document.Form1.hdVendor.value))
		            {
		               alert("Please select Vendor!");
		               return false;
		            }
		        if(GetObjectByID('cboDept') != null) SetAttributeByID('cboDept','','disabled',false);
		        return true;
		    }
    // =================== End - Save Validations ===================================================================

    // =================== Help & masters ===========================================================================
		function OpenVendorHelp()
		    {
			        window.open("../../helps/HelpForm.aspx?HelpNo=209&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 1 : 
    		           window.open("../../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=01&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		   	        break;
    		        case 2 : 
    		            window.open("../../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=99&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 3 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 4 : 
				        var jCustID=''
				        if(GetObjectByID('cboCustomer') != null) jCustID = GetValueByID('cboCustomer');
				            else if( GetObjectByID('hdCustomerID') != null) jCustID = GetValueByID('hdCustomerID');
				        if(!IsBlank(jCustID))
    		                window.open("../../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jCustID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 5 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 6 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
                    default:	
    		            break;	
    		        }		

		    }	
    // =================== End - Help & masters =====================================================================

		function pload()
			{
				<%
				    If intCloseMe = 1 Then                         
                        Response.Write("parent.location = 'POEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strpRowID & "';" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
				    End If
				    If cboMRTeam.Items.Count > 0 And blnShowCustomer Then
				        Response.Write("if(GetObjectByID('cboCustomer') != null)" & vbNewLine)
				        Response.Write("Customer(GetValueByID('cboCustomer'));" & vbNewLine)
				        Response.Write("else if(GetObjectByID('hdCustomerID') != null && !IsBlank(GetValueByID('hdCustomerID')))" & vbNewLine)
				        Response.Write("Customer(GetValueByID('hdCustomerID'));" & vbNewLine)
				    End If
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(560, 440, true);" & vbNewLine)
	                End If
				%>
			}
        </script>
    </div>

		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager runat="server"  ID="scmSIAddEntry"  ></asp:ScriptManager>
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:22px">
					<td nowrap align="left" colspan="3"><%=strPOTypesDescr%></td>
					<td  nowrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="width: 60px; height: 20px" onclick="javascript:CloseME()" />&nbsp;
					</td>
				</tr>
				<tr style="height:26px" class="questext2">
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom" >&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>
				<tr>
					<td width="10%" class="BorderLeft BorderRight BorderBottom"  nowrap align="left">&nbsp;
					 <%--   <a href="javascript:CallForms(1)" id="aMRTeam" class="questions">MR Team&nbsp;</a>                 --%>     
                       <a href="javascript:jsCallMasterForm('TEAM','01')" id="aMRTeam" class="questions">MR Team&nbsp;</a>                       
					</td>
					<td width="90%" colspan="3" class="BorderRight BorderBottom">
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
                           <%-- <a href="javascript:jsCallMasterForm('TEAM','99')" id="aTeam" class="questions">Team&nbsp;</a>--%>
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
					    <td width="10%" class="BorderLeft BorderRight BorderBottom"  nowrap align="left">&nbsp;
					      <%--  <a href="javascript:CallForms(6)" id="aCompany" class="questions">Company&nbsp;</a>--%>                            
                            <a href="javascript:jsCallMasterForm('TEAM','99')"
					    </td>
					    <td width="90%" colspan="3" class="BorderRight BorderBottom">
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
					    <td width="10%" noWrap class="BorderLeft BorderRight BorderBottom"  align="left">&nbsp;
					       <%-- <a href="javascript:CallForms(3)" id="aCustomer" class="questions">Customer&nbsp;</a>--%>
                            <a href="javascript:jsCallMasterForm('ASSR','01')" id="aCustomer" class="questions">Customer&nbsp;</a>                      
                            </td>
					    <td width="40%" class="BorderRight BorderBottom" >
						    <asp:dropdownlist id="cboCustomer" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" onchange='javascript:Customer(this.value)'></asp:dropdownlist>
					        <%
					            If Not cboCustomer.Visible And cboCustomer.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboCustomer.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboCustomer.Visible Then : Response.Write("&nbsp;")
					            End If
				                Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & cboCustomer.SelectedValue & "' />")
					        %>
					    </td>
					    <td width="10%" noWrap class="BorderLeft BorderRight BorderBottom"  align="left">&nbsp;
					        <a href="javascript:CallForms(4)" id="aDept" class="questions" >Department&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" >
						    <%
						        Response.Write("<select id='cboDept' name='cboDept' Font-Size='X-Small' style='width: 100%; visibility: hidden'></select>")
					        %>
					    </td>
                    </tr>	
    				<%End if %>
				    <%If blnShowVendor Then %>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;
                            <a id="LblVendor" class="questions" href="javascript:CallForms(5)">Vendor&nbsp;</a>
                            <a id="A3" class="questions" href="javascript:jsCallMasterForm('ASS','90')">Vendor&nbsp;</a>
					    </td>
					    <td colspan="2" class="BorderBottom">
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' readonly class='InputNoBorder' style='width:100%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
                            %>
 					    </td>
					    <td class="BorderRight BorderBottom">
				        <%
				            If intMode > 0 Then
				                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenVendorHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25' />")
				            End If
					    %>
					    </td>
				    </tr>
				    <%End If %>
				    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;</td></tr>
    				<% If cboTeam.Items.Count > 0 And (Not blnShowCustomer Or cboCustomer.Items.Count > 0) Then%>
				        <tr>
				            <td colspan="4" align="center" nowrap>&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit" value="Generate Purchase Order" runat="server" class="InputButtonBorder XXSmall" style="width: 360px; height: 20px"/>
					        </td>
				        </tr>
    				<%End if %>
				<%End if %>

			    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;</td></tr>
			    <tr>
			        <td align="left" colspan="4" valign="top" class="silver XXSmall BorderPageBottom">
					    &nbsp;Use the above links to navigate to the respective masters and add particular(s).<br />
					    &nbsp;Refresh the page to proceed further.
				    </td>
			    </tr>
			</table>
		</form>
	</body>
</html>
