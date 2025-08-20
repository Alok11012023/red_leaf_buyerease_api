<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferAddEntry" CodeFile="ProductOfferAddEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html> 
<head id="Head1" runat = "server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager runat="server"  ID="PO"  ></asp:ScriptManager>
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="3"><%=strPOTypesDescr%></td>
					<td nowrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="width: 60px; height: 20px" onclick="javascript:CloseME()" />&nbsp;
					</td>
				</tr>
				<tr height='26'>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>

				<tr>
					<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;
					    <a href="javascript:jsCallMasterForm('TEAM', '01')" id="aMRTeam" class="questions">MR Team&nbsp;</a>
					</td>
					<td width='90%' colspan="3" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMRTeam" runat="server" height="22" width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="true"></asp:dropdownlist>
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
					        <a href="javascript:jsCallMasterForm('TEAM', '99')" id="aTeam" class="questions">Team&nbsp;</a>
					    </td>
					    <td colspan="3" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboTeam" runat="server" height="22" width="100%" Font-Size="X-Small" TabIndex="41" ></asp:dropdownlist>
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
					        <a href="javascript:jsCallMasterForm('ASS', '91')" id="aCompany" class="questions">Company&nbsp;</a>
					    </td>
					    <td width='90%' colspan="3" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboCompany" runat="server" height="22" width="100%" Font-Size="X-Small" TabIndex="43" ></asp:dropdownlist>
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
					    <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;
					        <a href="javascript:jsCallMasterForm('ASSR', '01')" id="aCustomer" class="questions">Customer&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <asp:dropdownlist id="cboCustomer" runat="server" height="22" width="100%" Font-Size="X-Small" TabIndex="43" onchange='javascript:Customer(this.value)'></asp:dropdownlist>
					        <%
					            If Not cboCustomer.Visible And cboCustomer.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboCustomer.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboCustomer.Visible Then : Response.Write("&nbsp;")
					            End If
					        Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & cboCustomer.SelectedValue & "' />")
					        %>
					    </td>
					    <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;
					        <a href="javascript:CallForms()" id="aDept" class="questions" >Department&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <%
						        Response.Write("<select id='cboDept' name='cboDept' Font-Size='X-Small' style='width: 100%; visibility: hidden'></select>")
					        %>
					    </td>
                    </tr>	
    				<%End if %>


				    <%If blnShowVendor Then
				            
				            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
				                & " " & "true" & ", " & Chr(34) & "imgHelp" & Chr(34) & ", " & Chr(34) & "imgHelp" & Chr(34) & ", ##SHOW##)"
				            'If 1 = 1 Then
				            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                    %>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;
                            <a id="LblVendor" class="questions" href="javascript:jsCallMasterForm('ASSR', '02')">Vendor&nbsp;</a>
					    </td>
					    <td class="BorderBottom">
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' readonly class='InputNoBorder questext2' style='width:90%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' />")
					            
					            If intMode > 0 Then
					                Response.Write("<img name='imgHelp' id='imgHelp' style='cursor: pointer;visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' onclick='javascript:jsOpenHelp(" & Chr(34) & "209" & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='25' />")
					            End If
                            %>
 					    </td>
					    <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;
					        <a href="javascript:CallForms()" id="a1" class="questions" >Enquiry Ref.&nbsp;</a>
                            </td>
                             <td  class="BorderBottom">
					        <%
					            Response.Write("<input id='hdEnqury' name='hdEnqury' type='text' value='" & strEnquryRef & "' readonly class='InputNoBorder questext2' style='width:80%' />")
					            Response.Write("<input type='hidden' value='" & strEnquryID & "' name='hdEnquryID' id='hdEnquryID' TabIndex='15' />")
                            %>
 					    
				        <%
				            If intMode > 0 And strEnquryID = "" Then
				                'Response.Write("<img name='imgHelpEnqury' id='imgHelpEnqury' style='cursor: pointer;visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";'   onclick='javascript:jsOpenHelp(" & Chr(34) & "209" & Chr(34) & ", " & Chr(34) & "hdEnqury" & Chr(34) & ", " & Chr(34) & "hdEnquryID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/" & cmpID & "/sysImages/help.gif'  TabIndex='27' />")
				                Response.Write("<IMG style='CURSOR: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1019" & Chr(34) & ", " & Chr(34) & "hdEnqury" & Chr(34) & ", " & Chr(34) & "hdEnquryID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'   >")
				            End If
					    %>
					    </td>
				   <%  Response.Write("</tr>")
				   'End If
               End If
				   %>
				    
				    <tr><td colspan="4" class="FourPX" nowrap >&nbsp;</td></tr>
				    
    				<% If cboTeam.Items.Count > 0 And (Not blnShowCustomer Or cboCustomer.Items.Count > 0) Then%>
				        <tr>
				            <td colspan="4" align="center" nowrap >&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit" value="Generate Product Offer" runat="server" class="InputButtonBorder XXSmall" style="width: 360px; height: 20px"/>
					        </td>
				        </tr>
    				<%End if %>
				<%End if %>

			    <tr><td colspan="4" class="FourPX" nowrap >&nbsp;</td></tr>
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
