<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POAddEntry" CodeFile="POVendorEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOAddEntry" runat="server">
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
    <div runat="server">
    <script type="text/javascript" language="javascript">

    // =================== Start - Save Validations =========================================================================
		function CallSubmitButton()
		    {
		        if(<%=Iif(blnShowVendor,1,0)%> > 0 && IsBlank(document.Form1.hdVendor.value))
		            {
                     
                      alert("Please Select <%=strVenderName%> !");
		               return false;
		            }
		        if(document.Form1.cboDept != null) document.Form1.cboDept.disabled = false;
		        return true;
		    }
    // =================== End - Save Validations ===================================================================

    // =================== Help & masters ===========================================================================
		function OpenVendorHelp(VPOID)
		    {
                
                
                    switch(VPOID)
                    {
			        case 1:
                    window.open("../../helps/HelpForm.aspx?HelpNo=994&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); 
                    break;
                    case 11:
                    window.open("../../helps/HelpForm.aspx?HelpNo=993&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); 
                    break;
                    case 31:
                    window.open("../../helps/HelpForm.aspx?HelpNo=995&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); 
                    break;
                     case 36:
                    window.open("../../helps/HelpForm.aspx?HelpNo=996&IdField=hdVendorID&TextField=hdVendor&TextAlso=T"); 
                    break;
                    default:
                     break;
                    }
		    }

		function CallForms(jNo)
		    {
		       switch (jNo) {

                    case 1 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=16&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;	
                    case 11 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=17&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
                    case 31 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=18&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
                    case 36 : 
    		           window.open("../../Master/General/GenDetail.aspx?GenID=445&MainID=&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=1","_blank","toolbar=no, status=yes, scrollbars");
    		           break;

    		        case 6 : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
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
				        Response.Write("parent.location = 'VPOEntry.aspx?OptionID=" & strOptionID &"&VPOID="& strVPOID & "&VPOMainID="& strVPOCaptionMainID & "&intmode=1&pRowID=" & strpRowID & "';" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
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
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="3"><%= strVPOTypesDescr%></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()" />&nbsp;
					</td>
				</tr>
				<tr height='26'>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom" align="left">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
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

				   


				    <%If blnShowVendor Then %>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;
                            <%
                                Response.Write("<a id='LblVendor' class='questions' href='javascript:CallForms(" & strVPOID & ")'> " & strVenderName & " </a>")
                                %>

                          
					    </td>
					    <td colspan="3" class="BorderBottom">
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='' readonly class='InputNoBorder' style='width:100%' />")
					            Response.Write("<input type='hidden' value='' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
                            %>
 					    </td>
					    <td class="BorderRight BorderBottom">
				        <%
				            If intMode > 0 Then
				                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenVendorHelp(" & strVPOID & " )' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				            End If
					    %>
					    </td>
				    </tr>
				    <%End If %>
				    
				    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;</td></tr>
				    
    				<% If cboCompany.Items.Count > 0 And  blnShowVendor Then%>
				        <tr>
				            <td colspan="4" align="center" nowrap> &nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit" value="Generate Purchase Order" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 360px; HEIGHT: 20px"/>
					        </td>
				        </tr>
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
</HTML>
