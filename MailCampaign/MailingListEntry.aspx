<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MailingListEntry" CodeFile="MailingListEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMailingListEntry" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    	<form id="Form1" method="post" encType="multipart/form-data" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">&nbsp;Mailing List&nbsp;</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="width: 60px; height: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan='5' valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom" colspan="2">
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Save" name="btnUpdate" runat="server" TabIndex='69' />
						&nbsp;
					</td>
				</tr>

				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtMailingListName' name='txtMailingListName' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("MailingListName"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='11'>")%>
					</td>
				</tr>

				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Source&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtMailingListSource' name='txtMailingListSource' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("MailingListSource"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='12'>")%>
					</td>
				</tr>
	             <%If intMode <> 0 then 	%>
				    <tr>
					    <td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Upload&nbsp;</td>
					    <td nowrap colspan='6' class="BorderRight BorderBottom">
					        <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" style="width:100%; height: 20px" />
					    </td>
				    </tr>
	             <%End If%>

				<!-- Gap ----------------------------------------->
				<tr><td nowrap colspan='7' class="BorderLeft BorderRight BorderBottom FourPX">&nbsp;</td></tr>

				<!-- Contacts ----------------------------->
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">
					    &nbsp;Contacts&nbsp;
					</td>
					<td nowrap align="right" colspan="2">
			             <%If intMode <> 0 then 	%>
			                <input type="button" id="btnAddContact" name="btnAddContact" class="InputTopButton" value="Add" onclick="javascript:MailingListEntry_AddContact()" />
			             <%End If%>
					&nbsp;
					</td>
				</tr>
				
				<!-- No. of Contacts & Pages ---------------->
				<%If intTotalPages > 1 Then  %>
				<tr>
					<td nowrap width="10%" colspan='2' class="BorderLeft BorderBottom">
					   &nbsp;<input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 72px;height: 20px" type="button" value="< Previous" name="btnPageBack" runat="server" />&nbsp;
					</td>
					<td nowrap width="90%" colspan='4' align="center" class="BorderBottom AncHomePage">
						<%
					        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "' />")
						    Response.Write("&nbsp;Total " & Format(dtDtl.Rows.Count, "##,##0") & " contacts - ")
						    Response.Write("&nbsp;Displaying " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & " pages")
						%>
					    
					</td>
					<td nowrap width="10%" align="right" class="BorderBottom">
					    <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 72px;height: 20px" type="button" value="Next >" name="btnPageNext" runat="server" />
					    &nbsp;
					</td>
				</tr>
				<%End If %>

				<!-- Contents ------------------------------->
				<tr>
				    <td nowrap colspan='7' class="BorderLeft BorderRight BorderBottom">
                    <table id="MailingListEntry_Table" name="MailingListEntry_Table" cellspacing="0" cellpadding="2" width="100%" border="0" borderColor="silver"></table>
					</td>
				</tr>
				<!--===============================================================================================-->
				<tr><td nowrap class="BorderLeft BorderRight FourPX" colspan="7">&nbsp;</td></tr>

				<!-- Audit Log ------------------------------>
				<tr><td colspan='7' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td colspan='5' nowrap class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td colspan='2' nowrap class="BorderPageBottom silver XXSmall Italic" align="right">
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td>
				</tr>
			</table>	
			<%
			    Response.Write("<input type='hidden' name='hdMailingListID' id='hdMailingListID' value='" & strMailingListID & "' />")
			    Response.Write("<input type='hidden' name='hdMailingListEntry_Save' id='hdMailingListEntry_Save' value='' />")
			%>
		</form>
	</body>
</HTML>
