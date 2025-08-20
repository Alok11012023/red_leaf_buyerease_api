<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserRightSaveAs" CodeFile="UserRightSaveAs.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSave" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5"><a name="Top"><%= IIf(intOptionType > 0, "Set User Preferences", "Copy User Rights")%></a>&nbsp;</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='49' />&nbsp;
					</td>
				</tr>

				<tr>
					<td nowrap width="2%" class='BorderLeft BorderRight BorderBottom questions'>&nbsp;<%= IIf(intOptionType > 0, "Setting", "User Name")%>&nbsp;</td>
					<td colspan='4' class='BorderBottom questions Bold'><%=strUserName%>&nbsp;</td>
					<td class='BorderRight BorderBottom' nowrap align='right'>
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" type="submit" value="Save As..." name="btnUpdate" TabIndex='48' runat="server"/>
					</td>
				</tr>
				<%If lblErrorMsg.Visible Then %>
				<tr>				
				    <td align="left" colspan='6' valign="top" class='BorderLeft BorderRight'>&nbsp;
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>	 
				<%End If%>

				
			    <tr height='22'>
					<td colspan="5" valign="top" class="silver BorderLeftSilver BorderTopSilver ErrorMessage">
					    &nbsp;Select Users for which the rights are to be set&nbsp;</td>
					<td valign="middle" align="right" class="silver BorderTopSilver BorderRightSilver">&nbsp;
					    <input id='btnAddUser' type='button' class='InputButtonBorder XXSmall' style='width: 80px; height: 20px' value='Select' onclick="javascript:jsOpenHelp('36','hdUsersSelection_AddRowDs','hdUsersSelection_AddRowID','btnUsersSelection_AddRow','',-1,6)" name='btnAddUser' />
					</td>
				</tr>

			    <tr>
					<td colspan="6" valign="top" class="silver BorderLeftSilver BorderRightSilver">
                       	<table id="UsersSelection_Table"  name="UsersSelection_Table" width="100%" cellpadding="0" cellspacing="0" border="0" bordercolor="silver">
						</table>
					</td>
				</tr>

				<tr><td colspan="6" class="BorderTopSilver FourPX">&nbsp;</td></tr>	
			</table>
			
            <input type='hidden' name='hdUsersSelection_AddRowDs' id='hdUsersSelection_AddRowDs' />
            <input type='hidden' name='hdUsersSelection_AddRowID' id='hdUsersSelection_AddRowID' />
			<input type='button' name='btnUsersSelection_AddRow' id='btnUsersSelection_AddRow' onclick='UsersSelection_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
            <input type='hidden' name='hdUsersSelection_Save' id='hdUsersSelection_Save' />

		</form> 
	</body>
</html>
