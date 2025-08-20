<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserRightJSTree" CodeFile="UserRightJSTree.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrUserRightJSTree" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
		function closeme()
			{
				window.close();
			}
		function pload()
			{
                InitJS('USERRIGHT', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" border="0" cellspacing="0" cellpadding="2">
				<tr class="GroupHead" height="22">
					<td colspan="2" nowrap>&nbsp;User Rights&nbsp;</td>
					<td nowrap align="right">
						<input type="button" id="close" name="close" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="closeme()" />&nbsp;
					</td>
				</tr>
				
			<%
				If Trim(strContactName) <> "" Then
					Response.Write("<tr>")
					Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap>&nbsp;" & strContactTypeName & "&nbsp;</td>")
			        Response.Write("<td class='BorderRight BorderBottom' colspan='2'>")
			        Response.Write("" & strContactName & "")
			        If Trim(strAssoContactName) <> "" Then Response.Write(" - " & strAssoContactName)
			        Response.Write("&nbsp;</td>")
					Response.Write("</tr>")
				End If
			%>
				<tr>
					<td class='BorderLeft BorderRight BorderBottom' nowrap width="2%">&nbsp;User Name&nbsp;</td>
					<td class='BorderBottom'><%=strUserName%>&nbsp;</td>
					<td class='BorderRight BorderBottom' nowrap align='right'>
						<input type="button" id="btnSave" name="btnSave" value="Update" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 22px" runat="server" />&nbsp;
					</td>
				</tr>
				<%If lblErrorMsg.Visible Then %>
				<tr>				
				    <td align="left" colspan='2' valign="top" class='BorderLeft BorderRight'>&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>	 
				<%End If%>
			</table>
			<table width="100%" border="0" cellspacing="0" cellpadding="0">
                <tr>
		            <td nowrap class='BorderLeft BorderRight BorderBottom' colspan='7'>
		                <%
		                    DisplayFeatureTree()
		                %>
		            </td>
		        </tr>
			</table>
		</form>
	</body>
</html>
