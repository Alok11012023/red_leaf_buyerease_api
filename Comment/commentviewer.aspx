<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CommentViewer" CodeFile="CommentViewer.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCommentView" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body style="margin:0 0 0 0">
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
				<%
				
					Dim intLoop as integer
					
					Response.Write("<TR class='GroupHead' height='20'>")
					Response.Write("<td colspan=3>Viewers</td>")
					Response.Write("</TR></thead>")
					
					For intLoop = 0 to Dataset.Tables(0).Rows.Count - 1

						Response.Write("<TR><td width='1%'>&nbsp;</td>")

						' Viewed by
						Response.Write("<td>")
						If Trim(Dataset.Tables(0).Rows(intLoop).Item("UserName")) = CommonFxn.User.ID Then Response.Write("<strong>")
						Response.Write(Trim(Dataset.Tables(0).Rows(intLoop).Item("UserName")))
						If Trim(Dataset.Tables(0).Rows(intLoop).Item("UserName")) = CommonFxn.User.ID Then Response.Write("</strong>")
						Response.Write("</td>")

						' Viewed On
						Response.Write("<td>")
						If Not IsDBNull(Dataset.Tables(0).Rows(intLoop).Item("ViewedOn")) Then 
							Response.Write(Format(Dataset.Tables(0).Rows(intLoop).Item("ViewedOn"), "MMM/d/yyyy hh:mm tt"))
						End if
						Response.Write("&nbsp;</td>")
						Response.Write("</TR>")
					Next

					Response.Write("<TR><td colspan=3 class='BorderPageBottom'>&nbsp;</td></TR>")
				%>
			</table>
		</form>
	</body>
</html>
