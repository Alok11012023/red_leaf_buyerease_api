<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenRemove" CodeFile="GenRemove.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>

	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
			<table style="LEFT: 8px; position: absolute; top: 8px" cellSpacing="0" cellPadding="0" width="274" align="center" border="0">
				<tr class="GroupHead">
					<td colSpan="2">Summary</td>
					<td align="center">
						<!--INPUT style="WIDTH: 40px; HEIGHT: 15px" onclick="javascript:callclose()" tabIndex="3" type="button" value="Close"-->
					</td>
				</tr>
				<%
				    Dim arrRemove(), arrsub() As String, intloop As Integer
				    arrRemove = Split(strRemove, "|")
				    For intloop = 0 To UBound(arrRemove)
				        arrsub = Split(arrRemove(intloop), "`")
				        If arrsub.Length < 3 Then ReDim Preserve arrsub(2)
				        
				        Response.Write("<tr>")
				        Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom'>")
				        Response.Write("" & Replace(Trim(arrsub(1)), "'", "&#39;") & "")
				        If Trim(arrsub(2)) <> "" Then Response.Write("<br /><span class='NinePX'>" & Trim(arrsub(2)) & "</span>")
				        Response.Write("</td>")
				        'Response.Write(" ><FONT style='FONT-WEIGHT: bold; FONT-SIZE: large; COLOR: " & IIf(Val(arrsub(0)) = 0, "Red", "Green") & "; FONT-FAMILY: Wingdings'>" & Chr(251 + Val(arrsub(0))) & "</font>")
				        Response.Write("<td class='BorderRight BorderBottom' align=center><img alt ='Tick' src='" & IIf(Val(arrsub(0)) = 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossRed), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)) & "'  /></td>")
				        Response.Write("</tr>")
				    Next
			    %>
			</table>
		</form>
	</body>
</html>
