<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ModuleDashboardShowlisting" CodeFile="ModuleDashboardShowlisting.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrModuleDashboardShowlisting" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		

	function home()
		{
			window.close();
		}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellSpacing="0" cellPadding="0" width="100%" border="0">
				<tr class="GroupHead" >
					<td align="left" style="FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial">
						<%=Trim(strTransaction)%>
					</td>
					<td align="right">
						<input id="btnClose" class='InputTopButton' onclick="javascript:home()" type="button" value="Close" name="btnClose" />
					</td>
				</tr>
				<tr>
					<td>
					</td>
				</tr>
			</table>
			<%
			    If dtTrasaction.Rows.Count <= 0 Then Exit Sub
			    Dim intTranx, intReport As Integer
			    Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='1'>")
			    Response.Write("<TR bgColor='silver' style='FONT-Weight: Bold; FONT-SIZE: xx-small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
			    Response.Write("<TD valign=middle colspan='2' align=center>" & Trim(strTransaction) & "</TD>")
			    Response.Write("</TR>")
			    Response.Write("<TR style='FONT-Weight: Bold; FONT-SIZE: xx-small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
			    Response.Write("<TD valign=middle align=center style='FONT-Weight: Bold; FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial'>Transactions</TD>")
			    Response.Write("<TD valign=middle align=center style='FONT-Weight: Bold; FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial'>Reports</TD>")
			    Response.Write("</TR>")
			    Response.Write("<tr>")
			    Response.Write("<td width='255px' valign='top' align='Left'>")
			    While intTranx < dtTrasaction.Rows.Count
			        Response.Write("<table id='tblTransaction' width='100%' border='0' cellpadding='3' cellspacing='0'>")
			        Response.Write("<td width='255px' valign='top' align='Left' class='BorderBottom'>")
			        'Response.Write("<input id = 'btn' & '" & Trim(dtTrasaction.Rows(intTranx).Item("ModuleName")) & "' class = 'InputButtonBorder XSmall' onclick='javascript:javascript:ModuleMenu(1)' style = 'width:180px;height: 30px' type='button' value= '" & Trim(dtTrasaction.Rows(intTranx).Item("Description")) & "'  name= 'btn' & '" & Trim(dtTrasaction.Rows(intTranx).Item("ModuleName")) & "' >&nbsp;")
			        Response.Write("&nbsp;<a class='AncHomePage SmallCaps' href='javascript:ModuleMenu(1)'>" & Trim(dtTrasaction.Rows(intTranx).Item("Description")) & "</a>")
			        Response.Write("</td>")
			        Response.Write("</Table>")
			        intTranx += 1
			    End While
			    Response.Write("<td width='255px' valign='top' align='Left'>")
			    While intReport < dtReport.Rows.Count
			        Response.Write("<table id='tblReport' width='100%' border='0' cellpadding='3' cellspacing='0'>")
			        Response.Write("<td width='255px' valign='top' align='Left' class='BorderBottom'>")
			        Response.Write("&nbsp;<a class='AncHomePage SmallCaps' href='javascript:ModuleMenu(1)'>" & Trim(dtReport.Rows(intReport).Item("Description")) & "</a>")
			        Response.Write("</td>")
			        Response.Write("</Table>")
			        intReport += 1
			    End While
			    Response.Write("</td>")
			    Response.Write("</tr>")
			    Response.Write("</Table>")%>
			<input type="hidden" name="hdCatgRowID" id="hdCatgRowID" />
		</form>
	</body>
</html>
