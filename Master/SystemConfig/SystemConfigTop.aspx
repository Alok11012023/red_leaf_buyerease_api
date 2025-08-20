<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigTop" CodeFile="SystemConfigTop.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSystemConfigTop" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' style="margin: 0 0 0 0">
    <div runat="server">
    <script language="javascript">
	function home()
		{
			parent.parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
				parent.SystemConfigLeft.location="SystemConfigLeft.aspx?OptionID=<%=strOptionID %>&OpenMode=<%=intOpenMode%>";
		}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<TABLE WIDTH="100%" cellSpacing="0" cellPadding="0" border="0" style="HEIGHT: 18px">
				<TR class="GroupHead" height="22">
					<TD align="left" valign="center" nowrap>&nbsp;System Configuration&nbsp;</TD>
					<td align="right">
					<%if intOpenMode <> 1 then%>
						<input class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" type="button" value="Home" name="btnHome" id="btnHome" onclick="javascript:home()" />
					<%end if%>	
					</td>
				</TR>
			</TABLE>
		</form>
	</body>
</html>
