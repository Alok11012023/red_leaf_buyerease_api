<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenTop" CodeFile="GenTop.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrgentop" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' leftmargin="0" topmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">
	function home()
		{
			parent.parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
			<%If Trim(strGenTypeDescr) <> "" Then%>
				parent.GenLeftN.location="GenLeftN.aspx?GenTypeID=<%=strGenTypeID %>&OptionID=<%=strOptionID %>&OpenMode=<%=intOpenMode%>";
			<%Else%>
					parent.GenRight.location="<%=CommonFxn.GErrorPage%>";
			<%End If%>
		}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<TABLE WIDTH="100%" cellSpacing="0" cellPadding="0" border="0" style="HEIGHT: 18px">
				<TR class="GroupHead" height="22">
					<TD align="left" valign="center" nowrap>
						&nbsp;
						<%=IIF(Trim(strGenTypeDescr)="","General Definition(s)",strGenTypeDescr)%>
						&nbsp;
					</TD>
					<td align="right">
					<%if intOpenMode <> 1 then%>
						<INPUT class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" type="button" value="Home" id="btnHome" name="btnHome" onclick="javascript:home()">
					<%end if%>	
					</td>
				</TR>
			</TABLE>
		</form>
	</body>
</HTML>
