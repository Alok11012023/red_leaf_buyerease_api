<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfig" CodeFile="SystemConfig.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSystemConfig" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<frameset rows="23,*" border="0" frameSpacing="0" frameBorder="0">
		<frame name="SystemConfigTop" src="SystemConfigTop.aspx?OptionID=<%=strOptionID%>&amp;OpenMode=<%=intOpenMode%>" scrolling="yes" >
		<frameset cols="240,*" frameBorder="1">
			<frame name="SystemConfigLeft">
			<frame name="SystemConfigRight" scrolling="yes">
		</frameset>
		<noframes>
			<p id="p1">
				This HTML frameset displays multiple Web pages. To view this frameset, use a 
				Web browser that supports HTML 4.0 and later.
			</p>
		</noframes>
	</frameset>
</html>
