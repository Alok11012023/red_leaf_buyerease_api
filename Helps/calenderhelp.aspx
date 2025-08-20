<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CalenderHelp" CodeFile="CalenderHelp.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrcalenderhelp" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <%--<meta http-equiv="X-UA-Compatible" content="IE=9" />--%>
		<style>
@media all 
{
  IE\:Calendar 
  {
    behavior: url(<%=iif(SelectionType="D","calendarD.htc","calendarW.htc")%>) ;
    width : 85%;
  }
}
        </style>
</head>
	<body BGCOLOR="#e2e2e2" TEXT="#000000" onload='pload()' topmargin=5 leftmargin=5 rightmargin=0 bottommargin=->
    <div runat="server">
    <script type="text/javascript" language="javascript">

		var iDateFormat=<%=intDtFormat%>;
		var sTargetobj="<%=strTargetobj%>";
		var sStartDate ="<%=strStartDate%>";

	function pload()
		{
				<%If Not Page.IsPostBack Then%>
					var wWidth=320; wHeight=300;
					if(wWidth>screen.availWidth) wWidth=screen.availWidth;
					//if(wHeight>screen.availHeight) wHeight=screen.availHeight;
					window.resizeTo(wWidth,wHeight);
					window.moveTo( (screen.availWidth-wWidth)/2, (screen.availHeight-wHeight)/2);
				<%End If%>
		}
	</script>
    </div>
		<form id="Form1" method="post" runat="server">	
		<p align=center>
			<IE:Calendar id="cal" style="left: 0px; top:0px; width : 200; height : 175; border : 1px solid black;"></IE:Calendar>
		</p>
		</form>
	</body>
	
</html>
