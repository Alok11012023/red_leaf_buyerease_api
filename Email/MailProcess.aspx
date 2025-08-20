<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MailProcess" CodeFile="MailProcess.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMailProcess" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()"  >
    <div runat="server">
    <script type="text/javascript" language="javascript">
			function pLoad()
			{
	            if(<%=intCloseStatus%>==1)
			        {
				        alert("Email Process is complete");
				        window.close();
			        }
			   else
			        {
				        alert("No Email to process");
				        window.close();
			        }
	        }
		</script>
    </div>
		<form id="Form1" method="post"  runat="server" >
			<input type="hidden" id ="hdsrno" name="hdsrno" value = <%=intSrNo%>>
		</form>
	</body>
</html>
