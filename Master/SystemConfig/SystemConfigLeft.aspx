<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigLeft" CodeFile="SystemConfigLeft.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSystemConfigLeft" runat="server">
 <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' style="margin: 10 5 10 10">
    <div runat="server">
    <script type="text/javascript" language="javascript">
	function LoadRight(jURL, jOpenMode) 
			{
			    switch (jOpenMode) {
			        case 1:             // Lower iFrame
        					parent.SystemConfigRight.location = jURL + "&OpenMode="+jOpenMode;
			                break;
			        case 2:             // Parent Window
    					    parent.location=jURL +"";
			                break;
			        default:             // Open in New Window
					        window.open(jURL +"&OpenMode="+jOpenMode+"");
			                break;
			             }
			}	

	function pload()
		{
		}

		</script>
    </div>
		<form id="Form1" method="post" runat="server">
            <%
                DisplaySystemConfigOptions()
            %>
		</form>
	</body>
</html>
