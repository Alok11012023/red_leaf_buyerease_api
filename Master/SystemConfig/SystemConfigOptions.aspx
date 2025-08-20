<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigOptions" CodeFile="SystemConfigOptions.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin:0 0 0 0">
    <div runat="server" >
    <script type="text/javascript" language="javascript">
        function LoadRight(jURL, jOpenMode) {
            switch (jOpenMode) {
                case 1:             // Lower iFrame
                    window.frames['iframeConfig'].document.location.href = jURL + "&OpenMode=" + jOpenMode;
                    //parent.SystemConfigRight.location = jURL + "&OpenMode=" + jOpenMode;
                    break;
                case 2:             // Parent Window
                    parent.location = jURL + "";
                    break;
                default:             // Open in New Window
                    window.open(jURL + "&OpenMode=" + jOpenMode + "");
                    break;
            }
        }
        function home() {
            parent.parent.location = "<%=CommonFxn.GMainPage%>";
        }
        function autoResize() {
            var newheight, objFrame;
            objFrame = GetObjectByID('iframeConfig');
            newheight = objFrame.contentWindow.document.body.scrollHeight;
            objFrame.height = (newheight-200) + "px";
        }
        function pload() {
            var frame = GetObjectByID('iframeConfig');
            frame.style.height = (screen.availHeight - 310) + 'px';
        }
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
            <%
                DisplaySystemConfig()
            %>
		</form>
	</body>
</html>
