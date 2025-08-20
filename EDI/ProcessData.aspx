<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProcessData" CodeFile="ProcessData.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrProcessData" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
 <body onload="pLoad()" style="margin: 0 0 0 0">
 <div runat="server">
 <script type="text/javascript" language="javascript">
		function pLoad()
		{
		    if(<%=intProcessOn%> < 2)
                setTimeout('document.Form1.submit();',10000);
         }
        </script>
 </div>
    <form id="Form1" method="post" runat="server" >
    <div>
        <%
        If intProcessOn < 2 Then
            Response.Write("Processing " & Format(intCurrentRecord,"##,##0") & " of " & Format(intTotalRecords,"##,##0") & " rows...")
        Else
            Response.Write("File Processed.  Redirecting...")
        End If
        %>
    
    </div>
    	<input type="hidden" name="hdProcessOn" id="hdProcessOn" value='<%= intProcessOn%>' />
    </form>
</body>
</html>
