<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEase.CommonHelp" CodeFile="CommonHelp.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrcommonhlp" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<title></title>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()">
    <div runat="server">
    <script language="javascript">

			function pload()
			{
				var isOpener=((window.opener==null)? false: true);
				<%
				    dim i as integer 
				    dim strRtnVal as string
				    strRtnVal = ""
				    for i = 0 to arrreturnfield.length-1
					    if Trim(arrreturnfield(i)) <> "" then
						    strRtnVal &= Replace(arrreturnvalue(i), "'", "&#39;") & "|"
						    response.write("if(window.opener!=null) ")
						    response.write("window.opener." & strFieldPrefix & "." & Replace(arrreturnfield(i), "'", "&#39;") & ".value='" & Replace(arrreturnvalue(i), "'", "\'") & "';" & vbnewline)
					    end if
				    Next
				    response.write("if(window.opener==null) window.returnValue='" & strRtnVal & "';" & vbnewline)
				%>
				window.close();
			}
		</script>
    </div>
	</body>
</html>
