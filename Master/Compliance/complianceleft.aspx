<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceLeft" CodeFile="ComplianceLeft.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrcomplianceleft" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' leftmargin="0" topmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">

	function funTag(jRowID)
		{
			var i=0;
			if (document.all.tag1 == undefined) return;
			if (document.all.tag1.length == undefined)
				{
					if(document.all.tag1 != null)
					    {
    				        document.all.tag1.style.backgroundColor= "#605109";
						    document.all.tag1.style.color = "white";
				        }
				}
			else
				{
					for(i=0;i<document.all.tag1.length;i++)
						{
						    document.all.tag1[i].style.backgroundColor= ( (document.Form1.hdRowID[i].value == jRowID) ? "#605109" : "Transparent");
						    document.all.tag1[i].style.color= ( (document.Form1.hdRowID[i].value == jRowID) ? "white" : "");
						}
				}
		}

	function NodeClicked(jRowID)
	    {
	        funTag(jRowID);
	        parent.ComplianceRight.location="ComplianceRight.aspx?OptionID=<%=strOptionID %>&pRowID="+jRowID+"&ParentID=&OpenMode=<%=intOpenMode%>";
	    }	

	function pload()
		{
	        <%
	            Response.Write("NodeClicked('" & strpRowID & "');" & vbNewLine) 
	        %>
		}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<%
                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
				    DisplayTree()
                Response.Write("<table>")
			%>
		</form>
	</body>
</HTML>
