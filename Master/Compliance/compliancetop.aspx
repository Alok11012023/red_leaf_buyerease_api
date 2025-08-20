<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceTop" CodeFile="ComplianceTop.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrcompliancetop" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' leftmargin="0" topmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">

	function CallAddAudit()
	    {
	        <%
	            If Trim(strOptionID) <> "" Then
				    Response.Write("parent.ComplianceRight.location='ComplianceRight.aspx?OptionID=" & strOptionID & "&pRowID=&ParentID=&Mode=1&OpenMode=" & intOpenMode & "';" & vbNewLine)
		        End If
		    %>	
	    }

	function back()
		{
			//parent.parent.location="<%=CommonFxn.GMainPage%>";
			window.parent.close();  
		}	
	    
	function pload()
		{
		    <%
		        If Trim(strOptionID) <> "" Then
				    Response.Write("parent.ComplianceLeft.location='ComplianceLeft.aspx?OptionID=" & strOptionID & "&pRowID=" & strpRowID & "&OpenMode=" & intOpenMode & "';" & vbNewLine)
			    Else
				    Response.Write("parent.ComplianceRight.location='" & CommonFxn.GErrorPage & "';" & vbNewLine)
			    End If
            %>
		}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" cellSpacing="0" cellPadding="0" border="0" style="height: 18px">
				<tr class="GroupHead" height="22">
					<td align="left" valign="center" nowrap>
						&nbsp;Compliance Setup&nbsp;
					</td>
					<td align="right">&nbsp;
					   <%If CommonFxn.User.ContactType < 1 And CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001") Then%>
					        <input id="btnAddAudit" class="InputTopButton Bold" type="button" value="Add Compliance" onclick="javascript:CallAddAudit()" name="btnAddAudit" />&nbsp;
					   <%end if%>
					   <%if intOpenMode <> 1 then%>
					    	<input class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" type="button" value="Exit" name="btnback" onclick="javascript:back()">&nbsp;
					   <%end if%>	
					</td>
				</tr>
			</table>
		</form>
	</body>
</html>
