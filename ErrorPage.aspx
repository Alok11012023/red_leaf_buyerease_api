<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Errorpage" CodeFile="ErrorPage.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrErrorPage" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<script language="javascript" src="../Scripts/JScriptdatalayer.js"></script>
</head>
	<body onload="pload()" leftmargin=0 topmargin=0 rightmargin=0>
    <div runat="server">
        <script language="javascript">
		
			function back2()
			{
				if(window.opener==null)
					window.history.back();
				else
				window.close();
			}
			function update2()
			{
				
					
			}
			
			function pload()
			{
					//if(opener!=null)
					//document.Form1.btnhome.disabled=true;
			}
		</script>
    </div>
		<form name="Form1" method="post" id="Form1">
			<TABLE style="LEFT: 0px; POSITION: absolute; TOP: 0px" cellSpacing="0" cellPadding="1" width="100%" border="0">
					<TR class='GroupHead'>
						<TD colSpan="3">&nbsp;Access denied&nbsp;
						</TD>
						<TD align="right">
							<INPUT class="InputTopButton" style="WIDTH: 50px; HEIGHT: 22px" onclick="javascript:back2()" type="button" value="Back" name="btnback" id="btnback">
						</TD>
					</TR>

				<TR>
					<TD colspan="4" align=center><br></TD>
				</TR>

				<TR>
					<TD colspan="4" align=center>
							<%
								Dim intError as int16
								If Trim(CommonFxn.ErrObj.Message) <> "" Then
									intError += 1
									Response.Write("" & Replace(CommonFxn.ErrObj.Message, "|", "<br>") & "<br>")
								End If
								If Trim(errMessage) <> "" Then
									intError += 1
									Response.Write("" & Replace(errMessage, Chr(13), "<br>") & "<br>")
								End If
								If Trim(Session("Error")) <> "" Then
									intError += 1
									Response.Write("" & Replace(Replace(Session("Error"), Chr(13), "<br>"), ":line", ":<b>line</b>") & "<br>")
								End If
								If intError < 1 Then
									Response.Write("You do not have sufficient permissions to view the page & its contents.<br /><br /><br />You are request to contact your System Administrator.")
								End If
							%>
							<hr><br>
					</TD>
				</TR>
			</TABLE>
			<input type="hidden" name="hdoptionid" id="hdoptionid" value="6">
		</form>
	</body>
</HTML>
