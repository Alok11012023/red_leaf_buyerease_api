<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AwblHelp" CodeFile="AwblHelp.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrAwblHelp" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-top:0;margin-left:0;margin-right:0;margin-bottom:0">
    <div runat="server">
		<script type="text/javascript" language="javascript">
		
		function selectme(vesselID,AWBpRowID) 
			{
			    document.Form1.hdAwbNo.value=AWBpRowID;
			    document.Form1.hdVesselID.value=vesselID;
			    if(document.Form1.btnUpdate != null)document.Form1.btnUpdate.click();
			}
		

        function Close()
            {
                window.close();
            }
            
        function pload()
            {
            }
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" height='22'>
					<td align="left" colspan="2">&nbsp;AWB Help</td>
					<td align="right" >
					    <input type="button" id="btnUpdate" name="btnUpdate"  style="width:0px ; height: 0 px" runat="Server" />     
					</td>
					<td align="right" colspan="2">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:Close()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
				<tr style="height : 28">
					<td nowrap>Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td noWrap align="left"><%=IIf(CboPage.Visible, "Page", "")%>
						<asp:dropdownlist id="CboPage" runat="server" Height="22" Font-Size="XX-Small" Width="201px"></asp:dropdownlist>&nbsp;
						<input id="BtnLookup" class="InputButtonBorder XXSmall" type="button" value="Go" name="BtnLookup" runat="server" /> 
						<input id="Btndecr" class="InputButtonBorder XXSmall" type="button" value="<" name="Btndecr" runat="server" /> 
						<input id="BtnIncr" class="InputButtonBorder XXSmall" type="button" value=">" name="BtnIncr" runat="server" />
					</td>
				</tr>
			</table>
			<%
				FillGrid()
			%>
			<input type="hidden" name='hdAwbNo' id='hdAwbNo'/>
			<input type="hidden" name='hdVesselID' id='hdVesselID'/>
		</form>
	</body>
</html>
