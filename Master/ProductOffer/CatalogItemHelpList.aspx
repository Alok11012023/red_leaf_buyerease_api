<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CatalogItemHelpList" CodeFile="CatalogItemHelpList.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCatalogItemHelpList" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		function selectme(pRowID,param) 
			{
				<%
					response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					response.write("{" & vbnewline)
					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=strTrans(param,'_',' ');" & vbnewline)
					response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=pRowID;" & vbnewline)
					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".focus();" & vbnewline)
					response.write("}" & vbnewline)
				%>
				window.close();
			}
		function checkAll()
			{
				var I ;		
				if (document.Form1.chkname.length == undefined)
					{
						document.Form1.chkname.checked = document.Form1.chkAll.checked;
					}
				else 
					{
						for (I=0;I<document.Form1.chkname.length;I++)
							{
								document.Form1.chkname(I).checked = document.Form1.chkAll.checked;
							}
					}	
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
					<td align="left" colspan="2">&nbsp;<%=Iif(Trim(strItemDescr)="","Item",strItemDescr)%>&nbsp;Master
					</td>
					<td align="right" colspan="3">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:Close()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
				<tr height='28'>
					<td nowrap>Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
							<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td noWrap align="left"><%=Iif(CboPage.visible,"Page","")%>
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
			<input type="hidden" name='hdItemRowID' id='hdItemRowID'/>
		</form>
	</body>
</html>
