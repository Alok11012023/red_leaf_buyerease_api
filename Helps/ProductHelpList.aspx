<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductHelpList" CodeFile="ProductHelpList.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrTestReportList" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     	<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID = "smScript" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" >
					<td align="left" colspan='2' >
						<font style="FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial">Product</font>
					</td>
					<td align="right">
						<input id="btnClose" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Close" name="btnClose"/>
					</td>
				</tr>
				<tr>
					<td valign="middle" noWrap align="left">
						&nbsp;&nbsp;&nbsp;Search:&nbsp;
						<input id="txtSearch" class="InputText" type="text" name="txtsearch" runat="server" />
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" runat="server" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" />
					</td>
                    <td colspan="2">
                           <%
                            Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                            If intTotalPages > 1 And intSelectedPage > 0 Then
                                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If
                            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If

                            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						    %>  
                            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
					        &nbsp; 
					</td>
				</tr>
			</table>
			<%
				Dim intStartRow, intIncr, intLoop As Integer
			    If Not IsNothing(DtDetails) Then
			         Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='1'>")
				        Response.Write("<tr bgColor='silver' style='FONT-Weight: Bold; FONT-SIZE: xx-small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
					        Response.Write("<td valign=middle align=center>Product</td>")
					        Response.Write("</tr>")
					        intStartRow = (intSelectedPage * intPageSize)
					        For intLoop = intStartRow To DtDetails.Rows.Count - 1
					            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			            
					            Response.Write("<tr>")
					            Response.Write("<td align=left valign=top>")
					            Response.Write("<a class='AncHomePage' class='BorderLeft BorderRight BorderBottom' href='javascript:selectme(" & Chr(34) & Trim(DtDetails.Rows(intLoop).Item("ProdID")) & Chr(34) & ")'>" & Trim(DtDetails.Rows(intLoop).Item("Product")) & "&nbsp;</a>")
					            Response.Write("</td>")
					            If intIncr = intPageSize Then Exit For
					            Response.Write("</tr>")
					        Next
			         Response.Write("</table>")%>
			<%Else%>
			<table width="100%" height="50%">
				<tr><td align="center"><font style="FONT-WEIGHT: bold; FONT-SIZE: larger; COLOR: red; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: normal">No Data found....</font></td></tr>
			</table>
			<%End if%>
			<input type="hidden" id="hdCatgRowID" name="hdCatgRowID"/>

               <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->
		</form>
	</body>
</html>
