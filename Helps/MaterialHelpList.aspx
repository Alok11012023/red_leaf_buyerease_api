<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MaterialHelpList" CodeFile="MaterialHelpList.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//Dtd XHTML 1.0 transitional//EN" "http://www.w3.org/tr/xhtml1/Dtd/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrMaterialHelpList" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <div id="Div1" runat="server">
            <script type ="text/javascript" language="javascript">

                function jsReplaceText(sVal) {
                    if (sVal == null || sVal == undefined || IsBlank(sVal)) return '';
                    sRtnVal = strTrans(strTrans(strTrans(sVal, "<%=Chr(253)%>", "'"), "<%=Chr(254)%>", " "), "<%=Chr(252)%>", '<%=Chr(34)%>');
                    return sRtnVal;
                }

            </script>
        </div> 
		<form id="Form1" method="post" runat="server">
          <asp:ScriptManager ID = "smMadeupHelpList" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" >
					<td align="left">
						<font style="FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial">
							<%=strItemDescr%>
						</font>
					</td>
					<td align="right">
					<%if blnCanAdd then %>
						<input id="btnAdd" class='InputTopButton' onclick="javascript:AddMat()" type="button" value="Add" name="btnAdd"/>
					<%end if%>	
						<input id="btnClose" class='InputTopButton' onclick="javascript:jsCloseME()" type="button" value="Close" name="btnClose"/>
					</td>
				</tr>
				
				<tr>
					<td valign="middle" noWrap align="left">
						<asp:DropDownList id="CboCatg" runat="server" Height="19px" Width="120px" Font-Size="x-small" AutoPostBack=true></asp:DropDownList>
						&nbsp;&nbsp;&nbsp;Search:&nbsp;
						<input id="txtSearch" class="InputText" type="text" name="txtsearch" runat="server" />
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" runat="server" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" />
					</td>
					<td noWrap align="right">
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
				Dim strAnchorString as string 
			    Dim intStartRow, intLoop, intloop1 As Integer
			    If Not IsNothing(DtCategory) And Not IsNothing(DtDetails) Then
			        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='1'>")
			        Response.Write("<tr bgColor='silver' style='FONT-Weight: Bold; FONT-SIZE: xx-small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
			        If intMode < 1 Then
			            Response.Write("<td valign=middle align=center>Item No.</td>")
			        End If
			        'Load Level Column From Category
			        For intLoop = 1 To 50
			            If Len(Trim(DtCategory.Rows(0).Item("Level" & intLoop))) > 0 Then
			                If DtCategory.Rows(0).Item("Group" & intLoop) > 0 _
			            Or intMode < 1 Then
			                    Response.Write("<td align=Left valign=middle>" & DtCategory.Rows(0).Item("Level" & intLoop) & "")
			                    Response.Write("</td>")
			                End If
			            End If
			        Next
			        Response.Write("</tr>")
			       
			        intStartRow = (intSelectedPage * intPageSize)
			        For intLoop = intStartRow To DtDetails.Rows.Count - 1
			            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			            strAnchorString = Chr(34) & Replace(Replace(Replace(DtDetails.Rows(intLoop).Item("ItemParticular"), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & ", " _
			                & Chr(34) & Replace(Replace(Replace(DtDetails.Rows(intLoop).Item("ItemRowID"), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & ", " _
			                & Chr(34) & Replace(Replace(Replace(DtDetails.Rows(intLoop).Item("CategoryID"), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & " "

			            Response.Write("<tr>")
			            If intMode < 1 Then
			                Response.Write("<td align=left valign=top>")
			                Response.Write("<a class='AncHomePage' class='BorderLeft BorderRight BorderBottom' href='javascript:selectme(" & strAnchorString & ")'>" & Left(DtDetails.Rows(intLoop).Item("ItemNo"), 2) & Format(Val(Mid(DtDetails.Rows(intLoop).Item("ItemNo"), 3)), "#") & "&nbsp;</a>")
			                Response.Write("</td>")
			            End If
			            For intloop1 = 1 To 50
			                If Len(Trim(DtCategory.Rows(0).Item("Level" & intloop1))) > 0 Then
			                    If DtCategory.Rows(0).Item("Group" & intloop1) > 0 _
			                        Or intMode < 1 Then
			                        Response.Write("<td align=left valign=top>")
			                        Response.Write("<a class='AncHomePage' class='BorderLeft BorderRight BorderBottom' href='javascript:selectme(" & strAnchorString & ")'>" & DtDetails.Rows(intLoop).Item("Level" & intloop1) & "&nbsp;</a>")
			                        Response.Write("</td>")
			                    End If
			                End If
			            Next
			            If blnCanEdit Then
			                Response.Write("<td align=left valign=top><a style='FONT-SIZE: x-small; FONT-FAMILY: Verdana,Arial ' href=javascript:Editme('" & DtDetails.Rows(intLoop).Item("pRowid") & "')>Edit&nbsp;</A></td>")
			            End If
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
