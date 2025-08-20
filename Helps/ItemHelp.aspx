<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ItemHelp1" CodeFile="ItemHelp.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//Dtd XHTML 1.0 transitional//EN" "http://www.w3.org/tr/xhtml1/Dtd/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrMadeupHelpList" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
	<div runat="server">
	<script type ="text/javascript" language="javascript">
	//----------Global Variable Intialization for C1 Wondow Object ------
    _gsC1Win = '<%=c1WinControl.ClientID%>';
    //------------------------------------------------------------------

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

    function pload(){
            InitJS('ItemHelp', null, '<%=CommonFxn.Projectdetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		}
     </script>
    </div>
    <form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smMadeupHelpList" runat="server"></asp:ScriptManager>
        <input type="hidden" name="genid" id="genid" />
		<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" style="height:22">
					<td nowrap align="left" colspan="2">Select Item</td>
					<td nowrap align="right">
                        <input type="submit" runat="server" id="btnPageReload" name="btnPageReload" value="Refresh" class="InputTopButton" />
						<input id="btnClose" class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="btnClose" />
					</td>
				</tr>
				<tr>
					<td valign="middle" noWrap align="left">&nbsp;Search&nbsp;
						<select id="cbosearch" name="cbosearch" style="WIDTH: 102px; HEIGHT: 19px; color:black">
							<option value='0' <%=iif(intsearch=0," Selected ","")%>>Start with</option>
							<option value='1' <%=iif(intsearch=1," Selected ","")%>>Contains</option>
							<option value='2' <%=iif(intsearch=2," Selected ","")%>>Does not Contains</option>
						</select>&nbsp;
						<input id="TxtSearch" type="text" size="11" name="TxtSearch" runat="server" />
						<input id="Btngo" type="button" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" value="Go" name="Btngo" runat="server" />&nbsp;
					</td>
					<td valign="middle" nowrap align="right" colspan="2">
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
					    &nbsp;
					</td>
				</tr>
			</table>
			<%
			    Dim strAnchorString, strParam As String
			    Dim intLoop, intStartRow As Integer
			    If Not IsNothing(ItemTable) Then
			        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			        Response.Write("<tr>")
			        Response.Write("<td width='10%' nowrap class='BorderRightWhite silver questext2 Bold XXSmall' valign='middle' align='center'>Code</td>")
			        Response.Write("<td width='30%' nowrap class='BorderRightWhite silver questext2 Bold XXSmall' valign='middle' align='center'>Category</td>")
			        Response.Write("<td width='30%' nowrap class='BorderRightWhite silver questext2 Bold XXSmall' valign='middle' align='center'>Sub-Category</td>")
			        Response.Write("<td width='30%' nowrap class='silver questext2 Bold XXSmall' valign='middle' align='center'>Product</td>")
			        Response.Write("</tr>")

			        intStartRow = (intSelectedPage * intPageSize)
			        For intLoop = intStartRow To ItemTable.Rows.Count - 1
			            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			            strParam = Trim(FrontObject.removeZeros(ItemTable.Rows(intLoop).Item("ItemNo"), 2)) _
			                        & "|" & Replace(Replace(Replace(ItemTable.Rows(intLoop).Item("Category"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
			                        & "|" & Replace(Replace(Replace(ItemTable.Rows(intLoop).Item("SubCategory"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
			                        & "|" & Replace(Replace(Replace(ItemTable.Rows(intLoop).Item("Product"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;")
			            strAnchorString = "javascript:selectme(" & Chr(34) & ItemTable.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & strParam & Chr(34) & ")"
			            Response.Write("<tr>")

			            ' Item Code
			            Response.Write("<td width='10%' align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>")
			            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & FrontObject.removeZeros(ItemTable.Rows(intLoop).Item("ItemNo"), 2) & "</a>")
			            Response.Write("&nbsp;</td>")

			            ' Category
			            Response.Write("<td width='30%' align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("Category")) & "</a>")
			            Response.Write("&nbsp;</td>")

			            ' Sub-Category
			            Response.Write("<td width='30%' align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("SubCategory")) & "</a>")
			            Response.Write("&nbsp;</td>")

			            ' Product
			            Response.Write("<td width='30%' align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("Product")) & "</a>")
			            Response.Write("&nbsp;</td>")

			            Response.Write("</tr>")
			        Next
			        Response.Write("</table>")
			%>
		
			<%Else%>
			    <table width="100%" style="height:50%">
				    <tr>
					    <td align="center" class='ErrorMessage'>No Data found....</td>
				    </tr>
			    </table>
			<%End if%>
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
