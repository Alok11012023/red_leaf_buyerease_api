<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.BuyerPoHelp" CodeFile="BuyerPoHelp.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrBuyerpohlp" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body style="margin:top=0 right=0 bottom=0 left=0">
    <div runat="server">
<script language="javascript">
		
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
function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
                   case 'PO' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=1&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
	function home()
		{
			window.close();
		}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
		<table cellspacing='0' cellpadding='0' width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="3">Buyer PO Help</td>
					<td noWrap align="right">
						<input id="btnClose" class="InputTopButton" onclick="javascript:home()" type="button" value="Exit" name="btnClose" />
					</td>
				</tr>
                    <%  If Not IsNothing(ItemTable) Then
                            If ItemTable.Rows.Count > 0 Then
                     %>					
				<tr>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom' >&nbsp;Customer</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>
			        <%Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & ItemTable.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & ItemTable.Rows(0).Item("Customer") & "</a>")%>
			        &nbsp;</td>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom'>&nbsp;Vendor</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>
			        <%Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & ItemTable.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & ItemTable.Rows(0).Item("Vendor") & "</a>")%>
			        &nbsp;</td>
    				</tr> 
                <%End If
                End If%>
				<tr>
					<td valign="middle" noWrap align="left" class=' BorderLeft BorderRight BorderBottom'>&nbsp;Buyer PO</td>
					<td valign="middle" noWrap align="left" class=' BorderBottom'>
						<asp:dropdownlist id="cboPoType" runat="server" Height="22" Width="139px" Font-Size="XX-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
                   </td>
					<td valign="middle" noWrap align="left" class=' BorderLeft BorderRight BorderBottom'>&nbsp;Status</td>
					<td valign="middle" noWrap align="left" class=' BorderRight BorderBottom'>
						<asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="139px" Font-Size="XX-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
                   </td>
				</tr>
				<tr>
					<td valign="middle" noWrap align="left" class=' BorderLeft BorderRight BorderBottom'>
					    <asp:label id="lblSerch" runat="server" Height="12px" Width="44px">&nbsp;Serach</asp:label>&nbsp;
					</td> 
					<td valign="middle" noWrap align="left" class='  BorderBottom'>
                        <input id="TxtSearch" type="text" size="11" name="TxtSearch" runat="server" />
                        <input id="Btngo" type="button" class='InputButtonBorder XXSmall' value="Go" name="Btngo" runat="server" />&nbsp;
                    </td> 
					<td valign="middle" noWrap align="left" colspan="2" class='BorderLeft BorderRight BorderBottom'>&nbsp;
						<%if cboPage.Items.Count > 1 then %>
						<asp:label id="Lblpageno" runat="server" Height="12px" Width="44px">Page No.</asp:label>&nbsp;
						<asp:dropdownlist id="Cbopage" runat="server" Height="22" Width="139px" Font-Size="XX-Small"></asp:dropdownlist>&nbsp;
						<input id="Btnlookup" class="InputButtonBorder XXSmall" type="button" value="Go" name="Btnlookup" runat="server" />
						<input id="Btndecr" class="InputButtonBorder XXSmall" type="button" value="<" name="Btndecr" runat="server" />&nbsp;
						<input id="BtnIncr" class="InputButtonBorder XXSmall" type="button" value=">" name="BtnIncr" runat="server" />
						<%end if%>
					</td>
				</tr>
			</table>
			<%
			    Dim strAnchorString, strParam As String
				dim intIncr as int16
			    Dim strValue, strValue2 As String
			    
			    Dim intLoop As Integer
				If Not IsNothing(ItemTable) then
			        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='1' borderColor='#466542'>")
			        Response.Write("<tr bgColor='silver' style='FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
			        Response.Write("<td valign=middle align=center>&nbsp;</td>")
			        Response.Write("<td valign=middle align=center colspan=2>Po Details</td>")
			        Response.Write("<td valign=middle align=center colspan=2>Buyer Details</td>")
			        Response.Write("<td valign=middle align=center colspan=2>Team Details</td>")
			        Response.Write("<td valign=middle align=center colspan=3>Term Details</td>")
			        Response.Write("<td valign=middle align=center colspan=3>Date Details</td>")
			        If blnCanEdit Then
			            Response.Write("<td valign=middle align=left>&nbsp;</td>")
			        End If
			        Response.Write("</tr>")
			        Response.Write("<tr bgColor='silver' style='small; COLOR: black; FONT-FAMILY: Verdana, Arial'>")
			        Response.Write("<td valign=middle align=center>&nbsp;</td>")
			        Response.Write("<td valign=middle align=center>IIPO No</td>")
			        Response.Write("<td valign=middle align=center>Receipt Date</td>")
			        Response.Write("<td valign=middle align=center>Po No</td>")
			        Response.Write("<td valign=middle align=center>Po Date</td>")
			        Response.Write("<td valign=middle align=center>Team</td>")
			        Response.Write("<td valign=middle align=center>MR</td>")
			        Response.Write("<td valign=middle align=center>Currency</td>")
			        Response.Write("<td valign=middle align=center>Price</td>")
			        Response.Write("<td valign=middle align=center>Ship To</td>")
			        Response.Write("<td valign=middle align=center>Delivery</td>")
			        Response.Write("<td valign=middle align=center>Confirm</td>")
			        Response.Write("<td valign=middle align=center>Ex-Factory</td>")
			        Response.Write("<tr'>")
					For intLoop = 0 To ItemTable.rows.count - 1
			            strParam = Trim(ItemTable.Rows(intLoop).Item("pROwID"))
			            strAnchorString = "javascript:selectme(" & Chr(34) & ItemTable.Rows(intLoop).Item("pROwID") & Chr(34) & "," & Chr(34) & strParam & Chr(34) & ")"
						Response.write("<tr>")

			            ' Icon
			            Response.Write("<td align='center' valign='top'>")
			            strValue = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
			            strValue2 = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
			            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
			            Response.Write("&nbsp;</td>")


			            ' IIPO No
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("IIPoNo")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Recipt Date
			            Response.Write("<td nowrap align=Left valign=top>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ReciptDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ReciptDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Buyer PONo
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("BuyerPoNo")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Recipt Date
			            Response.Write("<td nowrap align=Left valign=top>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("BuyerPoDt")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("BuyerPoDt"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")
						
			            ' Team
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("TeamDescr")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Team MR
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("MR")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Currency
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("CurrencyDescr")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Price
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("PriceTermDescr")) & "&nbsp;</a>")
			            Response.Write("</td>")

			            ' Ship Mode
			            Response.Write("<td align=Left valign=top>")
			            Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("ShipToDescr")) & "&nbsp;</a>")
			            Response.Write("</td>")
			            
			            ' Delivery Date
			            Response.Write("<td align=Left valign=top>&nbsp;")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("DeliveryDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("DeliveryDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Confirm Date
			            Response.Write("<td align=Left valign=top>&nbsp;")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ConfirmDate")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ConfirmDate"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Ex-Factory Date
			            Response.Write("<td align=Left valign=top>&nbsp;")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ExFactory")) Then
			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(ItemTable.Rows(intLoop).Item("ExFactory"), "MMM/d/yyyy") & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            Response.Write("</tr>")
						intIncr += 1							
					Next
			        Response.Write("<tr>")
			        Response.Write("<td nowrap colspan='13' align='left' class='BorderRight questions'>")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			   & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("</td>")
                    Response.Write("</tr>") 		
					Response.write("</Table>")
			%>
			<%Else%>
			<table width="100%" height="50%">
				<tr>
					<td align="center"><font style="FONT-WEIGHT: bold; FONT-SIZE: larger; COLOR: red; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: normal">No 
							Data found....</font>
					</td>
				</tr>
			</table>
			<%End if%>
		</form>
	</body>
</html>
