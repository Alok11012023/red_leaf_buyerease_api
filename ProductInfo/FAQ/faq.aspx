<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.FAQ" CodeFile="FAQ.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrfaq" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
</head>
	<body onload="pload()" leftMargin="0" topMargin="0" rightMargin="0"
		bottomMargin="0">
        <div>
        <script language="javascript">  
	function EditGenDef(jGenID)
		{
			<%
				if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
			%>
			window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenDetail.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=<%=Trim(strpRowID)%>&GenTypeID=05&OptionID=301085000&Privilege=0&CommunityID=&mode=0","_blank","toolbars=no, scrollbars, status=no, width=560, height=280");
			return;
		}

	function Close()
		{
			window.close(); 
		}

	function pload()
		{
            <%
	            If Not Page.IsPostBack Then
        	        Response.Write("   jsSetWindowPosition(560, 300, true);" & vbNewLine)
	            End If
            %>
		}
		</script>
        </div>
		<form id="Form1" method="post" runat="server">
			<TABLE cellSpacing="0" cellPadding="1" width="100%" border="0">
				<%

				Response.Write("<TR class='GroupHead' height='22'>")
				Response.Write("<td colspan=2>&nbsp;" & Trim(Dataset.Tables(0).Rows(0).Item("FAQGroup")) & "</td>")
				Response.Write("<td align='right' width='1%'>&nbsp;")
				If CommonFxn.User.LoggedIn And CommonFxn.User.ContactType < 1 Then
					Response.Write("<INPUT id='btnEdit' class='InputTopButton' onclick='javascript:EditGenDef(" & Chr(34) & "095" & Chr(34) & ")' type='button' value='Edit' style='width: 60px; height: 20px' name='btnEdit'>&nbsp;")
				End If
				Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' style='width: 60px; height: 20px' name='btnClose'>")
				Response.Write("&nbsp;</td>")
				Response.Write("</TR>")

				' FAQ Question
				Response.Write("<tr>")
				Response.Write("<td colspan=3 class='BorderLeft BorderRight BorderBottom AncHomePage'>")
				Response.Write("&nbsp;" & Trim(Dataset.Tables(0).Rows(0).Item("FAQQuestion")) & "")
				Response.Write("</td>")
				Response.Write("</tr>")

				' Comment Description
				Response.Write("<tr>")
				Response.Write("<td width='1%' class='BorderLeft BorderPageBottom'>&nbsp;</td>")
				Response.Write("<td colspan='2' class='BorderRight BorderPageBottom'>")
				Response.Write("<textarea id='txtFAQAnswer' class='InputNoBorder XXSmall' name='txtFAQAnswer' style='Text-Align: Justify; WIDTH: 100%; HEIGHT: 180px' readonly>" & Trim(Dataset.Tables(0).Rows(0).Item("FAQAnswer")) & "</textarea>")
				Response.Write("</td>")
				Response.Write("</tr>")
					
				%>
			</TABLE>
		</form>
	</body>
</HTML>
