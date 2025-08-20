<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.FAQs" CodeFile="FAQs.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrfaqs" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
         <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
	</head>
	<body onload="pload()" leftMargin="10" topMargin="10" rightMargin="0" bottomMargin="0">
    <div>
    <script language="javascript">  

	function EditGenDef(jGenID)
		{
			<%
				if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
			%>
			window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=560, height=480");
			return;
		}

	function OpenFAQ(pRowID)
		{
			var winobj;
			winobj = window.open("FAQ.aspx?OptionID=<%=strOptionID%>&pRowID="+pRowID,"_blank","tollbars=no, status=yes, scroll=no");
			winobj.focus();
		}		

	function OpenDownload(jFile)
		{
			var winobj;
			winobj = window.open(jFile);
			winobj.focus();
		}		

		function SetBody(jForm)
			{
				switch (jForm) {
					case 45:				// How to Join
						window.location = "../HowToJoin.aspx";
						break;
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
			<TABLE cellSpacing="0" cellPadding="0" width="100%" border="0">
				<%if intOpenMode <> 1 then %>
					<TR class='GroupHead' height='20'>
						<td colspan="5">&nbsp;<%=strPageName%></td>
						<td align="right" width="1%">
								<INPUT id="btnClose" class="InputTopButton" onclick="javascript:Close()" type="button" value="Exit" name="btnClose">&nbsp;
						</td>
					</TR>
				<%End if %>
				<%if intPageType = 51 Or intPageType = 52 then %>
				<tr>
					<TD valign="middle" noWrap align="left" width="1%">
						&nbsp;Search&nbsp;
					</TD>
					<TD valign="middle" noWrap align="left" colspan="4">
						<INPUT id="txtSearch" class="InputText" style="WIDTH: 200px; HEIGHT: 22px" type="text" name="txtSearch" runat="server">
						<INPUT id="btnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 22px" type="submit" value="Go" name="btnSearchGo" runat="server">
					</TD>
					<TD valign="middle" noWrap align="right">
						<%
						    If CommonFxn.User.LoggedIn And CommonFxn.User.ContactType < 1 Then
						        Response.Write("<INPUT id='btnEdit' class='InputButtonBorder XXSmall' onclick='javascript:EditGenDef(" & Chr(34) & IIf(intPageType = 52, "265", "095") & Chr(34) & ")' type='button' value='Edit' style='width: 60px; height: 20px' name='btnEdit'>&nbsp;")
						    End If
						%>
					</TD>
				</tr>
			    <tr><td colspan=2 class='FourPX'>&nbsp;</td></tr>
				<%End if %>
			</TABLE>
			<%

				Dim intLoop,intSrNo as integer
				Dim strFAQGroup, strValue, strValue1 as String

				Response.Write("<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>")
						''<table width="100%" border="0" align="left" cellpadding="2" cellspacing="0" class="black_border">
				
				While intLoop < dtDtl.rows.count
					strFAQGroup = dtDtl.rows(intLoop).Item("FAQGroup")
					
					' Group
					Response.Write("<tr height='20'>")
					Response.Write("<td colspan='2' align='left' valign='middle' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>")
			        If CommonFxn.User.LoggedIn And CommonFxn.User.ContactType < 1 And InStr("__51__52__", intPageType) > 0 Then
			            Response.Write("<A class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & IIf(intPageType = 52, "260", "090") & Chr(34) & ")'>")
			            Response.Write(strFAQGroup & "</A>")
			        Else
			            Response.Write(strFAQGroup)
			        End If
					Response.Write("</td>")
					Response.Write("</tr>")
					
					if intPageType = 44 then					' Group Description
						Response.Write("<tr height='20'>")
						Response.Write("<td width='1%' align='right' valign='middle' class='BorderBlackLeft AncHomePage'>&nbsp;</td>")
						Response.Write("<td colspan='1' align='left' valign='middle' class='BorderBlackRight AncHomePage'>")
						Response.Write("Once implemented BuyerEase brings tremendous tangible as well as intangible benefits for your organization.")
						Response.Write("</td>")
						Response.Write("</tr>")
					End If
					
					intSrNo = 0

					Do While intLoop < dtDtl.rows.count
						If strFAQGroup <> dtDtl.rows(intLoop).Item("FAQGroup") Then Exit Do

						If intPageType <> 52 Or Trim(dtDtl.Rows(intLoop).Item("ImageName")) <> "" Then
							intSrNo += 1
							Response.Write("<tr>")
							Response.Write("<td width='1%' align='right' valign='Top' class='BorderBlackLeft questions'>&nbsp;" & Format(intSrNo,"0") & ")&nbsp;</td>")
							Response.Write("<td width='99%' align='left' valign='middle' class='BorderBlackRight'>")
							If intPageType = 51 then		' 51 - FAQs
								Response.Write("<A class='questions' href='javascript:OpenFAQ(" & Chr(34) & dtDtl.rows(intLoop).Item("pRowID") & Chr(34) & ")'>" & dtDtl.rows(intLoop).Item("FAQQuestion") & "</a>")
							Else If intPageType = 52 then	' 52 - Downloads
								If Trim(dtDtl.Rows(intLoop).Item("FileIcon")) <> "" Then
									strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtDtl.Rows(intLoop).Item("FileIcon"))
								Else
									strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif"
								End If
								strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtDtl.Rows(intLoop).Item("ImageName"))
			                    Response.Write("<IMG style='CURSOR: pointer' alt='" & UCase(Trim(dtDtl.Rows(intLoop).Item("ImageExtn"))) & " document' src='" & strValue & "' onclick='OpenDownload(" & Chr(34) & strValue1 & Chr(34) & ")'>")
								Response.Write("&nbsp;<A class='questions' href='javascript:OpenDownload(" & Chr(34) & strValue1 & Chr(34) & ")'>" & dtDtl.rows(intLoop).Item("FAQQuestion") & "</a>")
							Else							' 43 - Technical Features; 44 - Why to Join
								Response.Write("<span class='questions'>" & dtDtl.rows(intLoop).Item("FAQQuestion") & "</span>")
							End If
							Response.Write("&nbsp;</td>")
							Response.Write("</tr>")
						End If

						intLoop += 1
					Loop

					' End of Question List, Put a Gap
			        Response.Write("<tr><td colspan=2 class='BorderBlackTop FourPX'>&nbsp;</td></tr>")
				End While
					
				Response.Write("</TABLE>")

				If False And intPageType = 44 then
					Response.Write("<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>")
			        Response.Write("<tr><td colspan=2>&nbsp;</td></tr>")
			        Response.Write("<tr><td colspan=2 align=center>")
			        Response.Write("<INPUT name='btnJoinNow' id='btnJoinNow' class='InputButtonBorder' type='button' value='Join Now' style='width:72px' onclick='SetBody(45)'>")
			        Response.Write("</td></tr>")
					Response.Write("</TABLE>")
				End If
				
			%>
		</form>
	</body>
</HTML>
