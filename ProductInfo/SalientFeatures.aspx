<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SalientFeatures" CodeFile="SalientFeatures.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSalientFeatures" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<link href="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Styles.css"%>" rel="stylesheet" type="text/css">
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <div runat="server">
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
						window.location = "HowToJoin.aspx";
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
	<body onload="pload()" leftMargin="10" topMargin="10" rightMargin="0" bottomMargin="0">
		<form id="Form1" method="post" runat="server">
			<%


				Response.Write("<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>")
				
			    Response.Write("<tr height='20'>")
			    Response.Write("<td colspan='6' align='left' valign='middle' class='silver AncHomePage BorderBlackTop BorderBlackLeft BorderBlackRight'>")
			    Response.Write("&nbsp;" & strPageName & "</td>")
			    Response.Write("</tr>")
			    

			    Response.Write("<tr height='20'>")
			    Response.Write("<td width='1%' align='left' valign='middle' class='BorderBlackLeft AncHomePage'>&nbsp;&nbsp;</td>")
			    Response.Write("<td colspan='4' align='left' valign='middle' class='AncHomePage'>")
			    Response.Write("Once implemented BuyerEase brings tremendous tangible as well as intangible benefits for your organization.")
			    Response.Write("</td>")
			    Response.Write("<td width='1%' align='right' valign='Top' class='BorderBlackRight FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")

			    Dim iRem, intLoop As Integer
			    Dim strValue, strValue1, strValue2 As String
			    strValue = "" : strValue1 = "<UL align='left'>" : strValue2 = "<UL align='left'>"
			    For intLoop = 0 To dtDtl.Rows.Count - 1
			        System.Math.DivRem(intLoop, 2, iRem)
			        If iRem = 0 Then
			            strValue1 &= "<LI>" & dtDtl.Rows(intLoop).Item("FAQQuestion") & "</LI>"
			        Else
			            strValue2 &= "<LI>" & dtDtl.Rows(intLoop).Item("FAQQuestion") & "</LI>"
			        End If
			    Next
			    strValue1 &= "</UL>" : strValue2 &= "</UL>"
			    
			    Response.Write("<tr>")
			    Response.Write("<td width='1%' align='right' valign='Top' class='BorderBlackLeft FourPX'>&nbsp;</td>")
			    Response.Write("<td width='48%' align='left' valign='top' class='questions'>" & strValue1 & "</td>")
			    Response.Write("<td width='1%' align='left' valign='top' class='GroupBorderRight FourPX'>&nbsp;</td>")
			    Response.Write("<td width='1%' align='left' valign='top' class='FourPX'>&nbsp;</td>")
			    Response.Write("<td width='48%' align='left' valign='top' class='questions'>" & strValue2 & "&nbsp;</td>")
			    Response.Write("<td width='1%' align='right' valign='Top' class='BorderBlackRight FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td colspan='6' align='right' valign='Top' class='BorderBlackLeft BorderBlackRight BorderBlackBottom FourPX'>&nbsp;</td>")
			    Response.Write("</tr>")

			    ' End of Question List, Put a Gap
			    Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
					
			    'If intPageType = 44 Then
			    '    Response.Write("<tr><td colspan='6' align=center>")
			    '    Response.Write("<INPUT name='btnJoinNow' id='btnJoinNow' class='InputButtonBorder' type='button' value='Register Now' style='width:100px' onclick='SetBody(45)'>")
			    '    Response.Write("</td></tr>")
			    'End If
			    Response.Write("</TABLE>")

				
			%>
		</form>
	</body>
</HTML>
