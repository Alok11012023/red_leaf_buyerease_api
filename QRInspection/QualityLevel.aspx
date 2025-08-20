<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityLevel" CodeFile="QualityLevel.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQualityLevel" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" leftmargin="0" rightmargin="0" topmargin="0">
    <div runat="server">
    <script type="text/javascript" language="javascript">  

    function EditGenDef(jGenID)
			{
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000");
				return;
			}			
			
	function ValidateQualityLevel()
		{
		    if(IsBlank(document.Form1.txtQLevel.value) )
		        {
			        alert('Please specify Quality Level!');
			        document.Form1.txtQLevel.focus();
			        return false;
		        }
			return true;
	    }						    

	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
			if(window.opener == null) document.Form1.btnbck.value = 'Home'
				else document.Form1.btnbck.value = 'Exit';

				if(<%=intSaveSuccess%> == 1  && window.opener != null && window.opener.document.Form1 != null)
					{
						if(window.opener.document.Form1.hdQLRowID != null)
								window.opener.document.Form1.hdQLRowID.value = "<%=strpRowID%>";
						
						if(window.opener.document.Form1.btnPageGo != null)
								{
									window.opener.document.Form1.btnPageGo.click();
								}
							else
								{
									if(window.opener.document.Form1.btnSearchGo != null)
										{
											window.opener.document.Form1.btnSearchGo.click();
										}
								}
					}
				
				if(<%=intSaveSuccess%> == 7) window.close();

				document.Form1.txtQLevel.focus();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(300, 580, true);" & vbNewLine)
	                End If
                %>
		}	
    </script>
    </div>
		<form id="Form1" method="post" runat="server">
            <table cellspacing="0" cellpadding="2" width="100%" border="0">
                <tr class="GroupHead" height="22">
                    <td noWrap width='90%' align="left" colspan='5'><a name="Top">&nbsp;Quality Level</a>&nbsp;</td>
                    <td noWrap width='10%' align="right">
                        <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:Back()" type="button" value="Exit" TabIndex='76' />&nbsp;
                    </td>
                </tr>
                <%If lblErrorMsg.Visible Then %>
                    <tr>    
                        <td noWrap align="left" colspan="6" class="BorderBottom">
                            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
                        </td>
                    </tr>
                <%End If %>
                <tr>
                    <td noWrap class="BorderLeft BorderRight" width='90%' colspan="5">
                        <%Response.Write("<input id='txtQLevel' name='txtQLevel' type='text' style='width:100%' maxlength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("QualityLevel")), "'", "&#39;") & "' " & Iif(intMode>0,""," readOnly ") & " class='InputNoBorder Bold' TabIndex='1'>")%>
                    </td>
                    <td noWrap width='10%' align="right">
                        <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex ='71' />&nbsp;
                    </td>
                </tr>
            </table> 
            <%
                Dim intLoop As Integer
                ''-------------Heading -------------------------------------
                Response.Write("<TABLE cellSpacing='0' cellPadding='3' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td class='silver BorderLeft AncHomePage XXSmall'>&nbsp;</td>")
                Response.Write("<td class='silver BorderLeftWhite AncHomePage'>")
                Response.Write("<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "320" & Chr(34) & ")'>Sample<br />Size Code†</a>")
                Response.Write("</td>")
                Response.Write("<td align='right' class='silver BorderLeftWhite questions Bold XXSmall'>Sample<br />Size</td>")
                Response.Write("<td align='right' class='silver BorderLeftWhite questions Bold XXSmall'>Defects<br />Allowed</td>")
                Response.Write("</tr>")

                For intLoop = 0 To dtDtl.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td class='BorderLeft BorderBottom' align=right class='AncHomePage XXSmall'>" & (intLoop+1) & ".&nbsp;</td>")
                    Response.Write("<td class='BorderLeft BorderBottom'>")
                    Response.Write("<input type='text' id='txtSampleCodeDescr' name='txtSampleCodeDescr' value='" & dtDtl.Rows(intLoop).Item("MainDescr") & "' class='InputNoBorder' style='width:100%' readonly />")
                    Response.Write("<input type='hidden' id='hdSampleCode' name='hdSampleCode' value ='" & dtDtl.Rows(intLoop).Item("SampleCode") & "' />")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderLeft BorderBottom' align=right class='AncHomePage XXSmall'>")
                    Response.Write("<input type='text' name='txtSampleSize' id='txtSampleSize' value='" & Format(dtDtl.Rows(intLoop).Item("SampleSize"),"##,##0") & "' class='InputNoBorder' style='Width:100%; text-align:right' readonly />")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderLeft BorderRight BorderBottom'  align=right class='AncHomePage XXSmall'>")
                    Response.Write("<input type='text' id='txtAccepted' name='txtAccepted' value ='" & dtDtl.Rows(intLoop).Item("Accepted") & "' maxlength=8 class='InputNoBorder' style='Width:100%;text-align:right' " & Iif(intMode>0," onblur='checkInteger(this,0)' "," readOnly ") & " />")
                    Response.Write("<input type='hidden' name='hdDtlRowID' id='hdDtlRowID' value = '" & dtDtl.Rows(intLoop).Item("pRowID") & "'/> ")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
                Response.Write("<tr><td colspan='4' class='FourPx'>&nbsp;</td></tr></table>")
            %>
		   	<table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr>
					<td class="BorderPageBottom silver XXSmall Italic" colspan=2 height="20"><%=strAuditLog%>&nbsp;</td>
				</tr>
			</table>	
            <input type="hidden" id="hdQLRowID" name="hdQLRowID" value='<%=strpRowID%>' />
    </form>
</body>
</html>
