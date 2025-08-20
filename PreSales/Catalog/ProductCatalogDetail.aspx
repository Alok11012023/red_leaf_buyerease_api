<%@ Page Language="VB" AutoEventWireup="false" CodeFile="ProductCatalogDetail.aspx.vb" Inherits="BuyerEaseBH.ProductCatalogDetail" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrItemMst" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
            <%
                Dim strValue As String

                ' === Style Header ==================================================================================
                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                ' --- Form Title --------------------------------------------------
			    Response.Write("<tr class='GroupHead' height='22'>")
                Response.Write("<td nowrap colspan='4' align='left'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ProdDescr")) & " &nbsp;Details")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write(" - " & Trim(dtHdr.Rows(0).Item("ItemNo")) & " &nbsp;</td>")
                Else
                    Response.Write(" - " & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & " &nbsp;</td>")
                End If
                Response.Write("<td nowrap align='right'>")
                Response.Write("<input id='btnbck' name='btnbck' class='inputTopButton' onclick='javascript:Back()' type='button' value='Exit' TabIndex='76' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------------------

                ' --- Image, Item Code & Visibility -------------------------------
                Response.Write("<tr>")
                Response.Write("<td rowspan='6' width='30%' align='center' valign='center' class='BorderRight'>")
                If Trim(strImageFileName) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                           & "Images\" & Trim(dtHdr.Rows(0).Item("ImageName"))
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                           "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                           "&Width=250&Height=225"
                    Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Code &nbsp;</td>")
                Response.Write("<td noWrap width='24%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write("" & Trim(dtHdr.Rows(0).Item("ItemNo")) & "")
                Else
                    Response.Write("" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & "")
                End If
                Response.Write("</td>")
                
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Visibility &nbsp;</td>")
                Response.Write("<td noWrap width='42%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & IIf(dtHdr.Rows(0).Item("ItemShow") = 2, "B2C - Public", IIf(dtHdr.Rows(0).Item("ItemShow") = 1, "B2B - Private", "Hide")) & "")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' --------------------------------------------------------
                
                '------------ Description --------------------------------
                Response.Write("<tr>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Description &nbsp;</td>")
                Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<textarea id='txtStyleDescr' name='txtStyleDescr' rows='4' class='inputNoBorder' style='width:100%' readOnly >" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' ----------------------------------------------------------
                
                ' --- Product &  Category ----------------------------------
                Response.Write("<tr>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Product &nbsp;</td>")
                Response.Write("<td noWrap width='24%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("ProdDescr")) & "")
                Response.Write("</td>")

                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Category &nbsp;</td>")
                Response.Write("<td noWrap width='42%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("CatgDescr")) & "")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -------------------------------------------------------

                ' --- Base Material & Product Sub Category --------------
                Response.Write("<tr>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Base Material &nbsp;</td>")
                Response.Write("<td noWrap width='24%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Replace(dtHdr.Rows(0).Item("BaseMatDescr"), "'", "&#39;") & "")
                Response.Write("</td>")
		     
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Sub Category &nbsp;</td>")
                Response.Write("<td noWrap width='42%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("SubCatgDescr")) & "")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------

                ' --- Composition & Unit-------------------------------
                Response.Write("<tr>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Composition &nbsp;</td>")
                Response.Write("<td noWrap width='24%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write(" " & Replace(dtHdr.Rows(0).Item("ComposDescr"), "'", "&#39;") & "")
                Response.Write("</td>")

                Response.Write("<td noWrap width='2%'  align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questions'> Unit &nbsp;</td>")
                Response.Write("<td noWrap width='42%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write(" " & dtHdr.Rows(0).Item("UnitDescr") & "")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------------------               
     
                ' --- CBM & Weight ------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questions'> CBM &nbsp;</td>")
                Response.Write("<td noWrap width='24%'  align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("CBM"), "##0.####") & "")
                Response.Write("</td>")

                Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderBottom questions'> Weight &nbsp;</td>")
                Response.Write("<td noWrap width='42%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("Weight"), "##0.##") & "&nbsp;" & IIf(dtHdr.Rows(0).Item("weightunit") = 0, " Kgs", " Lbs") & " ")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='5' class='BorderTop'> &nbsp; </td>")
                Response.Write("</tr>")
                '------------------------------------------------------------------
                Response.Write("</table>")
                '===================================================================================================
                       
                DisplayCatalogueSetting()
                ' === Footer ========================================================================================
                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td  class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                ' ===================================================================================================
	        %>
	    <% If lblErrorMsg.Visible Then %>
            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
	    <% End If %>
    </form>
  </body>
</html>
