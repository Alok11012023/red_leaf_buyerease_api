<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ShortcutMenu" CodeFile="ShortcutMenu.aspx.vb" ValidateRequest="false" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrShortCutMenu" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
 </head>
	<body onload="pload()" style="margin: 0 0 0 0">
    
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<%
			    Response.Write("<tr class='GroupHead' height='22'>")
			    Response.Write("<td noWrap align='left' colspan='4'><a name='Top'>&nbsp;Shortcut Menu</a>&nbsp;</td>")
			    Response.Write("<td noWrap align='right'>&nbsp;")
			    If intOpenMode <> 1 Then
			        Response.Write("<input id='btnbck' name='btnbck' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' />&nbsp;")
			    End If
			    Response.Write("</td>")
			    Response.Write("</tr>")
			%>
			<%If lblErrorMsg.Visible Then%>
    		<tr>    
			    <td noWrap width='100%' align="left" colspan="5" class="">
				    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
			    </td>
			</tr>	
			<%End If %>
    		<tr>    
			    <td noWrap width='90%' align="left" colspan="4" class="questions">&nbsp;
			        <%
			            If Trim(strUserName) = "" Then
			                Response.Write("All users at:&nbsp;")
			                Response.Write("<span class='Bold'>" & Trim(CommonFxn.SystemValues.Item("CompanyName")) & "</span>")
			            Else
			                Response.Write(IIf(Trim(strContactTypeName) <> "", Trim(strContactTypeName), "User") & ":&nbsp;")
			                Response.Write("<span class='Bold'>" & Trim(strUserName) & "</span>")
			                If Trim(strContactName) <> "" Then Response.Write("&nbsp;(" & Trim(strContactName) & ")")
			            End If
			        %>
			    </td>
			    <td noWrap width='10%' align="right" class="">&nbsp;
				    <input type="submit" id="btnUpdate" name="btnUpdate" value="Update" class="InputButtonBorder XXSmall" runat="server" tabindex ='71' />
			    </td>
			</tr>	
			<%
			    Response.Write("<tr>")
			    Response.Write("<td width='45%' align='center' valign='top' class='silver questions SmallCaps Bold BorderLeft BorderTop BorderRight BorderBottom'>Menu</td>")
			    Response.Write("<td width='5%' valign='middle' align='center'>&nbsp;</td>")
			    Response.Write("<td width='45%' align='center' colspan='2' valign='top' class='silver questions SmallCaps Bold BorderLeft BorderTop BorderRight BorderBottom'>Shortcuts</td>")
			    Response.Write("<td width='5%' valign='middle' align='center'>&nbsp;</td>")
			    Response.Write("</tr>")

			    Response.Write("<tr>")
			    Response.Write("<td width='45%' valign='top' class='BorderLeft BorderTop BorderRight BorderBottom'>")
			    Response.Write("<div style='overflow-y: auto; height:500px'>")
			    Response.Write("<table id='ShortcutMenuAll_Table' name='ShortcutMenuAll_Table' cellSpacing='0' cellPadding='2' border='0' width='100%'></table>")
			    Response.Write("</div>")
			    Response.Write("</td>")
			    Response.Write("<td width='5%' valign='top' align='center'>")
			    Response.Write("<br />")
			    Response.Write("<input type='button' id='btnShortcutMenuAll_MoveOut' name='btnShortcutMenuAll_MoveOut' value='>' class='InputButtonBorder XXSmall' style='margin-bottom: 4px' onclick='ShortcutMenuAll_MoveOut(-1)' />")
			    Response.Write("<br />")
			    Response.Write("<input type='button' id='btnShortcutMenuSel_MoveOut' name='btnShortcutMenuSel_MoveOut' value='<' class='InputButtonBorder XXSmall' style='margin-bottom: 4px' onclick='ShortcutMenuSel_MoveOut(-1)' />")
			    Response.Write("</td>")
			    
			    Response.Write("<td width='45%' colspan='2' valign='top' class='BorderLeft BorderTop BorderRight BorderBottom'>")
			    Response.Write("<div style='overflow-y: auto; height:500px'>")
			    Response.Write("<table id='ShortcutMenuSel_Table' name='ShortcutMenuSel_Table' cellSpacing='0' cellPadding='2' border='0' width='100%'></table>")
			    Response.Write("</div>")
			    Response.Write("</td>")
			    
			    Response.Write("<td width='5%' valign='top' align='center'>")
			    Response.Write("<br />")
			    Response.Write("<input type='button' id='btnShortcutMenuSel_AddSeperator' name='btnShortcutMenuSel_AddSeperator' value='Seperator' class='InputButtonBorder XXSmall' onclick='ShortcutMenuSel_AddSeperator(-1)' />")
			    Response.Write("<br />")
			    Response.Write("<br />")
			    Response.Write("<input type='button' disabled id='btnShortcutMenuSel_Shuffle_Top' name='btnShortcutMenuSel_Shuffle_Top' onclick='ShortcutMenuSel_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
			    Response.Write("<span class='FourPX'><br /><br /></span>")
			    Response.Write("<input type='button' disabled id='btnShortcutMenuSel_Shuffle_Up' name='btnShortcutMenuSel_Shuffle_Up' onclick='ShortcutMenuSel_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
			    Response.Write("<span class='FourPX'><br /><br /></span>")
			    Response.Write("<input type='button' disabled id='btnShortcutMenuSel_Shuffle_Dn' name='btnShortcutMenuSel_Shuffle_Dn' onclick='ShortcutMenuSel_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='WIDTH:50px' />")
			    Response.Write("<span class='FourPX'><br /><br /></span>")
			    Response.Write("<input type='button' disabled id='btnShortcutMenuSel_Shuffle_Last' name='btnShortcutMenuSel_Shuffle_Last' onclick='ShortcutMenuSel_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='WIDTH:60px' />")
			    Response.Write("<span class='NinePX'><br /><br /></span>")
			    'Response.Write("<input type='button' disabled id='btnShortcutMenuSel_Shuffle_MoveTo' name='btnShortcutMenuSel_Shuffle_MoveTo' onclick='ShortcutMenuSel_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='WIDTH:60px' />")
			    Response.Write("</td>")
			    
			    Response.Write("</tr>")
            %>
            <%If btnLoadDefault.Visible Then%>
    		<tr>    
			    <td noWrap width='50%' colspan='2' align="left" colspan="4" class="questions">&nbsp;</td>
			    <td width='50%' colspan='3' valign='top' class=''>
				    <input type="submit" id="btnLoadDefault" name="btnLoadDefault" value='Load Default settings' class="InputButtonBorder XXSmall" runat='server' tabindex ='72' />
			    </td>
			</tr>	
			<%End If %>
       </table> 
		<input type="hidden" name="hdSaveDtl" id="hdSaveDtl" />
    </form>
</body>
</html>
