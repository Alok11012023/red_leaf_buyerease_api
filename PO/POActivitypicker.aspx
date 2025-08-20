<%@ Page Language="VB" AutoEventWireup="false" CodeFile="POActivitypicker.aspx.vb" Inherits="BuyerEaseBH.POActivitypicker" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOActivityPicker" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
  <body onload="pload()" style="margin : 0 0 0 0 ">
  
	   <form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class='GroupHead' height="22">
					<td nowrap align=left colspan=4>&nbsp;
						<%	
							Response.Write("<a id='Top'>" & Trim(strStatDescr) & "</a>")
						%>&nbsp;
					</td>
					<td nowrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()"/>&nbsp;
					</td>
				</tr>

				<tr>
					<td colspan="4" valign="top" class="BorderLeft BorderBottom">
						<table name="POActivityPicker_Table" id="POActivityPicker_Table" width="100%" cellpadding="2" cellspacing="0" border="0" bordercolor="silver"></table>
					</td>
					<td width="1%" nowrap valign="Top" align="center" class="BorderLeft BorderRight BorderBottom">
                       
                       <%
                           Response.Write("<span class='FourPX'><br /><br /></span>")
                           Response.Write("<input type='button' disabled id='btnPOActivityPicker_Shuffle_Top' name='btnPOActivityPicker_Shuffle_Top' onclick='POActivityPicker_ShuffleRow(-100)' value='Top'  class='InputButtonBorder XXSmall' style='width:50px' />")
                           Response.Write("<span class='FourPX'><br /><br /></span>")
                           Response.Write("<input type='button' disabled id='btnPOActivityPicker_Shuffle_Up' name='btnPOActivityPicker_Shuffle_Up' onclick='POActivityPicker_ShuffleRow(-1)' value='Up'  class='InputButtonBorder XXSmall' style='width:50px' />")
                           Response.Write("<span class='FourPX'><br /><br /></span>")
                           Response.Write("<input type='button' disabled id='btnPOActivityPicker_Shuffle_Dn' name='btnPOActivityPicker_Shuffle_Dn' onclick='POActivityPicker_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:50px' />")
                           Response.Write("<span class='FourPX'><br /><br /></span>")
                           Response.Write("<input type='button' disabled id='btnPOActivityPicker_Shuffle_Last' name='btnPOActivityPicker_Shuffle_Last' onclick='POActivityPicker_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='width:50px' />")
                           Response.Write("<span class='FourPX'><br /><br /></span>")
                           Response.Write("<input type='button' disabled id='btnPOActivityPicker_Shuffle_MoveTo' name='btnPOActivityPicker_Shuffle_MoveTo' onclick='POActivityPicker_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:80px' />")
                           Response.Write("<span class='NinePX'><br /><br /></span>")
                       %>
						

						<input type="submit" name="btnUpdate" id="btnUpdate" value="Save & Refresh" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px" runat="server"/>
					</td>
				</tr>

				<tr>
					<td colspan="3" align="left" class="BorderLeft">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td align="Right">
						<!--
						buttton removed
						-->
					</td>
					<td align="left" class="BorderRight">&nbsp;</td>
				</tr>
				<tr><td colspan="5" align='right' class="BorderPageBottom silver" height="20"><a class='AncHomePage' href='#Top'>Top</a>&nbsp;</td></tr>
			</table>
			<input type="hidden" name="hdPOActivityPicker_Save" id="hdPOActivityPicker_Save"/>
	   </form>
  </body>
</html>
