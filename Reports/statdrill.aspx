<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.StatDrill" CodeFile="StatDrill.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrStatDrill" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
  </head>
  <body onload="pload()" leftmargin="0" topmargin="0" rightmargin="0" bottommargin="0">
  
	   <form id="Form1" method="post" runat="server">
			<table cellSpacing="0" cellPadding="1" width="100%" border="0">
				<tr class='GroupHead' height="22">
					<td nowrap align=left colspan=4>&nbsp;
						<%	
							Response.Write(Trim(strStatDescr))
						%>&nbsp;
					</td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="width: 60px; height: 22px" onclick="javascript:CloseME()">&nbsp;
					</td>
				</TR>

				<tr>
					<td colspan="4" valign="top" class="BorderLeft BorderBottom">
                        <table name="StatDrill_Table" ID="StatDrill_Table"  width="100%" font="Arial" cellpadding="2" cellspacing="0" border="0" bordercolor="silver"></table>
					</td>
					<td width="1%" nowrap valign="middle" align="center" class="BorderLeft BorderRight BorderBottom">
                    <%
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Col' name='btnStatDrill_Col' onclick='StatDrill_ShuffleRow(-100)' value='Column' class='InputButtonBorder XXSmall' style='width:50px' />")
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Shuffle_Top' name='btnStatDrill_Shuffle_Top' onclick='StatDrill_ShuffleRow(-100)' value='Top'  class='InputButtonBorder XXSmall' style='width:50px' />")
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Shuffle_Up' name='btnStatDrill_Shuffle_Up' onclick='StatDrill_ShuffleRow(-1)' value='Up'  class='InputButtonBorder XXSmall' style='width:50px' />")
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Shuffle_Dn' name='btnStatDrill_Shuffle_Dn' onclick='StatDrill_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:50px' />")
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Shuffle_Last' name='btnStatDrill_Shuffle_Last' onclick='StatDrill_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='width:50px' />")
                        Response.Write("<span class='FourPX'><br /><br /></span>")
                        Response.Write("<input type='button' disabled id='btnStatDrill_Shuffle_MoveTo' name='btnStatDrill_Shuffle_MoveTo' onclick='StatDrill_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:80px' />")
                        Response.Write("<span class='NinePX'><br /><br /></span>")
                        %>
					</td>
				</tr>

				<tr>
					<td colspan=3 align=left class="BorderLeft">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td align="Right">
						<input type="submit" name=btnUpdate id=btnUpdate value="Save & Refresh" class="InputButtonBorder XXSmall" style="width: 100px; height: 20px" runat=server>
					</td>
					<td align=left class="BorderRight">&nbsp;</td>
				</tr>
				<tr><td colspan="5" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;</td></tr>
			</table>
			<input type=hidden name="hdStatDrill_Save" id="hdStatDrill_Save" />
	   </form>
  </body>
</html>
