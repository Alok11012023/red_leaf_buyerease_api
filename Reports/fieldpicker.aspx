<%@ Page Language="VB" AutoEventWireup="false" CodeFile="FieldPicker.aspx.vb" Inherits="BuyerEaseBH.FieldPicker" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
  </head>
  <body onload="pload()" style="margin: 0 0 0 0">
 
	   <form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class='GroupHead' height="22">
					<td nowrap align='left' colspan='4'>
                        &nbsp;<%=Trim(strStatDescr)%>&nbsp;</td>
					<td nowrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()"/>&nbsp;
					</td>
				</tr>

				<tr>
				    <%
				        Response.Write("<td colspan='4' valign='top' class='BorderLeft BorderBottom'>")
				        Response.Write("<div id='' style ='height:410px;overflow-y:auto;' >")
				        Response.Write("<table name='FieldPicker_Table' id='FieldPicker_Table' width='100%' font='Arial' cellpadding='0' cellspacing='0' border='0' bordercolor='#e2e2e2'>")
				        Response.Write("</table>")
				        Response.Write("</div>")
				        Response.Write("</td>")
				    %>
					<td width="1%" nowrap valign="top" align="center" class="BorderLeft BorderRight BorderBottom">
						<input type="button" disabled id="btnFieldPicker_Shuffle_Top" name="btnFieldPicker_Shuffle_Top" onclick='FieldPicker_ShuffleRow(-100)' value='Top'  class='InputButtonBorder XXSmall' style='width:50px' />
						<span class="FourPX"><br /><br /></span>
						<input type="button" disabled id="btnFieldPicker_Shuffle_Up" name="btnFieldPicker_Shuffle_Up" onclick='FieldPicker_ShuffleRow(-1)' value='Up'  class='InputButtonBorder XXSmall' style='width:50px' />
						<span class="FourPX"><br /><br /></span>
						<input type="button" disabled id="btnFieldPicker_Shuffle_Dn" name="btnFieldPicker_Shuffle_Dn" onclick='FieldPicker_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:50px' />
						<span class="FourPX"><br /><br /></span>
						<input type="button" disabled id="btnFieldPicker_Shuffle_Last" name="btnFieldPicker_Shuffle_Last" onclick='FieldPicker_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='width:50px' />
						<span class="FourPX"><br /><br /></span>
						<input type="button" disabled id="btnFieldPicker_Shuffle_MoveTo" name="btnFieldPicker_Shuffle_MoveTo" onclick='FieldPicker_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:80px' />
						<span class="NinePX"><br /><br /></span>

                        <% If (UCase(Trim(strRepID)) <> "MIS217ITEM") Then%>
						    <input type="button" id="btnFieldPicker_ResetOrderBy" name="btnFieldPicker_ResetOrderBy" onclick='FieldPicker_ResetOrderBy()' value='Reset Order By' class='InputButtonBorder XXSmall' style='width:100px' />
						    <span class="NinePX"><br /><br /></span>
                        <% End If%>
						<input type="submit" name="btnUpdate" id="btnUpdate" value="Save" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px" runat="server"/>
						<span class="FourPX"><br /><br /></span>
						<input type="submit" name="btnUpdateNRefresh" id="btnUpdateNRefresh" value="Save & Refresh" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px" runat="server"/>
                    </td>
				</tr>

				<%If lblErrorMsg.Visible Then %>
				<tr>
					<td colspan="5" align="left" class="BorderLeft BorderRight">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>
				<%End If%>
				<tr><td colspan="5" class="BorderPageBottom silver XXSmall FourPX" height="20">&nbsp;</td></tr>
			</table>
			<input type="hidden" name="hdFieldPicker_Save" id="hdFieldPicker_Save" />
            <input type="hidden" id="hdFieldPicker_SaveMode" name="hdFieldPicker_SaveMode" />
       </form>
  </body>
</html>
