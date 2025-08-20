<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SysAlertConfig" CodeFile="SysAlertConfig.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
  <head runat="server" > 
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
  </head>
<body onload="pload()" style="margin: 0 0 0 0">
	<form id="Form1" method="post" runat="server">
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr class="<%=IIf(intOpenMode <> 1,"GroupHead" ,"silver Bold") %>" height="22">
				<td noWrap align="left" colspan='5'><A name="Top">&nbsp;Configuration - Alerts & Exceptions</a>&nbsp;</td>
				<td noWrap align="right">
					<%If intOpenMode <> 1 Then%>
					    <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" tabindex='76' />&nbsp;
					<%End If%>
				</td>
			</tr>
            <tr height="22">
                <td align='left' class="BorderLeft BorderBottom">&nbsp;Alert Type:&nbsp;
				    <asp:dropdownlist id="cboAlertType" runat="server" Height="22" Font-Size="X-Small" Width="200px" AutoPostBack="True"></asp:dropdownlist>&nbsp;
                </td>
			    <td noWrap align="left" colspan="3" class="BorderBottom">
				    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
			    </td>
			    <td noWrap align="right" colspan="2" class="BorderRight BorderBottom">&nbsp;
					<%
					    If intMode > 0 Then
					        Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add an Activity' onclick='javascript:SysAlertConfig_OpenActivityHelp()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px' />&nbsp;")
					    End If
					%>
				    <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" style='Width: 100px; HEIGHT: 20px' tabindex ='71' />
			    </td>
			</tr>	
			<tr>
				<td colspan="5" valign="top" class="BorderLeft BorderBottom">
					<table  name="tblActivity" id="SysAlertConfig_Table"  width="100%" cellpadding="2" cellspacing="0" border="0" bordercolor="silver"></table>
				</td>
				<td width="1%" nowrap valign='middle' align="center" class="BorderLeft BorderRight BorderBottom">
					<%If intMode > 0 Then%>
                        <input type='button' disabled id='btnSysAlertConfig_Shuffle_Top' name='btnSysAlertConfig_Shuffle_Top' onclick='SysAlertConfig_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />
                        <span class='FourPX'><br /><br /></span>
                        <input type='button' disabled id='btnSysAlertConfig_Shuffle_Up' name='btnSysAlertConfig_Shuffle_Up' onclick='SysAlertConfig_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />
                        <span class='FourPX'><br /><br /></span>
                        <input type='button' disabled id='btnSysAlertConfig_Shuffle_Dn' name='btnSysAlertConfig_Shuffle_Dn' onclick='SysAlertConfig_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />
                        <span class='FourPX'><br /><br /></span>
                        <input type='button' disabled id='btnSysAlertConfig_Shuffle_Last' name='btnSysAlertConfig_Shuffle_Last' onclick='SysAlertConfig_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />
                        <span class='FourPX'><br /><br /></span>
                        <input type='button' disabled id='btnSysAlertConfig_Shuffle_MoveTo' name='btnSysAlertConfig_Shuffle_MoveTo' onclick='SysAlertConfig_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px' />
                        <span class='FourPX'><br /><br /></span>
					<%End if%>
				</td>
			</tr>	           
		    <tr>
		        <td colspan="5" align="left" class="BorderPageBottom silver XXSmall Italics" height="20">&nbsp;
		            Use -ve days for raising Exceptions prior to the due date, whereas -ve days in Intimations shall disable respective alerts. 
			    </td>
		        <td align="Right" class="BorderPageBottom silver XXSmall" height="20">&nbsp;
		            <a href="#Top" class='AncHomePage XXSmall'>Top</a>
			    </td>
            </tr>
	    </table>

        <%
            Response.Write("<input type='button' name='btnSysAlertConfig_AddRow' id='btnSysAlertConfig_AddRow' onclick='SysAlertConfig_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdSysAlertConfig_AddRowDs' id='hdSysAlertConfig_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdSysAlertConfig_AddRowID' id='hdSysAlertConfig_AddRowID' />")
            Response.Write("<input type='hidden' name='hdSysAlertConfig_Save' id='hdSysAlertConfig_Save' />")
        %>
    </form>
</body>
</html>
