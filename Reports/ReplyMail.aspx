<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ReplyMail" CodeFile="ReplyMail.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrExcelReport" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <script language="javascript" type="text/javascript">

    </script>
</head> 
<body>
    <form id="form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
                        <td colspan='4'>&nbsp;<%= strTitle%></td>
				    </tr>
                    <tr>
                      <td align="center" border="1">
                        <table width="70%" >
                          <tr>
                            <td align="left">&nbsp;Request Type&nbsp;</td>
                            <td align="left">
                              <asp:dropdownlist id="cboRequestType" AutoPostBack="false" runat="server" Font-Size="X-Small" Width="90px" Height="22">
                                <asp:ListItem Selected="True" Value="XLS_PPM">PPM Sheet</asp:ListItem>
                                <asp:ListItem Value="INLINE">In Line</asp:ListItem>
                                <asp:ListItem Value="MIDLINE">Mid Line</asp:ListItem>
                                <asp:ListItem Value="FINAL">Final</asp:ListItem>
                              </asp:dropdownlist>
                            </td>
                            <td align="left">&nbsp; PO No.</td>
                            <td align="left">
                              &nbsp;<input id="txtPONo" style="WIDTH: 130px;HEIGHT:20px;" Font-size="X-Small" type="text" size="11" name="txtPONo" runat="server" />
                            </td>
                          </tr>
                          <tr>
                           <td align="left">&nbsp; Email ID</td>
                            <td align="left">
                              &nbsp;<input id="txtEmail" class="que style="WIDTH: 350px;HEIGHT:20px;" Font-size="X-Small" type="text" size="11" name="txtEmail" runat="server" />
                            </td>
                          <td colspan="2" align="left">
                            &nbsp;
                            <input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="WIDTH: 70px; HEIGHT: 20px" type="submit" value="Get Data" name="BtnSearchGo" runat="server" />
                          </td>
                          </tr>
                          <tr>
                           <td colspan="4" align="center">
                             <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                           </td>
                          </tr>
                        </table>
                      </td>
                    </tr>
                    </table>
    </form>
</body>
</html>
