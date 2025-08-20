<%@ Page Language="VB" AutoEventWireup="false" CodeFile="BuyerOrderHistory.aspx.vb" Inherits="BuyerEaseBH.BuyerOrderHistory" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSampleInvoice" runat="server" >     
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />   
    	<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
    <script src="../JQuery/jquery-1.11.2.js" type="text/javascript"></script>
    <script src="../JQuery/CommonJQuery.js" type="text/javascript"></script>
    </head>
     <body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>
    <table border='0' cellpadding='0' cellspacing='0' width='100%'>
 <% HTMLData()%>
    
 <tr>
 <td colspan='10' align="right">
 <asp:Button ID="btnGO" Text =" GO " style="display:none;" runat="server" OnClick="btnGo_Click" class="InputButtonBorder XXSmall" />
       <br />

                                            <a class='questext Bold' href='javascript:GoToPageByID(0,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' >
                                             Pages: <%=Format(intSelectedPage + 1, "##,##0")%>  of <%=Format(intTotalPages, "##,##0")%> </a>
                                              <% If (intTotalPages > 1 And intSelectedPage > 0) Then%>
                                                <input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             <% If (intTotalPages > 1 And intSelectedPage < intTotalPages - 1) Then%>
                                                <input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%=intSelectedPage%>'/>
                                             <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%=intPageSize%>'/>


 <br /> <br />
 </td>
 
 </tr>
 </table>
 	</form>
	</body>
</html>
 

