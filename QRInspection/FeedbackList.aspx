<%@ Page Language="VB" AutoEventWireup="false" CodeFile="FeedbackList.aspx.vb" Inherits="BuyerEaseBH.FeedbackList" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrFeedbackList" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body style="margin-bottom:0;margin-left:0;margin-right:0;margin-top:0">
<div runat="server">
<script language="javascript">  
	    function Close()
	        {
	            window.close();
	        }
	</script>
</div>
    <form id="form1" runat="server">
        <table cellspacing="0" cellpadding="0" border="0" width="100%">
            <%
				Dim blnAdd, blnEdit as boolean
			    Dim j, intLoop As Integer
                'blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001")
                'blnEdit = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "011")
                blnAdd = True
			%>
            <tr class='GroupHead' height='20'>
		        <td colspan='5'>&nbsp;Feedback List</td>
		        <td align='right'>
		        <input id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'/>&nbsp;
		        </td>
	        </tr>    
	        <tr style="height:24">
			    <td noWrap align='left'>
				    &nbsp;Search
				    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
				    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
			    </td>
			    <td noWrap align='left'>&nbsp;
				    <%if cboPage.Items.Count > 1 then %>
					    Page No.&nbsp;
					    <asp:dropdownlist id="cboPage" runat="server" Height="22" Width="170px" Font-Size="XX-Small"></asp:dropdownlist>
					    <input id="btnPageGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnPageGo" runat="server" />
					    <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
					    <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
					    &nbsp;&nbsp;
				    <%end if%>
			    </td>
			    <td noWrap align='right'>
				    <%
				        If blnAdd Then
				            Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='Add(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd'>&nbsp;")
				        End If
				    %>	
			    </td>
		    </tr>
        </table>        
        <%FillGrid%>
    </form>
</body>
</html>
