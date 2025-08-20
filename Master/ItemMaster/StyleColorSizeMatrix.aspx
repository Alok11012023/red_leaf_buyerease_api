<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.StyleColorSizeMatrix" CodeFile="StyleColorSizeMatrix.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrStyleColorSizeMatrix" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script language="javascript">
		
	  //======================== Save Item ==============================================
	function CallSubmit()
		{ 
		}
    function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}
	function pload()
		{
		    InitJS('STYLEPACKENTRY', StyleColorSizeMatrix, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');

            if(<%=intRefreshParent%>>0 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnUpdateNow != null) 
				window.opener.document.Form1.btnUpdateNow.click();

            if(<%=intCloseMe%>>0) { window.close(); return; }

			<%
                If intOpenMode <> 1 And Not Page.IsPostBack Then
                    Response.Write("   jsSetWindowPosition(800, screen.availHeight-40, true);" & vbNewLine)
                End If
            %>
		}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<!--=== Form Caption ==================================================================================-->
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='26'>
					<td nowrap align="left" colspan="5">
                        <a id="Top" class='GroupHead'>&nbsp;<%=strFormCaption%></a>&nbsp;</td>
					<td noWrap align="right">&nbsp;
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Back()"/>
					</td>
				</tr>
				<tr height='26'>
					<td nowrap align="left" colspan="5" class="BorderLeft">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
					<td nowrap align="right" class="BorderRight">&nbsp;
						<input type="submit" name="btnUpdate" id="btnUpdate" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
						<input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='194'/>
					</td>	
				</tr>
			</table>
			<!--===================================================================================================-->

	<%
	    DisplayItemHeader()
    DisplaySizePackHeader()
    DisplaySizePackMatrix()
			' ======== Form Footer ==============================================================================
			Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
			Response.Write("<tr>")
            Response.Write("<td colspan='6' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td class='FourPX' colspan='6'>&nbsp;</td></tr>")
			Response.Write("</table>")
			' ===================================================================================================
            				
			%>
        <div style="display: none">
		    <input type="hidden" name="hdSizePackRowID" id="hdSizePackRowID" value="<%=strSizePackRowID%>" />
            <input type="hidden" name="hdFormValues" id="hdFormValues" />		    
        </div>
		</form>
	</body>
</HTML>

