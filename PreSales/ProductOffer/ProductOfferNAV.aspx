<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferNAV" CodeFile="ProductOfferNAV.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPONav" runat="server" >     
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />   
    	<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
		<body onload="pload()" style="margin: 0 0 0 0">
        <form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>
	    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
		    <tr class="GroupHead" height="24">
            <td colspan='2'>&nbsp;Product Offer</td>
            <td nowrap align="right" colspan='2'>
			    <input type="button" id="btnExit" name="btnExit" value="Exit" class="InputTopButton" style="width: 60px; height: 22px" runat="server" onclick="CloseME()" />&nbsp;
		    </td>					
		    </tr>
		    <tr style="height:24">
			    <td nowrap align='left'>
				    &nbsp; Search 
				    <input type="text" id="txtSearch" name="txtSearch" class="InputText" style="width: 80px;height: 20px" runat="server" />
				    <input type="button" id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" value="Go" runat="server" />
                        <% 
                        strCriteria = "jsOpenReport(" & Chr(34) & "301063000" & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", 0, 0, 0, 0, " _
					        & Chr(34) & Trim(strParamString) & Chr(34) & ", " _
					        & Chr(34) & Replace(Replace(strParamText,"#","%23"),"&","%26") & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"

					    Response.Write("<input type='button' id='ButtMore' name='ButtMore' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' value='Adv Search' onclick='javascript:" & strCriteria & "' />")
				    %>
			    </td>
			    <td nowrap align='left'>
				    <%					            
					    Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
					    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
					    If intTotalPages > 1 And intSelectedPage > 0 Then
					        Response.Write("<input type='button' id='btnPageBack' name='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					    End If
					    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
					        Response.Write("<input type='button' id='btnPageNext' name='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					    End If
					    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
					    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
				    %>  
				    <input type='submit' id='btnPageReload' name='btnPageReload' runat='server' value='Refresh' style='visibility:hidden' />
                    <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />
				    &nbsp; 
			    </td>
			    <td nowrap align='right'>
			        <%
			        If (blnAdd) Then
			            Response.Write("<input id='btnPO' name='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px; margin-left:2px;' onclick='javaScript:jsCallMasterForm(" & Chr(34) & "ADDSELECTPOTYPE" & Chr(34) & "," & Chr(34) & strPOTypes & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' type='button' value='Add' />")
			        End If
			        %>
			    </td>
		    </tr>
		    </table>
		    <%FillGrid%>
            <table cellspacing='0' cellpadding='1' width='100%' border='0'>
			    <% If lblErrorMsg.Visible Then %>	
			    <tr>
				    <td align="left"  valign="top" class="BorderLeft BorderBottom">
					    <asp:label id="lblErrorMsg" name="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				    </td>
			    </tr>
			    <%end if%>  
        </table>
		<!---------------------------------------------------------->
		<input type='hidden' id = 'hdDtlID' name='hdDtlID'/>
		<input type='hidden' id = 'hdDtl' name='hdDtl' style='visibility:hidden'/>
		<input type='hidden' id = 'hdStyleID' name='hdStyleID' />
		<input type='hidden' id = 'hdParam' name='hdParam' value='<%=strParamString%>' />
		<input type='hidden' id = 'hdParamText' name='hdParamText' value='<%=strParamText%>' />
		<input type='hidden' id = 'hdCancelReason' name='hdCancelReason' value='' />
        <input type='hidden' id = 'hdBulkActionType' name='hdBulkActionType' />
		<input type='hidden' id = 'hdBulkActionParameter' name='hdBulkActionParameter'  />
		<!-- ----------------------------------------------------------------------- -->

        <!-- --------------C1 Window--------------------------------------------------- -->
        <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
            <CaptionButtons>
                <CollapseExpandButton Visible="False"></CollapseExpandButton>
                <CloseButton Visible="True"></CloseButton>
                <Icon Visible="False"></Icon>
                <MaximizeButton Visible="False"></MaximizeButton>
                <MinimizeButton Visible="False"></MinimizeButton>
                <PinButton Visible="False"></PinButton>
                <ReloadButton Visible="False"></ReloadButton>
            </CaptionButtons>
        </cw1:C1Window>
        <!-- -------------------------------------------------------------------------- -->

		</form>
	</body>
</html>
