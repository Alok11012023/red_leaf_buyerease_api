<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PaymentNav" CodeFile="PaymentNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="pageHeader" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" height='24'>
			        <td colspan='3'>&nbsp;Payment(s)</td>
			        <td noWrap align="right">&nbsp;</td>
			    </tr>
				<tr style="height:24">
				    <td noWrap align='left'>
					    &nbsp;Search
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "022" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					         Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
                         %>
			        </td>
			        <td noWrap align='left'>
                        <%
                            Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                            If intTotalPages > 1 And intSelectedPage > 0 Then
                                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If
                            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If
                            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
				        %>  
			            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
				        &nbsp; 
				    </td>
                    <td noWrap align='right' colspan="8">
				        <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72' />
                        <input type='button' id='btnView' name='btnView' value='Comress View' class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px' runat="server" />
				        <%
				            If CommonFxn.GetOption("401056") Then
				                strValue = "jsOpenReport(" & Chr(34) & "022" & Chr(34) & ", " & Chr(34) & "401056000" & Chr(34) & ", 0, 0, 0, 0, " _
				                    & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				                    & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
				                Response.Write("<input id='btnList' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-right: 2px' type='button' value='Listing' name='btnList' onclick='javascript:" & strValue & "' />")
				            End If
				            If CommonFxn.GetOption("301042") Then
					            Response.Write("<input id='btnClaim' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-right: 2px' type='button' value='Claims' name='btnClaim' onclick='javascript:Claim()' />")
				            End If
				        %>
					</td>
				</tr>
                <% If lblErrorMsg.Visible Then %>	
                    <tr>
                        <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
                        </td>
                    </tr>
               <%end if%>
        </table>
        <%FillGrid%>
		<!---------------------------------------------------------->
		<input type='hidden' id = 'hdStyleID' name='hdStyleID' />
         <%
             Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
             Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
             Response.Write("<input type='hidden' id='hdCallFCR' name='hdCallFCR' value='' />")
             Response.Write("<input type='button' id='btnCallFCR_OnSelected' name='btnCallFCR_OnSelected' onclick='CallFCR_OnSelected()' />")
             
             Response.Write("<input type='button' id='btnClaimSettle_OnSelected' name='btnClaimSettle_OnSelected' onclick='SelectClaimSettle_Add()' />")
             Response.Write("<input type='hidden' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText' value='' />")
             Response.Write("<input type='hidden' id='txtSelectClaimSettleID' name='txtSelectClaimSettleID' value='' />")
             Response.Write("<input type='hidden' id='txtSelectClaimSettlePayDtlID' name='txtSelectClaimSettlePayDtlID' value='' />")

         %>

        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>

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
