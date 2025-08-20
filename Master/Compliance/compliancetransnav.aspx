<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceTransNav" CodeFile="ComplianceTransNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server" >
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
			        <td nowrap align='left' colspan='5'>&nbsp;<span class='XXSmall'>
			        <%=Iif(Trim(strVendorID) = "" ,"Vendor's Compliance </span>","Vendor's Compliance for: </span>" & strVendorName ) %>&nbsp;
			        </td>
					<td nowrap align="right">&nbsp;
						<%if intOpenMode <> 1 then%>
							<input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
						<%End if%>
						&nbsp;
					</td>
				</tr>

				<tr>
					<td valign="middle" nowrap align="left" colspan="3">
					    &nbsp;Search&nbsp;<input id="TxtSearch" class="InputText" style="WIDTH: 150px; HEIGHT: 22px" type="text" size="11" name="TxtSearch" runat="server" />
					    <input id="Buttgo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="submit" value="Go" name="Buttgo" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "027" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					             & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					             & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					             & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & Buttgo.ClientID & Chr(34) & ", " _
					             & Chr(34) & Trim(strVendorID) & Chr(34) & ")"
					         Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
                         %>
					</td>
					
                    <td noWrap align='left'> 
                        <%
                            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                             Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
					        If intTotalPages > 1 And intSelectedPage > 0 Then
                                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1, " & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					        End If
					        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                 Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1, " & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					        End If
					        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='Remove' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
                    </td>
					<td nowrap align="right" valign="bottom" height="28">
						<%
						    Response.Write("<input type='hidden' name='hdFromHelpVendorID' id='hdFromHelpVendorID' value='' />")
						    Response.Write("<input type='hidden' name='hdFromHelpVendorDs' id='hdFromHelpVendorDs' value='' />")
						    Response.Write("<input type='button' name='btnFromHelpVendor' id='btnFromHelpVendor' style='width:0px; height :0px; visibility:hidden;' onclick='VendorSelected()' />")
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Add' name='btnAdd' " _
						            & " onclick='javascript:OpenComplianceEntry(1," & Chr(34) & "" & Chr(34) & "," & Chr(34) & Trim(strVendorID) & Chr(34) & ")'  />")
						    End If
						    If CommonFxn.GetOption("401046") Then
						        strValue = "jsOpenReport(" & Chr(34) & "127" & Chr(34) & ", " & Chr(34) & "401046000" & Chr(34) & ", 0, 0, 0, 0, " _
						            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						        Response.Write("<input id='btnListing' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Listing' name='btnListing' onclick='javascript:" & strValue & "' TabIndex='98' />")
						    End If
						%>
					</td>
				</tr>
			</table>
			<%
			    FillGrid()

			'' --Hidden Fields--------------------------------------
			    Response.Write("<input type='hidden' id='hdRowID' name='hdRowID' />")
			    Response.Write("<input type='hidden' id='hdBulkActionType' name='hdBulkActionType' />")
			    Response.Write("<input type='hidden' id='hdBulkActionParameter' name='hdBulkActionParameter' />")
			    
			    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
			    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
			    '' -----------------------------------------------------
			%>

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
</HTML>
