<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AssoInvNav" CodeFile="AssoInvNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server" >        
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
   
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>		
		    <table cellspacing ="0" cellpadding="0" width="100%" border="0">
			    <tr class="GroupHead"  style="height:24px" >
				    <td colspan="3">&nbsp;Invoice</td>
					<td nowrap align="right">&nbsp;
						<%
						    If intOpenMode <> 1 Then
						        Response.Write("<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />")
						    End If
						%>
					</td>
			    </tr>
			    <tr style="height:24px">
				    <td noWrap align="left" class="questext2">
					    &nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					    <%
					        sValue = "jsOpenReport(" & Chr(34) & "023" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
				    </td>
				     <td noWrap align="left" class="questext2">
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
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
				    </td>
				    <td colspan="2" noWrap align="right" class="questext2">
					    <%
					        If CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001") Then
					            Response.Write("<input id='btnInv' type='button' value='Add' name='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='javascript:OpenFormParamEx(" & Chr(34) & "AssoInvAddEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&POItemHdrID=" & strPOItemHdrID & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");' />&nbsp;")
					        End If

					        If CommonFxn.Getoption("401051") Then       
					            sValue = "jsOpenReport(" & Chr(34) & "021" & Chr(34) & ", " & Chr(34) & "401051000" & Chr(34) & ", 0, 0, 0, 0, " _
                   & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                   & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
					            'Response.Write("<input id='btnList' onclick='javascript:" & sValue & "' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Listing' name='btnList' />")
                            End If
					    %>
				    </td>
			    </tr>
			  </table>
			  
				  <%
				      FillGrid()
				      Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
				      Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
				  %>
		        <input type='hidden' id = 'hdDtlID'  name='hdDtlID'/>
			    <%--<input type='text' name = 'hdDtl' id = 'hdDtl' style='WIDTH: 0px; HEIGHT: 0px'/>--%>
			    <input type='hidden' id = 'hdInvHdrID' name='hdInvHdrID' />                
			    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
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
