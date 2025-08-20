<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EnquryNav.aspx.vb" Inherits="BuyerEaseBH.EnquryNav" %>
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
	    <table cellspacing ="0" cellpadding="0" width="100%" border="0">
				    <tr class="GroupHead"  style="height:24px">
                    <td colspan="3">&nbsp;Enquiry Details</td>					
				    </tr>
				    <tr style="height:24px">
					    <td nowrap align="left" class="questext2">
						    &nbsp; Search 
						    <input id="txtSearch" class="InputText" type="text" style="width: 80px;height: 18px" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
                             <%
                                 sValue = "jsOpenReport(" & Chr(34) & "Enq" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                     & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                                 Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                                                & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                            %>
                             <input id="btnRefresh" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="button" value="" name="blnRefresh" runat="server"  />
					    
						   &nbsp <asp:DropDownList ID="cboStatus" AutoPostBack="True" OnSelectedIndexChanged="btnSearchGo_ServerClick" runat="server" Font-Size="X-Small"
                    Font-Bold="true" Width="140px" Height="22">
                </asp:DropDownList>
					    </td>
					    <td nowrap align="left" class="questext2">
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
				            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='visibility:hidden' />
                            <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					        &nbsp; 
					    </td>
					    <td nowrap align="right" class="questext2">
		    			    <%
		    			        If blnAdd Then
		    			            If blnFromMaster Then
		    			                Response.Write("<input id='btnEnqury' class='InputButtonBorder XXSmall' style='width:60px;height: 20px; margin-left:2px;' onclick='javascript:jsCallMasterForm(" & Chr(34) & "Enquiry" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Chr(34) & ");' type='button' value='Add' name='btnEnqury' />")
		    			            Else
		    			                Response.Write("<input id='btnEnqury' class='InputButtonBorder XXSmall' style='width:60px;height: 20px; margin-left:2px;' onclick='javascript:OpenFormParamEx(" & Chr(34) & "EnquryFrm.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&intMode=" & intMode & "&ExtraParam=1&pRowID=" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");' type='button' value='Add' name='btnEnqury' />")
		    			            End If
		    			        End If
						    %>
					    </td>
				    </tr>
				  </table>
				  <%				    
				       FillGrid()
                  %>
                  <table id="tblError" name="tblError" cellspacing="0" cellpadding="1" width="100%" border="0" runat="server">
				  <tr>
                    <td align="left" valign="top" class="BorderLeft BorderBottom">
						    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small"  ForeColor="Red"></asp:label>&nbsp;
				    </td>
				  </tr>
                  </table>

			    <!----------------------------------------------------------------------------->			  
			    <input type='hidden' id='hdStyleID' name='hdStyleID' />
			    <input type='hidden' id='hdParam' name='hdParam' value='<%=strParamString%>' />
			    <input type='hidden' id='hdParamText' name='hdParamText' value='<%=strParamText%>' />
			    <input type='hidden' id='hdCancelReason' name='hdCancelReason' value='' />
                <input type='hidden' id='hdBulkActionType' name='hdBulkActionType' />
			    <input type='hidden' id='hdBulkActionParameter' name='hdBulkActionParameter' />                
                <input type='hidden' id='hdIgnoreSelCriteria' enableviewstate="true" name='hdIgnoreSelCriteria' runat ="server" />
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
