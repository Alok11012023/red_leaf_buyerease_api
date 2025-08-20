<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POMaterialAllocationNav" CodeFile="POMaterialAllocationNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrPOMaterialAllocationNav" runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
    </head>
	<body onload="pload()" style="margin: 0 0 0 0" >
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" height='24'>
				    <td colspan='1'>&nbsp;<%= Trim(strDescrType)%>&nbsp;</td>
				    <td nowrap align="right"  colspan='5'>&nbsp;
					    <%if intOpenMode <> 1 then%>
						    <input id="btnbck" name="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()" type="button" value="Exit" />
					    <%End if%>
				    </td>
				</tr>
			    <tr style='height:24'>
				   
                    <td noWrap colspan='1' align='left' valign="middle">Search
					    <input id='txtSearch' name='txtSearch' class='InputText' type='text' style='width: 80px;height: 20px' runat='server'/>
					    <input id='btnSearchGo' name='btnSearchGo' class='InputButtonBorder XXSmall' style='width: 24px;height: 20px' type='submit' value='Go' runat='server'/>

                         <%
                             strVal = "jsOpenReport(" & Chr(34) & "PO_MATALL" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                     & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
                                     & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
                                     & Chr(34) & btnSearchGo.ClientID & Chr(34) & "," _
                                     & Chr(34) & "" & Chr(34) & ")"
                    
                             Response.Write("<input id='ButtMore' name='ButtMore' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' value='Adv Search' onclick='javascript:" & strVal & "' />")
				         %>
				    </td>
				    <td noWrap align='left' valign="middle" colspan='1'>
				        <%
				            Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnRefresh.ClientID & Chr(34) & ")'>")
				            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
				            If intTotalPages > 1 And intSelectedPage > 0 Then
				                Response.Write("<input type='button' id='btnPageBack' name='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnRefresh.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
				            End If
				            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
				                Response.Write("<input type='button' id='btnPageNext' name='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnRefresh.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
				            End If
				            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
				            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
				        %>
				        <input type='button' runat='server' id='btnRefresh' name='btnRefresh' value='Refresh' style='width: 0px;height: 0px; display:none'/>
					    &nbsp; 
				    </td>
				  <td noWrap align='right' colspan='4' valign="middle">
                
                      <div style=" text-align:right; width:auto; display: inline-block;">
                        <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                            </div>
                  </td>
			    </tr>
			

            <tr>
            <td noWrap align='left' colspan='6' valign="top">

			<%
			    FillGridList()
			%>       
                </td>
            </tr>
              <tr>
            <td noWrap align='left' colspan='6' valign="top">


            <table cellspacing='0' cellpadding='1' width='100%' border='0'>
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					        </td>
				        </tr>
				        <%end if%>    
                        <tr>
                          
                            <%
                                Response.Write("<td nowrap align='left' colspan='1' class='questext2'>")
                                
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                    & " &nbsp;" & FrontObject.CommonStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                    & " &nbsp;" & FrontObject.CommonStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                                
                              
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                    & " &nbsp;" & FrontObject.CommonStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                               
                              
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                    & " &nbsp;" & FrontObject.CommonStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                                
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                    & " &nbsp;" & FrontObject.CommonStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                                
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(80, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                  & " &nbsp;" & FrontObject.CommonStatus(80, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                                
                                Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(85, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
                                                                & " &nbsp;" & FrontObject.CommonStatus(85, BuyerEaseBH.FrontCommon.StatusType.Caption) & "&nbsp;")
                               
                              
                                Response.Write("</td>")
                                Response.Write("<td nowrap align='right' colspan='1' class='questext2'>")
                                                               
                                
                                Response.Write("</td>")
                            %>
				        


                        <td align='right' valign='top' colspan="3">&nbsp;</td>
                    </tr>
                 </table>

             </td>
            </tr>
             </table>
 	        <!-- --------------Hidden Fields ---------------------------------------------- -->
			<input type='hidden' id='hdParam' name='hdParam' value='<%=Trim(strParamString) %>' />
			<input type='hidden' id='hdParamText' name='hdParamText' value='<%=strParamText %>' />
			<input type="hidden" id='hdpRowID' name='hdpRowID' />
            <input type="hidden" id="hdBulkActionType" name="hdBulkActionType" />
	        <input type="hidden" id="hdBulkActionParameter" name="hdBulkActionParameter" />
            <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />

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
