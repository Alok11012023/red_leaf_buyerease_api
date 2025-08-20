<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VendorInv" CodeFile="VendorInv.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">

<head id="hdrDebitNoteNav" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

	<body onload="pload()" style="margin:0 0 0 0">
    <div runat="server">
		<script type ="text/javascript" language="javascript">
		    function UploadFile() {

		        if (!IsBlank(document.Form1.inpfileup.value))
		            document.Form1.btnUpload.click();

		    }
		    function ViewFile(jFileName) {
		        window.open(jFileName);
		    }
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		    <table cellspacing ="0" cellpadding="0" width="100%" border="0">
			    <tr class="GroupHead" style="height:24px">
				    <td colspan="2">&nbsp;Commercial Invoice&nbsp;</td>
				    <td nowrap align="right">&nbsp;</td>
			    </tr>
			    <tr style="height:24px">
               
				    <td noWrap align="left" class="questext2">
                     <input id='btnUpload' style='width: 0px; height: 0px; visibility: hidden' type='submit'
                    value='Upload' name='btnUpload' runat='server' />
					    &nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px"  type="button" value="Go" name="btnSearchGo" runat="server" />
                        <input id="buttLookup" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px; visibility:hidden"  type="button" value="Go" name="buttLookup" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "VPODN01" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					         ' Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					           ' & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
                         %>
                        
				    </td>
				   <td noWrap align="left" class="questext2">
                         <%
					         Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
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
				    <td noWrap align="right" class="questext2">
                    <input type="submit" name="btnAddCompany" id="btnAddCompany" value="Company" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						<input type="button" name="btnAddAgent" id="btnAddAgent" value="Agent" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						
					    <%
					        If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "006") Then%>
					           <%-- strValue = "OpenGenHelp(123,0);"--%>
                                 &nbsp; &nbsp;<input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall"
                    onchange='UploadFile()' style="width: 170px; height: 20px" />&nbsp;&nbsp;
					          <%-- Response.Write("<input type='button' id='btnCommission' name='btnCommission' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='" & strValue & "' value='Add' />&nbsp;")--%>
					    <%    End If %>	
				    </td>
			    </tr>
			  </table>
			   <%FillGrid%>
	            <!----------Format Footer------------------------------------------------------>
			    <table cellspacing="0" cellpadding="1" width="100%" border="0">
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left"  valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					        </td>
				        </tr>
				        <%end if%>    
                 </table>
                 <%
                  Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
			      Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                  %>
                          
	            <!-------------End Footer--------------------------------------------------------->			  
                <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
		    	<input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
			    <input type='hidden' id='hdInvID' name ='hdInvID' value='' />
                <input type='hidden' id="txtInvNO" name="txtInvNO" value='' />
                <input type='button' id='btnInv' name='btnInv' onclick='CallEntry()' style='width:0px;height:0px;visibility:hidden' />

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
