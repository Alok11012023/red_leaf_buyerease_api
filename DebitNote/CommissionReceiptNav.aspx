<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CommissionReceiptNav" CodeFile="CommissionReceiptNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrComissionRecNav" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin:0 0 0 0">
    <div runat="server">
		<script language="javascript">
		
//	   function AddCommission(jMode,pRowID)
//			{
//			    var strsearch;
//		        strsearch='';
//			    window.open("../helps/HelpForm.aspx?HelpNo=662&IdField=hdAssoID&TextField=txtAssoName&TextAlso=T&SearchOn="+strsearch,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
//                OpenFormParamEx(jRootPath + "/" + "helps/HelpForm.aspx", "HelpNo=662&IdField=hdAssoID&TextField=txtAssoName&TextAlso=T&SearchOn="+strsearch, "_blank","toolbars=no, scrollbars, status=no, width=450, height=360",'');
//                jsOpenHelp(sHelpID, txtText, txtID, btnID, sSearchOn, iFieldIndex, iSelectionType, sMoreCriteria, iShowCheckBox)

//                sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
//        + "&TextAlso=T&HelpType=&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + ""
//        + "&SelectionType=" + iSelectionType + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + getInteger(iShowCheckBox) + "";
//                jsOpenHelp('662', 'txtAssoName', 'hdAssoID', '', strsearch)

//                sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
//        + "&TextAlso=T&HelpType=&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + ""
//        + "&SelectionType=" + iSelectionType + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + getInteger(iShowCheckBox) + "";
//    OpenFormParamEx(jRootPath+'/Helps/HelpForm.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes", 0);
				   
//			}
            
//		function Home()
//			{
//				parent.location="<%=CommonFxn.GMainPage%>";
//			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" height='24'>
				    <td colspan='2'>&nbsp;Commission Receipt(s)&nbsp;</td>
				    <td nowrap align="right">&nbsp;</td>
			    </tr>
			    <tr style="height:24">
				    <td noWrap align='left'>
					    &nbsp;Search 
					    <input name="txtSearch" id="txtSearch" class="InputText" type="text" runat="server" />
					    <input name="btnSearchGo" id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "DN02" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					             & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					             & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					             & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					         Response.Write("<input name='btnAdvSearch' id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' onclick='javascript:" & strValue & "' />")
                         %>
				    </td>
				   <td noWrap align='left'>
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
                        <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	                    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
					    &nbsp; 
                   </td>
				    <td noWrap align='right'>
					    <%
					        If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
					            strVal = "onclick='jsOpenHelp(" & Chr(34) & "662" & Chr(34) & "," & Chr(34) & "txtAssoName" & Chr(34) & "," & Chr(34) & "hdAssoID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");'"
					            Response.Write("<input name='btnCommission' id='btnCommission' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' " & strVal & " type='button' value='Add' />&nbsp;")
					            'Response.Write("<input id='btnCommission' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='AddCommission(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnCommission'>&nbsp;")
					        End If
					    %>	
				    </td>
			    </tr>
			  </table>
				  
			   <%FillGrid%>
				   
	            <!----------Format Footer------------------------------------------------------>
			    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					        </td>
				        </tr>
				        <%end if%>    
                        <tr>
                            <td nowrap align="left" class='questext2'>
                                <%
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
                                %>
				            </td>
                    </tr>
                 </table>
	            <!-------------End Footer--------------------------------------------------------->
			    <%
                    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                %>
			    <input type='hidden' id='hdAssoID' name ='hdAssoID' value='' />
			    <input type='text'  style=" width:0px; height:0px" id='txtAssoName' name= 'txtAssoName' onfocus='jsCallEntry()' value='' />
            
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
