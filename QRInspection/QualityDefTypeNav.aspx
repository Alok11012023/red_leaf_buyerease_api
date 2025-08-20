<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityDefTypeNav" CodeFile="QualityDefTypeNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
        <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat ="server" >
    <script type="text/javascript" language="javascript">
    // ------- Apply Product for Batch wise ------------------------- //
//        function ApplyProduct2DefectPointHelp(jhelpNo) {
//            //            if (!CheckQDSelection('Are you sure to APPLY changes to the selected Quality Defects(s)?')) return;
//            //                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/HelpForm.aspx?HelpNo=" + jhelpNo + "&IdField=hdApplyProduct2DPID&TextField=hdApplyProduct2DPDs&TextAlso=T&ShowCheckBox=1&MoreCriteria=");      // ,"_blank","toolbars=no, scrollbars, status=yes, resize, width=540, height=400");
//            if (!BulkAction('', 'to APPLY changes to the', '')) return;

//             //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/HelpForm.aspx?HelpNo=" + jhelpNo + "&IdField=hdApplyProduct2DPID&TextField=hdApplyProduct2DPDs&TextAlso=T&ShowCheckBox=1&MoreCriteria=");      // ,"_blank","toolbars=no, scrollbars, status=yes, resize, width=540, height=400");
//            jsOpenHelp( Chr(34) &  jhelpNo & Chr(34) , 'hdApplyProduct2DPDs', 'hdApplyProduct2DPID', '', '', '', '', '', '1')
//        }
	        
//		function ApplyProduct2DefectPoint()
//			{
//			    if (IsBlank(GetObjectByID('hdApplyProduct2DPID').value)) return;
//			      SetAttributeByID('btnApplyProduct2DP', '', 'click', '');
//			    //GetObjectByID('btnApplyProduct2DP').click();
//			}	

    // -------End - Apply Product for Batch wise -------------------- //

//		function OpenForm(oMode, jRowID)
//			{
////			if (<%=ddldefectRule.SelectedValue%> > 0)
//			    //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QRInspection/QualityDefTypeBatchWise.aspx?OptionID=<%=strOptionID%>&intmode=" + oMode + "&pRowID=" + jRowID + "");
//			    OpenFormParamEx(jRootPath + "/" + "QRInspection/QualityDefTypeBatchWise.aspx", "OptionID=<%=strOptionID%>&intmode=" + oMode + "&pRowID=" + jRowID, "_blank", '', '');
////            else
////                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QRInspection/QualityDefType.aspx?OptionID=<%=strOptionID%>&intmode="+oMode+"&pRowID="+jRowID+"");
////                
//			}


//			    function CheckQDSelection(jConfirmMessage)
//					    {
//					      
//					        var i, chkCount=0;
////					        if (document.Form1.chkRemAdd == null) return false;
////						    if (document.Form1.chkRemAdd.length == null)
////							        {
//								        chkCount = 1;
////							        }
////							    else
////							        {
////						                for (i=0;i<document.Form1.chkRemAdd.length;i++)
////							                {				
////								                if (document.Form1.chkRemAdd[i].checked) chkCount += 1;
////							                }	
////							        }
//				            if(chkCount < 1) 
//				                {
//				                    alert('Select Quality Defects first');
//				                    return false;
//				                }
//				       		return ConfirmMessage(jConfirmMessage);
//						    
//					    }


        </script>
    </div>
	<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<table cellspacing='0' cellpadding='1' width="100%" border="0">
                <tr class='GroupHead' style="height:22">
					<td colspan="7" style="height: 22px">Quality Checklist & Defects</td>
				</tr>
				<tr style="height:24">
			    	<td nowrap align="left" width='25%' class='questext2'>&nbsp;Defect Type&nbsp; 
			    	    <asp:dropdownlist id="ddlDefectRule" runat="server" AutoPostBack="true" Height="22" Width="160px" Font-Size="X-Small"></asp:dropdownlist>&nbsp;
				        <%
				            If Not ddlDefectRule.Visible And ddlDefectRule.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='Bold'>" & ddlDefectRule.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not ddlDefectRule.Visible Then
				                Response.Write("&nbsp;")
                            End If
				        %>
				    </td>
					<td colspan="1" align="left" class='questext2'>&nbsp;Search&nbsp;</td> 
					<td>
						<input id="txtSearch" name="txtSearch" class="InputText" type="text" runat="server" />
						<input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" runat="server" />
				        <%
				            If ddlDefectRule.Items.Count > 0 And ddlDefectRule.SelectedValue > 0 Then
				                strValue = "jsOpenReport(" & Chr(34) & "Q10" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
				                    & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				                    & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
				                    & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
				                Response.Write("<input id='btnAdvSearch' name='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
				                   & " value='Adv Search' onclick='javascript:" & strValue & "' />")
				            End If
				            %>
					</td>
                    <td noWrap align='left' class='questext2'>&nbsp;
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
                    <input type='submit' id='btnPageReload' name='btnPageReload' runat='server' value='Refresh' style='width: 0px;height: 0px;visibility:hidden' />
                    <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />
                    </td>
					<td align='right'>&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then

						        strVal1 = "onclick='OpenFormParamEx(" & Chr(34) & "QualityDefTypeBatchWise.aspx" & Chr(34) & "," & Chr(34) & "&OptionID=" & strOptionID & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");'"
						        Response.Write("&nbsp;<input id='btnAdd' name='btnAdd' class='InputButtonBorder XXSmall'" & strVal1 & " type='button' value='Add' style='WIDTH: 80px; HEIGHT: 24px' tabindex='44' />&nbsp;")
					        End If
						%>
					</td>
					<td width='80px' nowrap align='right'>
                            <cc1:C1Menu ID="mnuAdd" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                 ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                  VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
					</td>
					<td width='1%' nowrap align='right'>&nbsp;</td>
				</tr>
			</table>
            <table cellspacing='0' cellpadding='2' width='100%' border='0'>
			<%
			    FillGrid()
			%> 
			    <tr>
		
                    <%--<td colspan="6" align='right' valign='top'>
                        <input id='ButtEnable' class='InputButtonBorder XXSmall'  style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Enable' name='ButtEnable' runat='server' />
                        <input id='ButtDisable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Disable' name='ButtDisable' runat='server' />
                        <input id='ButtRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='ButtRemove' runat='server' />
                    </td>--%>
                    <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	                <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
                </tr>
            </table>

			<!---------------------------------------------------------->
			<input id="hdQDRowID" type="hidden" name="hdQDRowID" />
			<%
                    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
            %>

			<input type='text' id='hdApplyProduct2DPDs' name='hdApplyProduct2DPDs' style='WIDTH: 0px; HEIGHT: 0px' onfocus='ApplyProduct2DefectPoint()' />
            <input type='hidden' id='hdApplyProduct2DPID' name='hdApplyProduct2DPID' />
            <input id="btnApplyProduct2DP" name="btnApplyProduct2DP"  type="submit" value="Update" runat="server" style="Width: 0px; HEIGHT: 0px" />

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
