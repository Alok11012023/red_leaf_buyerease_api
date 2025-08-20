<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TestReportList" CodeFile="TestReportList.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">

<head id="hdrTestReportList" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat ="server" >
    <script type="text/javascript" language="javascript">

    // ================================================================
//    	function CallForm(jGenID,jRowID, jType)
//			{
//				switch (jGenID) {
//				    case 'TRE':
//				                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TestReport/TestReportEntry.aspx?OptionID=<%=strOptionID%>&Mode=&TRID="+jRowID+"&POTnARowID="+jType+"&Param=");
//            				    break;
//            				case 'BPO':
//            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POEntry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
//            				    break;	           	
//            		case 'POI':
//            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
//            				    break;	           	
//				    default :
//			           }
//				return;
//    	    }

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smScript" runat="server"></asp:ScriptManager>
			    <table cellspacing ="0" cellpadding="0" width="100%" border="0">
				    <tr class="GroupHead" style="height:24px">
				        <td colspan="2">&nbsp;<%=strPOTypeDescr%> - Test Report&nbsp;</td>
                        <td align="right">&nbsp;
                            <%
                                If intOpenMode <> 1 Then
                                    Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:CloseME()'/>&nbsp;")
                                End If
                            %>
                        </td>
                    </tr>
				    <tr style="height:24px">
					    <td noWrap align="left" class="questext2">&nbsp;Search
						    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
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
					    <td noWrap align="right" class="questext2">&nbsp;
						    <%
						        If blnTestReport Then
						            'Response.Write("<input id='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='CallForm(" & Chr(34) & "TRE" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Trim(strPOTnARowID) & Chr(34) & ")' type='button' value='Add' name='btnPO'>&nbsp;")
						            Response.Write("<input id='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='javascript:jsCallMasterForm(" & Chr(34) & "TESTRE" & Chr(34) & "," & Chr(34) & Chr(34) & ", " & Chr(34) & Trim(strPOTnARowID) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ");' type='button' value='Add' name='btnPO' />&nbsp;")
						        End If
						    %>	
					    </td>
				    </tr>
                </table>
                
				<%
				    FillGrid()
				    If dtDtl.Rows.Count > 0 Then
				        Response.Write("<table cellspacing='0' cellpadding='1'  width='100%' border='0'>")
				        Response.Write("<tr>")
				        
				        Response.Write("<td  align='left' class='questext2'>")
				        Response.Write("&nbsp;<img alt='Passed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Passed;&nbsp;")
				        Response.Write("&nbsp;<img alt='Failed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Failed;&nbsp;")
				        Response.Write("&nbsp;<img alt='Expired' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AlertIcon) & "' />&nbsp;Expired;&nbsp;")
                        Response.Write("</td>")
				        
				        Response.Write("<td align='right' valign='top' class='questext2'>")
				        If blnTestReport Then
				            Response.Write("<input id='btnRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Remove' name='btnRemove' onclick='javascript:BulkAction();' />")
				        End If
				        Response.Write("&nbsp;</td>")
				        
				        Response.Write("</tr>")
				        Response.Write("</table>")
				    End If
				    Response.Write("<input type='hidden' id='hdTRRowID' name='hdTRRowID' />")
				    Response.Write("<input type='hidden' name='hdBulkActionParameter' id='hdBulkActionParameter' />")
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
</html>
