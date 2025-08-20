<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POSOHelp" CodeFile="POSOHelp.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrPOSOHelp" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link  id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
     <div id="Div1" runat="server">
		<script type="text/javascript" language="javascript">

		function selectme(param) 
			{
				if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.hdAddSOItem != null)
				    {
				        window.opener.document.Form1.hdAddSOItem.value = param;
				        window.opener.document.Form1.hdAddSOItem.focus();
				    }
				window.close();
			}
	
	    function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'COENTRY' :     // Company
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
             		case 'LR' :     // LR
            				 window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType=02&pRowID=" + jRowID + "&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;						
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }
    	    
        function Criteria()
		    {
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=226&setDefValue=<%=strParamString%>&SetText=<%=Replace(strParamText,"#","%23")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=BtnSearchGo") ;
		    }
	    function pload()
		    {
                InitJS('POSOHelp', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(760, 600, true);" & vbNewLine)
	                End If
                %>
		    }
		
		</script>
        </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
				<tr class="GroupHead" height='22'>
					<td align="left" colspan="2">&nbsp;Select Item from Sales Order&nbsp;</td>
					<td align="right" colspan="4">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
                <%
                    ' -- Customer, Buyer PO No. & Date --------------------------------------------
			    Response.Write("<tr>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;Company&nbsp;</td>")
                    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtPOHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtPOHdr.Rows(0).Item("CompanyName") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~31~16")) & " No.&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
                    Response.Write("" & dtPOHdr.Rows(0).Item("BuyerPONo") & "")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~31~16")) & " Date&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(0).Item("BuyerPODt"), intDtFormat) & "")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    ' -----------------------------------------------------------------------------

                    ' -- Vendor, PO No. & Receipt Date --------------------------------------------
                    Response.Write("<tr>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Vendor&nbsp;</td>")
                    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtPOHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtPOHdr.Rows(0).Item("VendorName") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~31~31")) & " No.&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
                    Response.Write("" & Trim(dtPOHdr.Rows(0).Item("IIPONo")) & "")
                    If dtPOHdr.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtPOHdr.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf(dtPOHdr.Rows(0).Item("Status") > 0, " /", "") & "</sup></span>")
                    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtPOHdr.Rows(0).Item("Status") = 65, "Closed", IIf(dtPOHdr.Rows(0).Item("Status") = 50, "Cancel", IIf(dtPOHdr.Rows(0).Item("Status") = 20, "On Hold", ""))) & "</sup></span>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Issue Date&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(0).Item("ReciptDate"), intDtFormat) & "")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    ' -----------------------------------------------------------------------------

                    ' -- Purchase Order Item reference --------------------------------------------
                    If Trim(dtPOHdr.Rows(0).Item("ItemID")) <> "" Then
                        Response.Write("<tr>")
                        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Item&nbsp;</td>")
                        Response.Write("<td width='68%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & Replace(Replace(Replace(dtPOHdr.Rows(0).Item("ItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br>") & "&nbsp;</td>")

                        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Item Code&nbsp;</td>")
                        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & FrontObject.removeZeros(dtPOHdr.Rows(0).Item("ItemNo"), 2) & "")
                        If Trim(dtPOHdr.Rows(0).Item("ColorDescr")) <> "" Then Response.Write("&nbsp;(" & Trim(dtPOHdr.Rows(0).Item("ColorDescr")) & ")")
                        Response.Write("&nbsp;</td>")
                        Response.Write("</tr>")
                    End If
                    ' -----------------------------------------------------------------------------
                %>
				<!----- Search, Page Combo ----------------------->
				<tr>
					<td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;Search&nbsp;</td>
					<td nowrap width="38%" class="BorderRight BorderBottom" valign="middle" >
						<input id="txtSearch" class='InputBorder' style="WIDTH: 160px" type="text" name="txtSearch" runat="server" /> 
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
						<input id="btnAdvSearch" class="InputButtonBorder XXSmall" style="width: 80px;height: 20px" type="button" value="Adv Search" name="btnAdvSearch" onclick="javascript:Criteria()" />
					</td>
					<td nowrap width="58%" colspan='4' valign="middle" class="BorderRight BorderBottom">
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
					&nbsp; 
					</td>
				</tr>
			</table>
			<%
				FillGrid()
			%>
			<input type='hidden' id = 'hdParam' name='hdParam' value='<%=strParamString%>' />
		    <input type='hidden' id = 'hdParamText' name='hdParamText' value='<%=strParamText%>' />

            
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
