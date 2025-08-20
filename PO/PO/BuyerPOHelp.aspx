<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.BuyerPoHelp" CodeFile="BuyerPoHelp.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrBuyerPoHelp" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body  onload="pload()" style="margin: 0 0 0 0">
     <div id="Div1" runat ="server">
		<script type="text/javascript" language="javascript">

	        function selectme(pRowID, jErrNo) {
		        var jOpen = 0;
		        switch (jErrNo) {
		            case 1:                 // Team different
		                    if(!confirm("The team details are different than the Source PO\nDo you still want to continue?\n\n\nClick 'OK' to continue & move,\nwhereas, click 'Cancel' to view PO details.")) 
		                        jOpen = 1;
		                    break;
		            case 8:                 // Currency incorrect
		                    jOpen = 1;
		                    alert("Currency does not match!\n\nCannot move");
		                    break;
		            case 9:                 // Details missing
		                    jOpen = 1;
		                    alert("Some of the details are missing in the target PO.\n\nClick 'OK' to view PO details.");
		                    break;
		            }
		        if(jOpen==0) parent.location = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POSplitMove.aspx?OptionID=<%=strOptionID%>&POSetRowID=<%=strPOSetRowID%>&TargetPOID="+pRowID;
		            else CallForm("BPO", pRowID, "");
		    }

            function CallForm(jGenID,jRowID, jType){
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
            	    case 'MR' :     // MR
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
				    case 'TEM' :     // Team
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;
            	    case 'LR' :     // LR
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;	
                    case 'ITEM' :     // Item master
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;		
            	    case 'SET':     // Item Entry
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;	           	
                    case 'BPO' :
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&Mode=1&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            			    break;		
            	    case 'POI':
            			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            			    break;	           	
            	    case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            			    break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			            }
			    return;
    	    }

            function pload(){
                InitJS('BuyerPoHelp', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		    }
        </script>
        </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smBuyerPoHelp" runat="server"></asp:ScriptManager>
		<table cellspacing='0' cellpadding='0' width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5"><%=strPOTypeDescr%>  Help</td>
					<td noWrap align="right">
						<input id="btnClose" class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="btnClose" />&nbsp;
					</td>
				</tr>
                <%
                    ' -- Customer, Buyer PO No. & Date --------------------------------------------
                    Response.Write("<tr height='20px'>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
                    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
                    If blnShowCustomer Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtSourcePO.Rows(0).Item("CustomerName") & "</a>")
                    Else
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtSourcePO.Rows(0).Item("CompanyName") & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Buyer PO No.", "PO Ref. No.") & "&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
                    Response.Write("" & dtSourcePO.Rows(0).Item("BuyerPONo") & "")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Buyer PO Date", "PO Date") & "&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtSourcePO.Rows(0).Item("BuyerPODt"), intDtFormat, True) & "")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    ' -----------------------------------------------------------------------------

                    ' -- Vendor, PO No. & Receipt Date --------------------------------------------
                    Response.Write("<tr height='20px'>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
                    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                    If blnShowVendor Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtSourcePO.Rows(0).Item("VendorName") & "</a>")
                    Else
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtSourcePO.Rows(0).Item("CompanyName") & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;PO No.&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("pRowID") & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write(Trim(dtSourcePO.Rows(0).Item("IIPONo")) & "</a>")
                    If dtSourcePO.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSourcePO.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf(dtSourcePO.Rows(0).Item("Status") > 0, " /", "") & "</sup></span>")
                    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSourcePO.Rows(0).Item("Status") = 65, "Closed", IIf(dtSourcePO.Rows(0).Item("Status") = 50, "Cancel", IIf(dtSourcePO.Rows(0).Item("Status") = 20, "On Hold", ""))) & "</sup></span>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtSourcePO.Rows(0).Item("ReciptDate"), intDtFormat, True) & "")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    ' -----------------------------------------------------------------------------
                    
                    ' -- Item Ref - Customer, Vendor, & Delivery Date -----------------------------
                    Response.Write("<TR>")
                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & strPOSetRowID & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "</a>")
		            Response.Write("&nbsp;</td>")
		            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderRight BorderBottom'>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & strPOSetRowID & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtSourcePO.Rows(0).Item("VendorItemRef"), dtSourcePO.Rows(0).Item("CustomerItemRef")) & "</a>")
		            Response.Write("&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                    If Trim(dtSourcePO.Rows(0).Item("ItemID")) <> "" Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            Response.Write(Trim(dtSourcePO.Rows(0).Item("ItemNo")))
                        Else
                            Response.Write(FrontObject.removeZeros(dtSourcePO.Rows(0).Item("ItemNo"), 2))
                        End If
                    Else
                        Response.Write(Trim(dtSourcePO.Rows(0).Item("ItemSet")))
                    End If
                    If Trim(dtSourcePO.Rows(0).Item("ColorDescr")) <> "" Then Response.Write(" (" & Trim(dtSourcePO.Rows(0).Item("ColorDescr")) & ")")
                    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSourcePO.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtSourcePO.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtSourcePO.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;</td>")
                    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtSourcePO.Rows(0).Item("LatestDeliveryDate"), intDtFormat, True) & "")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    ' --------------------------------------------------------------------------------------------
                    
                    ' -- Customer Order Reference --------------------------------------------------
                    If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
                        Response.Write("<TR>")
                        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
                        Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderRight BorderBottom'>")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("SOID") & Chr(34) & "," & Chr(34) & dtSourcePO.Rows(0).Item("SOItemHdrID") & Chr(34) & ")' class='questions'>")
                        Response.Write(IIf(Trim(dtSourcePO.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtSourcePO.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtSourcePO.Rows(0).Item("SOID"), 3))))
                        Response.Write("</a>&nbsp;</td>")

                        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Received On&nbsp;</td>")
                        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtSourcePO.Rows(0).Item("SOReciptDate"), intDtFormat, True))
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;</td>")
                        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtSourcePO.Rows(0).Item("SODeliveryDate"), intDtFormat, True) & "")
                        Response.Write("&nbsp;</td>")
                        Response.Write("</tr>")
                    End If
                    ' --------------------------------------------------------------------------------------------

                %>
				<!-------- Team, MR, & Currency --------------------------------->
				<tr height="22">
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2' >&nbsp;Team</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("TeamDescr")) & "")%>
			        &nbsp;</td>
					<td valign="middle" noWrap align="left" class='BorderRight BorderBottom questext2'>&nbsp;M R</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("MR")) & "")%>
			        &nbsp;</td>
					<td valign="middle" noWrap align="left" class='BorderRight BorderBottom questext2'>&nbsp;Currency</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("CurrencyDescr")) & "")%>
			        &nbsp;</td>
    		    </tr> 

				<!-------- QR, QPA, & LR --------------------------------->
				<tr height="22">
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2' >&nbsp;Q R</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("QR")) & "")%>
			        &nbsp;</td>
					<td valign="middle" noWrap align="left" class='BorderRight BorderBottom questext2'>&nbsp;Q P A</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("QPA")) & "")%>
			        &nbsp;</td>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2' >&nbsp;L R</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("LR")) & "")%>
			        &nbsp;</td>
    		    </tr> 
				
				<tr height="26">
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;PO</td>
					<td valign="middle" noWrap align="left" class='BorderBottom'>
						<asp:dropdownlist id="cboPoType" runat="server" Height="22" Width="139px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
						<%
						    If CommonFxn.User.ContactType = 0 Then
						        Response.Write("<input id='btnNewPO' type='button' class='InputButtonBorder XXSmall' style='height:22px; width:60px' value='New PO' name='btnNewPO' onclick='selectme(" & Chr(34) & "NEWPO" & Chr(34) & ", 0)' />&nbsp;")
						    End If
						%>
                   </td>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Status</td>
					<td valign="middle" noWrap align="left" class='BorderBottom'>
						<asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="139px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
                   </td>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom questext2' >&nbsp;Price Term</td>
			        <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
			            <%Response.Write("" & Trim(dtSourcePO.Rows(0).Item("PriceTermDescr")) & "")%>
			        &nbsp;</td>
				</tr>
				<tr>
					<td valign="middle" noWrap align="left" class='BorderLeft BorderRight BorderBottom'>&nbsp;Serach&nbsp;</td> 
					<td valign="middle" noWrap align="left" class='BorderBottom'>
                        <input id="TxtSearch" type="text" style="width:180px" name="TxtSearch" runat="server" />
                        <input id="Btngo" type="button" class='InputButtonBorder XXSmall' value="Go" name="Btngo" runat="server" />&nbsp;
                    </td> 
					<td valign="middle" noWrap align="left" colspan="4" class='BorderLeft BorderRight BorderBottom'>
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
			    Dim strAnchorString, strErrorColor As String
			    Dim intLoop, intStartRow, intIncr, intErrorCode As Integer
			    
				If Not IsNothing(ItemTable) then
			        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			        Response.Write("<tr>")
			        Response.Write("<td class='silver XXSmall Bold BorderLeftSilver BorderTopSilver BorderRightWhite BorderBottomWhite' valign='middle' align='center' colspan='5'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01")) & " Details</td>")
			       ' Response.Write("<td class='silver XXSmall Bold BorderRightWhite BorderTopSilver BorderBottomWhite' valign='middle' align='center' colspan='2'>Buyer Details</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite BorderTopSilver BorderBottomWhite' valign='middle' align='center' colspan='5'>Team Details</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle' align='center' colspan='6'>Term Details</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td class='silver XXSmall Bold BorderLeftSilver BorderRightWhite' valign='middle' align='center'>&nbsp;</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>PO No.</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Team</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>MR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>QR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>LR</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>QPA</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Currency</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Price</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>Ship To</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightWhite' valign='middle' align='center'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "</td>")
			        Response.Write("<td class='silver XXSmall Bold BorderRightSilver' valign='middle' align='center'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
			        Response.Write("<tr'>")
			        
			        intStartRow = (intSelectedPage * intPageSize)
			        For intLoop = intStartRow To ItemTable.Rows.Count - 1
			            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

			            If Trim(ItemTable.Rows(intLoop).Item("TeamID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("MRTeam")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("QRID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("LRID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("QPAID")) = "" _
			                    Or Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) = "" Then
			                intErrorCode = 9
			            ElseIf Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) <> Trim(dtSourcePO.Rows(0).Item("CurrencyID")) Then
			                intErrorCode = 8
			            ElseIf Trim(ItemTable.Rows(intLoop).Item("TeamID")) <> Trim(dtSourcePO.Rows(0).Item("TeamID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("MRTeam")) <> Trim(dtSourcePO.Rows(0).Item("MRTeam")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("QRID")) <> Trim(dtSourcePO.Rows(0).Item("QRID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("LRID")) <> Trim(dtSourcePO.Rows(0).Item("LRID")) _
			                      Or Trim(ItemTable.Rows(intLoop).Item("QPAID")) <> Trim(dtSourcePO.Rows(0).Item("QPAID")) Then
			                intErrorCode = 1
			            Else
			                intErrorCode = 0
			            End If

			            strAnchorString = "javascript:selectme(" & Chr(34) & ItemTable.Rows(intLoop).Item("pRowID") & Chr(34) & "," & intErrorCode & ")"
			            Response.Write("<tr>")

			            ' Icon
			            Response.Write("<td align='center' valign='top' class='BorderLeftSilver BorderRight BorderBottom'>")
			            Dim strValue, strValue2 As String
			            strValue = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
			            strValue2 = FrontObject.PurchaseOrderStatus(Val(ItemTable.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
			            Response.Write("&nbsp;<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
			            Response.Write("&nbsp;</td>")


			            ' PO No
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("IIPoNo")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Recipt Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ReciptDate")) Then
			                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(ItemTable.Rows(intLoop).Item("ReciptDate"), intDtFormat, True, False) & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Buyer PONo
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("BuyerPoNo")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Buyer PO Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("BuyerPoDt")) Then
			                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(ItemTable.Rows(intLoop).Item("BuyerPoDt"), intDtFormat, True, False) & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")
						
			            ' Team
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("TeamID")) <> Trim(dtSourcePO.Rows(0).Item("TeamID")), "ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("TeamDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team MR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("MRTeam")) <> Trim(dtSourcePO.Rows(0).Item("MRTeam")), "ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("MR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team QR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("QRID")) <> Trim(dtSourcePO.Rows(0).Item("QRID")), " ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("QR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team LR
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("LRID")) <> Trim(dtSourcePO.Rows(0).Item("LRID")), "ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("LR")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Team QPA
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("QPAID")) <> Trim(dtSourcePO.Rows(0).Item("QPAID")), "ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("QPA")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Currency
			            strErrorColor = IIf(Trim(ItemTable.Rows(intLoop).Item("CurrencyID")) <> Trim(dtSourcePO.Rows(0).Item("CurrencyID")), "ErrorMessage", "questions")
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='" & strErrorColor & "'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("CurrencyDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Price Term
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("PriceTermDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")

			            ' Ship Mode
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(ItemTable.Rows(intLoop).Item("ShipToDescr")) & "</a>&nbsp;")
			            Response.Write("</td>")
			            
			            ' Delivery Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("DeliveryDate")) Then
			                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(ItemTable.Rows(intLoop).Item("DeliveryDate"), intDtFormat, True, False) & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Confirm Date
			            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ConfirmDate")) Then
			                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(ItemTable.Rows(intLoop).Item("ConfirmDate"), intDtFormat, True, False) & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            ' Ex-Factory Date
			            Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderBottom'>")
			            If Not IsDBNull(ItemTable.Rows(intLoop).Item("ExFactory")) Then
			                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(ItemTable.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "</a>")
			            Else
			                Response.Write("&nbsp;")
			            End If
			            Response.Write("</td>")

			            Response.Write("</tr>")
			            intIncr += 1
			        Next
			        Response.Write("<tr>")
			        Response.Write("   <td nowrap colspan='16' align='left' class='BorderTopSilver questext2'>")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon) & "' />" _
			            & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
			        Response.Write("    </td>")
			        Response.Write("</tr>")
			        Response.Write("</table>")
			%>
			<%Else%>
			    <table width="100%" height="50%">
				    <tr>
					    <td align="center">
					        <font style="FONT-WEIGHT: bold; FONT-SIZE: larger; COLOR: red; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: normal">No Data found....</font>
					    </td>
				    </tr>
			    </table>
			<%End if%>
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
