<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TestReportEntry" CodeFile="TestReportEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="javascript:pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" encType="multipart/form-data" runat="server" >
            <table cellSpacing='0' cellPadding='2' width='100%' border='0'>
	        <%
	            ' ========= Context String =============================================================================================
	            Response.Write("<tr class='GroupHead' height='20'>")
		        Response.Write("<td colspan='5'>&nbsp;" & strPOTypeDescr & "Test Report&nbsp;<span class='GroupHead Bold'><sup>" & IIf(dtDtl.Rows(0).Item("TestStatus") = 1, "Failed", "") & "</sup></span></td>")
		        Response.Write("<td align='right'>")
		        Response.Write("<input id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose'>&nbsp;")
		        Response.Write("</td>")
		        Response.Write("</tr>")

		        ' -- Customer, Buyer PO No. & Date --------------------------------------------
		        Response.Write("<tr>")
		        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
		        Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
                If blnShowCustomer Then
	                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions Bold'>" & dtDtl.Rows(0).Item("Customer") & "</a>")
                Else
	                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions Bold'>" & dtDtl.Rows(0).Item("CompanyName") & "</a>")
                End If
		        Response.Write("&nbsp;</td>")

	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.&nbsp;</td>")
		        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
	            Response.Write("" & dtDtl.Rows(0).Item("BuyerPONo") & "")
		        Response.Write("&nbsp;</td>")

	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date&nbsp;</td>")
		        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
	            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("BuyerPODt"), intDtFormat) & "")
		        Response.Write("&nbsp;</td>")
		        Response.Write("</tr>")
		        ' -----------------------------------------------------------------------------

	            ' -- Vendor, PO No. & Receipt Date --------------------------------------------
	            Response.Write("<TR>")
	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
	            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                If blnShowVendor Then
    	                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtDtl.Rows(0).Item("Vendor") & "</a>")
    	             Else
    	                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions Bold'>" & dtDtl.Rows(0).Item("CompanyName") & "</a>")
    	             End If
    	             Response.Write("&nbsp;</td>")

    	             Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
    	             Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
    	             Response.Write(Trim(dtDtl.Rows(0).Item("IIPONo")) & "</a>")
    	             Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtDtl.Rows(0).Item("POStatus") = 65, "Closed", IIf(dtDtl.Rows(0).Item("POStatus") = 50, "Cancel", "")) & "</sup></span>")
    	             Response.Write("&nbsp;</td>")

    	             Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
    	             Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
    	             Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ReciptDate")) & "")
    	             Response.Write("&nbsp;</td>")
    	             Response.Write("</tr>")
    	             ' -----------------------------------------------------------------------------

    	             ' -- Set Description & Set Qty ------------------------------------------------
    	             If dtDtl.Rows(0).Item("ItemID") <> Trim(dtDtl.Rows(0).Item("SetItemID")) Then
    	                 Response.Write("<tr>")
    	                 Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
    	                 Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
    	                 If Trim(dtDtl.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("SetItemID") & Chr(34) & ")' class='questions'>")
    	                 If Trim(dtDtl.Rows(0).Item("SetItemID")) = "" Then
    	                     Response.Write(dtDtl.Rows(0).Item("ItemSet"))
    	                 Else
    	                     Response.Write(FrontObject.removeZeros(dtDtl.Rows(0).Item("SetItemNo"), 2))
    	                 End If
    	                 If Trim(dtDtl.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtDtl.Rows(0).Item("SetColorDescr")) & ")")
    	                 Response.Write("</a>&nbsp;</td>")

    	                 Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Quantity&nbsp;</td>")
    	                 Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
    	                 Response.Write("" & Format(dtDtl.Rows(0).Item("SetQty"), "##,##0") & "")
    	                 Response.Write("&nbsp;</td>")
    	                 Response.Write("</tr>")
    	             End If
    	             ' -----------------------------------------------------------------------------
    	             ' -- Item Ref - Customer, Vendor, & Delivery Date -----------------------------
    	             Response.Write("<TR>")
    	             Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
	            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, "Vendor Ref.", "Customer Ref.") & "</a>")
    	             Response.Write("&nbsp;</td>")
    	             Response.Write("<td nowrap align='left' valign='middle' " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='38%'", "width='68%' colspan='3'") & " class='BorderRight BorderBottom'>")
	            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtDtl.Rows(0).Item("VendorItemRef"), dtDtl.Rows(0).Item("CustomerItemRef")) & "</a>")
    	             Response.Write("&nbsp;</td>")

    	             If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
    	                 Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
    	                 Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

    	                 If Trim(dtDtl.Rows(0).Item("SOItemDtlID")) <> "" Then
	                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("SOID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("SOItemHdrID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
    	                     Response.Write(IIf(Trim(dtDtl.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtDtl.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtDtl.Rows(0).Item("SOID"), 3))))
    	                     If Not IsDBNull(dtDtl.Rows(0).Item("SODeliveryDate")) Then
    	                         Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("SODeliveryDate"), intDtFormat))
    	                     ElseIf Not IsDBNull(dtDtl.Rows(0).Item("SOReciptDate")) Then
    	                         Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("SOReciptDate"), intDtFormat))
    	                     End If
    	                     Response.Write("</a>")
    	                 End If
    	                 Response.Write("&nbsp;</td>")
    	             ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
    	                 Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
	                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>Vendor Ref.</a>")
    	                 Response.Write("&nbsp;</td>")
    	                 Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>" & dtDtl.Rows(0).Item("VendorItemRef") & "</a>")
    	                 Response.Write("&nbsp;</td>")
    	             End If

    	             Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Delivery Date&nbsp;</td>")
    	             Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
    	             Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DeliveryDt")) & "")
    	             Response.Write("&nbsp;</td>")
    	             Response.Write("</TR>")
    	             ' -----------------------------------------------------------------------------

    	             ' -- Item Description & Confirmed Delivery ---------------------------------------------------
    	             Response.Write("<tr>")
    	             Response.Write("<td width='2%' rowspan='2' nowrap align='left' valign='Top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Description&nbsp;</td>")
    	             Response.Write("<td width='38%' rowspan='2' nowrap align='left' valign='Top' class='BorderRight BorderBottom'>")
    	             Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>" & dtDtl.Rows(0).Item("ItemDescr") & "</a>")
    	             Response.Write("&nbsp;</td>")
		        
    	             Response.Write("<td width='2%' nowrap align='left' valign='Top' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
    	             Response.Write("<td width='28%' nowrap align='left' valign='Top' class='BorderRight BorderBottom'>")
	            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions Bold'>")
	            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
	                Response.Write(Trim(dtDtl.Rows(0).Item("ItemNo")))
	            Else
	                Response.Write(FrontObject.removeZeros(dtDtl.Rows(0).Item("ItemNo"), 2))
	            End If
	            If Trim(dtDtl.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtDtl.Rows(0).Item("ItemColorDescr")) & ")")
	            Response.Write("</a>&nbsp;</td>")

	            Response.Write("<td width='2%' nowrap align='left' valign='Top' class='BorderRight BorderBottom questext2'>&nbsp;Conf. Delivery &nbsp;</td>")
	            Response.Write("<td width='28%' nowrap align='left' valign='Top' class='BorderRight BorderBottom'>")
	            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ConfirmDelDt")) & "")
	            Response.Write("&nbsp;</td>")
	            Response.Write("</tr>")
	            ' -----------------------------------------------------------------------------

	            ' -- Qty & Ex Factory ---------------------------------------------------
	            Response.Write("<tr>")
	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Item Qty&nbsp;</td>")
	            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	            Response.Write("" & Format(dtDtl.Rows(0).Item("SetQty") * dtDtl.Rows(0).Item("QtySet"), "##,##0") & "")
	            Response.Write("&nbsp;</td>")

	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Ex-Factory&nbsp;</td>")
	            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ExFactory")) & "")
	            Response.Write("&nbsp;</td>")
	            Response.Write("</tr>")
	            ' -----------------------------------------------------------------------------			        

	            ' -- Activity, Retention Period, End Date -------------------------------------
	            Response.Write("<tr>")
	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Activity&nbsp;</td>")
	            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
	            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("PODtlRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='questions Bold'>" & dtDtl.Rows(0).Item("Activity") & "</a>")
	            Response.Write("&nbsp;</td>")
        		        
	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Retn Period&nbsp;</td>")
	            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	            Response.Write("" & Format(dtDtl.Rows(0).Item("RetnPeriod"), "##,##0") & " months")
	            Response.Write("<input type='hidden' name='hdRetnPeriod' id='hdRetnPeriod' value='" & Format(dtDtl.Rows(0).Item("RetnPeriod"), "##,##0") & "' />")
	            Response.Write("&nbsp;</td>")
	            
	            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;End Date&nbsp;</td>")
	            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
	            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("EndDt")) & "")
	            Response.Write("&nbsp;</td>")
	            Response.Write("</tr>")
	            ' -----------------------------------------------------------------------------			        

	            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
	            ' ======================================================================================================================

	            ' ========= Test Report Details ========================================================================================

	            ' -- Activity, Retention Period, End Date -------------------------------------
	            Response.Write("<tr class='GroupHead' height='20'>")
	            Response.Write("<td colspan='6'>&nbsp;Test Report Details&nbsp;</td>")
	            Response.Write("</tr>")
	            ' -----------------------------------------------------------------------------			        
	        %>
			<%If lblErrorMsg.Visible Or btnUpdate.Visible Then%>
			    <tr>
				    <td align="center" nowrap valign="middle" colspan="5">
    					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				    </td>
				    <td align="right" nowrap valign="middle">
				        <input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 66px; height: 20px" type="submit" value="Update" name="btnUpdate" runat="server" />
					    &nbsp;
				    </td>
			    </tr>
			<%End If %>

            <!------------ Title & Browse ------------------------------------------------>
			<tr>
			    <td nowrap width="1%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom BorderTop questext2">&nbsp;Report&nbsp;
			    <%
			        'File Icon
			        Dim strFile, strFile1 as String
			        If Trim(dtDtl.Rows(0).Item("FileExtn")) <> "" Then
			            If Trim(dtDtl.Rows(0).Item("FileIcon")) <> "" Then
			                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtDtl.Rows(0).Item("FileIcon"))
			            Else
			                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
			            End If
			            'strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TestReport/" & Trim(dtDtl.Rows(0).Item("pRowID")) & "." & Trim(dtDtl.Rows(0).Item("FileExtn"))			            
			            strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                        "DownloadFile.aspx?FileName=Output/TestReport/" & Trim(dtDtl.Rows(0).Item("pRowID")) & "." & Trim(dtDtl.Rows(0).Item("FileExtn")) & "&PathToken=" & _
                        Trim(dtDtl.Rows(0).Item("ImagePathID"))
			            Response.Write("<IMG style='CURSOR: pointer' alt='View Test Report' src='" & strFile & "' onclick='window.open(" & Chr(34) & strFile1 & Chr(34) & ")'>")
			        End If
			    %>
			    </td>
			    <td align="left"  colspan="4" nowrap valign="middle"  class="BorderTop BorderBottom questext2">
			       <%Response.Write("<input id='txtTestReportName' name='txtTestReportName' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("TestReportName"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder questext2' style='width:100%' />")%> 
				</td>
			    <td nowrap width='1%' align="right" valign="middle" class="BorderTop BorderRight BorderBottom questext2">
				    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder questext2" onchange='putfilepath()' style="width:70px; height: 20px" />
			        &nbsp;
			    </td>
			</tr>
            <!---------------------------------------------------------------------------->
            
            <!-- Test Status, Test Date, Valid Upto -------------------------------------->
            <tr>
                <td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Status&nbsp;</td>
                <td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
                    <%
                        Response.Write(FrontObject.BuildHTMLRadioList("Pass~0|Fail~1", "TestStatus", Val(dtDtl.Rows(0).Item("TestStatus")), intMode > 0, "", "", True))
                    %>
                </td>
    		        
                <td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Test Date&nbsp;</td>
                <td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
					<%
					    Response.Write(FrontObject.GetC1DateTextHTML("txtTestDt", "hdTestDt", CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("TestDt")), 0 , intMode > 0, True, 0, True, "CalcValidUpto()"))
					    Response.Write("<input id='hdTestDt2' name='hdTestDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("TestDt")) & "' />")
					%>
                </td>
            
            
                <td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Valid Upto&nbsp;</td>
                <td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
					<%
					    Response.Write(FrontObject.GetC1DateTextHTML("txtValidUpto", "hdValidUpto", CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ValidUpto")), , intMode > 0, True))
					%>
                </td>
            </tr>
            <!---------------------------------------------------------------------------->
            
            <!------------ Summary ------------------------------------------------------->
            <tr>
			   <td align="left" nowrap  valign="top" class="BorderLeft BorderRight BorderBottom questext2" width="1%">&nbsp;Summary&nbsp;</td>
			   <td align="left" colspan="5" nowrap valign="middle"  class="BorderRight BorderBottom questext2" width="99%">
			       <%Response.Write("<TEXTAREA id='txtTestRemarks' name='txtTestRemarks' rows='5' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' TabIndex='24'>" & Replace(Trim(dtDtl.Rows(0).Item("TestRemarks")), "'", "&#39;") & "</TEXTAREA>")%>
			   </td>
			</tr>
			<tr><td colspan="6" class="FourPX">&nbsp;</td></tr>	
			<tr>
			    <td colspan="6" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
			</tr>	
		</table>
		<input type="hidden" name="hdTRID" id="hdTRID" value="<%=Trim(strTRID)%>" />
        <asp:ScriptManager ID="ScriptManager1" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
		</form>
	</body>
</HTML>
