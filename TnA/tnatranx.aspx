<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnATranx" CodeFile="TnATranx.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
   <div id="Div1" runat ="server" >
     <script language="javascript">  
        function selectDate(jDateType, jDateValue, jIdx)
        {
            var rdObj = eval('document.Form1.rdDt' + jDateType);
            if(rdObj != null && rdObj[jIdx] != null) rdObj = rdObj[jIdx];
            if(rdObj != null) rdObj.checked = true;
            
            if(jDateType==1)
                    {
                        document.Form1.txtEndDt.value = jDateValue;
                        document.Form1.hdEndDt.value = document.Form1.txtEndDt.value;
                    }
                else
                    {
                        document.Form1.txtStartDt.value = jDateValue;
                        document.Form1.hdStartDt.value = document.Form1.txtStartDt.value;
                    }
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
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }

	function callSubmit()
		{
			<%
			    If intTnAStatus > 0 Then
                    Dim strDeliveryTargetLimit, strDeliveryTargetCaption as String
                    If Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                        strDeliveryTargetCaption = "Extended Delivery Date"
                        strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt"))
                    Else
                        strDeliveryTargetCaption = "Confirmed Delivery Date"
                        strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt"))
                    End If
			        '' Check If End Date is less than Extended Date or Confirm Delivery Date
                    Response.Write("var jDayDiff = compareDateV5(document.Form1.txtEndDt.value, '" & strDeliveryTargetLimit & "', 0);" & vbNewLine)
                    Response.Write("if(jDayDiff > 0) {" & vbNewLine)
                    Response.Write("alert('Cannot Target Delivery beyond " & strDeliveryTargetCaption & "');" & vbNewLine)
                    Response.Write("document.Form1.txtEndDt.focus();" & vbNewLine)
                    Response.Write("return false;" & vbNewLine)
                    Response.Write("}" & vbNewLine)
			    
			        '' Check If End Date is less than Start Date
                    Response.Write("var jDayDiff = compareDateV5(document.Form1.txtStartDt.value, document.Form1.txtEndDt.value,0);" & vbNewLine)
                    Response.Write("if(jDayDiff > 0) {" & vbNewLine)
                    Response.Write("alert('End Date cannot be earlier than the start date');" & vbNewLine)
                    Response.Write("document.Form1.txtEndDt.focus();" & vbNewLine)
                    Response.Write("return false;" & vbNewLine)
                    Response.Write("}" & vbNewLine)
			        Response.Write("document.Form1.btnUpdate.click();" & vbNewLine)
			    Else
			        Response.Write("document.Form1.submit();" & vbNewLine)
			    End If
			 %>
			return true;
		}

	function Close()
		{
			window.close(); 
		}
	function pload()
		{
            InitJS('POTNAGENERATE', TnATranx, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		    if(document.Form1.rdDt0 != null && IsBlank('<%=strStartDate%>'))
		        {
		            if(document.Form1.rdDt0.length != null )
		                    document.Form1.rdDt0[0].click();
			            else document.Form1.rdDt0.click();
			    }
		    if(document.Form1.rdDt1 != null && IsBlank('<%=strEndDate%>'))
		        {
		            if(document.Form1.rdDt1.length != null )
		                    document.Form1.rdDt1[0].click();
			            else document.Form1.rdDt1.click();
			    }
		}
        </script>
   </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<%
			    Dim intRowspan As Integer
		        Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

			    If intParentID = 0 Then
			        Response.Write("<tr class='GroupHead' height='20'>")
			        Response.Write("<td colspan='" & IIf(blnShowImage, "9", "5") & "'>&nbsp;" & IIf(Trim(strContextString) = "", "Activity Calendar", Trim(strContextString)) & "</td>")
			        Response.Write("<td align='right'>")
			        Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'>&nbsp;")
			        Response.Write("</td>")
			        Response.Write("</tr>")
			    End If

                ' -- Customer, Buyer PO No. & Date --------------------------------------------
			    Response.Write("<tr>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
			    If blnShowCustomer Then
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CustomerName") & "</a>")
			    Else
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
			    End If
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
			    Response.Write("" & dtContextInfo.Rows(0).Item("BuyerPONo") & "")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "")
			    Response.Write("&nbsp;</td>")
			    
			    If blnShowImage Then
			        intRowspan = 4
			        If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then intRowspan += 1
			        If Trim(dtContextInfo.Rows(0).Item("TnAID")) <> "" Then intRowspan += 1
			        
			        Response.Write("<td rowspan='"& intRowspan &"' colspan='4' width='25%' align='center' valign='center' class='BorderRight'>")

			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
			      & "Images\" & Trim(dtContextInfo.Rows(0).Item("ImageName"))
			        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
			               "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
			               "&Width=180&Height=150"
			        Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
			    Else : Response.Write("&nbsp;")
			    End If
			    Response.Write("</td>")
			    
			    Response.Write("</tr>")
			    ' -----------------------------------------------------------------------------

			    ' -- Vendor, PO No. & Receipt Date --------------------------------------------
			    Response.Write("<tr>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
			    If blnShowVendor Then
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorName") & "</a>")
			    Else
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
			    End If
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & ")' class='AncHomePage'>" & Trim(dtContextInfo.Rows(0).Item("IIPONo")) & "</a>")
			    If dtContextInfo.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf((Not IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") > 0) Or (IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") < 70), " /", "") & "</sup></span>")
			    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POStatus") = 70, "Approved", IIf(dtContextInfo.Rows(0).Item("POStatus") = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup></span>")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "")
			    Response.Write("&nbsp;</td>")
			    
			    Response.Write("</tr>")
			    ' -----------------------------------------------------------------------------

			    ' -- Set Description & Set Qty ------------------------------------------------
			    If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then
			        Response.Write("<tr>")
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
			        Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			        If Trim(dtContextInfo.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SetItemID") & Chr(34) & ")' class='questions'>")
			        If Trim(dtContextInfo.Rows(0).Item("SetItemID")) = "" Then
			            Response.Write(dtContextInfo.Rows(0).Item("ItemSet"))
			        Else
			            Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2))
			        End If
			        If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")")
			        Response.Write("</a>&nbsp;</td>")
			            
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>Quantity</a>")
			        Response.Write("&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
			        Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty"), "##,##0") & "")
			        Response.Write("&nbsp;</td>")
			        Response.Write("</tr>")
			    End If

			    ' -----------------------------------------------------------------------------

			    ' -- Item Ref - Customer, Vendor, & UPC ---------------------------------------
			    Response.Write("<tr>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "</a>")
			    Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                   & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtContextInfo.Rows(0).Item("HotStatus"))) & "' " _
                   & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtContextInfo.Rows(0).Item("ItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                   & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
			    Response.Write("&nbsp;</td>")
			    Response.Write("<td nowrap align='left' valign='middle' " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='38%'", "width='68%' colspan='3'") & " class='BorderRight BorderBottom questext2'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtContextInfo.Rows(0).Item("VendorItemRef"), dtContextInfo.Rows(0).Item("CustomerItemRef")) & "</a>")
			    Response.Write("&nbsp;</td>")

			    If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

			        If Trim(dtContextInfo.Rows(0).Item("SOItemDtlID")) <> "" Then
			            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SOID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SOItemHdrID") & Chr(34) & ")' class='questions'>")
			            Response.Write(IIf(Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SOID"), 3))))
			            If Not IsDBNull(dtContextInfo.Rows(0).Item("SODeliveryDate")) Then
			                Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SODeliveryDate")))
			            ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("SOReciptDate")) Then
			                Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SOReciptDate")))
			            End If
			            Response.Write("</a>")
			        End If
			        Response.Write("&nbsp;</td>")
			    ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</a>")
			        Response.Write("&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorItemRef") & "</a>")
			        Response.Write("&nbsp;</td>")
			    End If
                
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>BarCode</a>")
			    Response.Write("&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("UPCNo") & "</a>")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</tr>")
			    ' -----------------------------------------------------------------------------

			    ' -- Item Description & Qty ---------------------------------------------------
			    Response.Write("<tr>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Item Description&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("ItemDescr") & "</a>")
			    Response.Write("&nbsp;</td>")
		        
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
			    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			        Response.Write(Trim(dtContextInfo.Rows(0).Item("ItemNo")))
			    Else
			        Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2))
			    End If
			    If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & ")")
			    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
			    Response.Write("</a>&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>Item Qty</a>")
			    Response.Write("&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "##,##0") & "")
			    Response.Write("&nbsp;</td>")
			    
			    Response.Write("</tr>")
			    ' -----------------------------------------------------------------------------

			    ' -- Production Route & Calendar Days -----------------------------------------
			    If Trim(dtContextInfo.Rows(0).Item("TnAID")) <> "" Then
			        Response.Write("<tr>")
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Production Route&nbsp;</td>")
			        Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("TnAID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("TnADescr") & "</a>")
			        Response.Write("&nbsp;</td>")
    		        
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Calendar Days&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
			        Response.Write("" & Format(dtContextInfo.Rows(0).Item("TnADays"), "##,##0") & "")
			        Response.Write("&nbsp;</td>")
			        
			        Response.Write("</tr>")
			    End If
			    ' -----------------------------------------------------------------------------


			    Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
			    Response.Write("</table>")
		        
		        
			    Select Case intTnAStatus
			        Case -1             ' TnA Template missing
			            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			            Response.Write("<tr height='26'>")
			            Response.Write("<td align=center valign=bottom class='ErrorMessage'>")
			            Response.Write("Production Route and/or Time & Activity Calendar Template is not defined.")
			            Response.Write("</td></tr>")
			            Response.Write("<tr><td class='FourPX'>&nbsp;</td></tr>")

			            Response.Write("<tr>")
			            Response.Write("<td align=center valign=bottom>")
			            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Click here to define the Template' onclick='CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 240px; HEIGHT: 20px'>")
			            Response.Write("</td></tr>")
			            Response.Write("<tr><td class='FourPX GroupBorderBottom'>&nbsp;</td></tr>")

			            Response.Write("<tr><td class='NinePX'>&nbsp;</td></tr>")

			            Response.Write("<tr>")
			            Response.Write("<td align=center valign=bottom>")
			            Response.Write("<A class='AncHomePage' href='javascript:callSubmit()'>Once you are done with the Template, Refresh the page to proceed further</a>")
			            Response.Write("</td></tr>")
			            Response.Write("<tr><td class='FourPX GroupBorderBottom'>&nbsp;</td></tr>")

			            Response.Write("</table>")

			        Case 1              ' Generate TnA 
			            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			            
			            Response.Write("<tr class='GroupHead'>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=middle>&nbsp;Start&nbsp;</td>")
			            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=middle>&nbsp;End&nbsp;</td>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("</tr>")

			            Response.Write("<tr>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=Top>")
			            PutDateSelection(0)
			            Response.Write("</td>")
			            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=Top>")
			            PutDateSelection(1)
			            Response.Write("</td>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("</tr>")

			            Response.Write("<tr>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=middle class='ErrorMessage'>")
			            Response.Write("<table cellSpacing='0' cellPadding='0' width='100%' border='0'>")
			            Response.Write("<tr>")
			            Response.Write("<td nowarp width='40%' align='right' valign=middle class='ErrorMessage'>Specify Start Date:&nbsp;</td>")
			            Response.Write("<td nowarp width='60%' align='left' valign=middle class='ErrorMessage'>")
			            Response.Write(FrontObject.GetC1DateTextHTML("txtStartDt", "hdStartDt", strStartDate, , intMode > 0, False))
			            Response.Write("</td>")
			            Response.Write("</tr></table>")
			            Response.Write("</td>")
			            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
			            Response.Write("<td width='45%' align=center valign=middle class='ErrorMessage'>")
			            Response.Write("<table cellSpacing='0' cellPadding='0' width='100%' border='0'>")
			            Response.Write("<tr>")
			            Response.Write("<td nowarp width='40%' align='right' valign=middle class='ErrorMessage'>Delivery Target:&nbsp;</td>")
			            Response.Write("<td nowarp width='60%' align='left' valign=middle class='ErrorMessage'>")
			            Response.Write(FrontObject.GetC1DateTextHTML("txtEndDt", "hdEndDt", strEndDate, , intMode > 0, True))
			            Response.Write("</td>")
			            Response.Write("</tr></table>")
			            Response.Write("</td>")
			            Response.Write("<td width='3%'>&nbsp;</td>")
			            Response.Write("</tr>")

			            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "9", "5") & "' class='FourPX BorderTop'>&nbsp;</td></tr>")

			            Response.Write("<tr>")
			            Response.Write("<td colspan='" & IIf(blnShowImage, "9", "5") & "' align=center valign=bottom>")
			            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Click here to Generate Time & Activity Calendar' onclick='callSubmit()' class='InputButtonBorder XXSmall' style='WIDTH: 360px; HEIGHT: 20px' " & IIf(intMode > 0, "", " disabled ") & ">")
			            Response.Write("</td></tr>")
			            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "9", "5") & "' class='FourPX GroupBorderBottom'>&nbsp;</td></tr>")
			            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "9", "5") & "' class='silver XXSmall Italic' height='20'>&nbsp;All dates are in dd-MMM-yyyy Format&nbsp;</td></tr>")

			            Response.Write("</table>")
			    End Select
			%>
			<% If lblErrorMsg.Visible Then %>
			<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			<% End If %>

			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px; visibility: hidden" />
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
		</form>
	</body>
</html>
