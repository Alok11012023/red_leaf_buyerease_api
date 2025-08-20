<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POItemDlyExtn" CodeFile="POItemDlyExtn.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOItemDlyExtn" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat = "server">
    <script type="text/javascript" language="javascript">  
    function RemoveLastExtension()
        {
            <%
                If dtDlyExtnLog.Rows.Count > 1 Then
                    Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "', '" & CommonFxn.DateCheck.DateToString(dtDlyExtnLog.Rows(dtDlyExtnLog.Rows.Count-2).Item("ExtendedDt")) & "', 0) > 0) {" & vbNewLine)
                        Response.Write("alert('The TnA End Date " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & " should not be later than the now applicable Extended Date, which is " & CommonFxn.DateCheck.DateToString(dtDlyExtnLog.Rows(dtDlyExtnLog.Rows.Count-2).Item("ExtendedDt")) & "');" & vbNewLine)
                        Response.Write("return;" & vbNewLine)
                    Response.Write("}" & vbNewLine)
                Else
                    Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "', '" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "', 0) > 0) {" & vbNewLine)
                        Response.Write("alert('The TnA End Date " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & " should not be later than the now applicable Confirmed Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "');" & vbNewLine)
                        Response.Write("return;" & vbNewLine)
                    Response.Write("}" & vbNewLine)
                End If
                Response.Write("if(!confirm('The actions shall remove the last extension of " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & ".\n\nAre you sure to cntinue?')) return;" & vbNewLine)
            %>
            document.Form1.btnDelete.click();
        }
    function ExtentionFeed(jMode)
        {
            document.all.tblAsk.style.display = ( (jMode==0) ? "none" : "");
//            document.all.tblAsk.style.visibility = ( (jMode==0) ? "hidden" : "visible");
            document.all.tblDo.style.visibility = ( (jMode==0) ? "visible" : "hidden");
            if (jMode==0) document.Form1.txtNowExtendedDt.focus();
        }
    function ExtendNow()
        {
            var jExtended = false, jExDate='';
            // Validate Dates
                <%
			        '' Check If Extended Date is not less than Last Extension or Confirmed Delivery Date 
			        If Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                        Response.Write("jExDate = '" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "';" & vbNewLine)
                        Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "', document.Form1.txtNowExtendedDt.value, 0) > 0) {" & vbNewLine)
                            Response.Write("alert('Revised Extention cannot be earlier than the last Extended Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "');" & vbNewLine)
                            Response.Write("document.Form1.txtNowExtendedDt.focus()" & vbNewLine)
                            Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                        Response.Write("jExtended = compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "', document.Form1.txtNowExtendedDt.value, 0) < 0;" & vbNewLine)
			        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then
                        Response.Write("jExDate = '" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "';" & vbNewLine)
                        Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "', document.Form1.txtNowExtendedDt.value, 0) > 0) {" & vbNewLine)
                            Response.Write("alert('Revised Extention cannot be earlier than the Confirmed Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "');" & vbNewLine)
                            Response.Write("document.Form1.txtNowExtendedDt.focus()" & vbNewLine)
                            Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                        Response.Write("jExtended = compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "', document.Form1.txtNowExtendedDt.value, 0) < 0;" & vbNewLine)
			        End If

			        '' Check If Ex Factory is not less than Ex Factory Date 
			        If Not IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then
                        Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")) & "', document.Form1.txtNowExFactory.value, 0) > 0) {" & vbNewLine)
                            Response.Write("alert('Revised Ex-Factory cannot be earlier than the last Ex-Factory Date, which is " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")) & "');" & vbNewLine)
                            Response.Write("document.Form1.txtNowExFactory.focus()" & vbNewLine)
                            Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                        Response.Write("if(!jExtended) jExtended = compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")) & "', document.Form1.txtNowExFactory.value, 0) < 0;" & vbNewLine)
			        End If

			        '' Check If ShipTargetDt is not less than ShipTargetDt Date 
			        If Not IsDBNull(dtItemHdr.Rows(0).Item("ShipTargetDt")) Then
                        Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")) & "', document.Form1.txtNowShipTargetDt.value, 0) > 0) {" & vbNewLine)
                            Response.Write("alert('Revised " & strShipTargetDtCaption & " cannot be earlier than the last "& strShipTargetDtCaption &" Date, which is " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")) & "');" & vbNewLine)
                            Response.Write("document.Form1.txtNowShipTargetDt.focus()" & vbNewLine)
                            Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                        Response.Write("if(!jExtended) jExtended = compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")) & "', document.Form1.txtNowShipTargetDt.value, 0) < 0;" & vbNewLine)
			        End If

                    Response.Write("if(!jExtended) {" & vbNewLine)
                        Response.Write("alert('Revise at least of the dates - Delivery Date or Ex Factory');" & vbNewLine)
                        Response.Write("document.Form1.txtNowExtendedDt.focus()" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                    Response.Write("}" & vbNewLine)

			        '' Calculate Permissible Extension Limit
                    Response.Write("var jShipDays = DateDifferenceV5(jExDate, '" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate")) & "', 0);" & vbNewLine)
                    Response.Write("jShipDays = getInteger((jShipDays * " & CommonFxn.Company.Company.Item("ExtensionPage") & ")/100);" & vbNewLine)
                    Response.Write("jExDate = jsDateAdd(jExDate, jShipDays, 0, 0);" & vbNewLine)

			        '' Check If Extended Delivery Date is beyond Permissible Extension Limit
                    Response.Write("if(compareDateV5(document.Form1.txtNowExtendedDt.value, jExDate, 0) > 0) {" & vbNewLine)
                        Response.Write("alert('Delivery Extension Date cannot be beyond the Permissible Extension Limit of ' + jShipDays + '');" & vbNewLine)
                        Response.Write("document.Form1.txtNowExtendedDt.focus()" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                    Response.Write("}" & vbNewLine)
                    
			        '' Check If Extension reason is specified
                    Response.Write("if(IsBlank(document.Form1.txtExtnRemarks.value)) {" & vbNewLine)
                        Response.Write("alert('Please specify some reason for the Extension');" & vbNewLine)
                        Response.Write("document.Form1.txtExtnRemarks.focus()" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                    Response.Write("}" & vbNewLine)

                %>
                document.Form1.btnUpdate.click();
                return true;
        }
        
	function callSubmit()
		{
		    var jError=0;
			return true;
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
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionID=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=strOptionID%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }

	function Close()
		{
			window.close(); 
		}
	function pload()
		{
            InitJS('POITEMDLYEXTN', POItemDlyExtn, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		    <%
			    If intMode > 0 And IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
			        Response.Write("ExtentionFeed(0);" & vbNewLine)
	            End If
	            
	            If intCloseMe = 1 Then
	                Response.Write("if( window.opener != null && window.opener.document.Form1 != null)" & vbNewLine)
	                    Response.Write("window.opener.document.Form1.submit();" & vbNewLine)
	                Response.Write("window.close();" & vbNewLine)
	            End If
	        %>
		}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<%
			    Dim strValue As String
			    ' ======= PO & Set Details =============================================================================
		        Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")

		        Response.Write("<TR class='GroupHead' height='20'>")
		        Response.Write("<td colspan='5'>&nbsp;" & strPOTypeDescr & " - Delivery " & strExtensionCaption & "&nbsp;</td>")
		        Response.Write("<td align='right'>")
		        Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'>&nbsp;")
		        Response.Write("</td>")
		        Response.Write("</TR>")

                ' -- Customer, Buyer PO No. & Date --------------------------------------------
		        Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
			    If blnShowCustomer Then
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CustomerName") & "</a>")
			    Else
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
			    End If
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
			    Response.Write("" & dtItemHdr.Rows(0).Item("BuyerPONo") & "")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("BuyerPODt")) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    ' -- Vendor, PO No. & Receipt Date --------------------------------------------
			    Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
			    If blnShowVendor Then
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("VendorName") & "</a>")
			    Else
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
			    End If
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
			    Response.Write("" & Trim(dtItemHdr.Rows(0).Item("IIPONo")) & "")
			    If dtItemHdr.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf(dtItemHdr.Rows(0).Item("Status") > 0, " /", "") & "</sup></span>")
			    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("Status") = 65, "Closed", IIf(dtItemHdr.Rows(0).Item("Status") = 50, "Cancel", IIf(dtItemHdr.Rows(0).Item("Status") = 70, "Approved", IIf(dtItemHdr.Rows(0).Item("Status") = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup></span>")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate")) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    ' -- Set Description & Delivery Date ------------------------------------------
			    Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
			    Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    If Trim(dtItemHdr.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("SetItemID") & Chr(34) & ")' class='AncHomePage'>")
			    If Trim(dtItemHdr.Rows(0).Item("SetItemID")) = "" Then
			        Response.Write(dtItemHdr.Rows(0).Item("ItemSet"))
			    Else
			        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			            Response.Write(Trim(dtItemHdr.Rows(0).Item("ItemNo")))
			        Else
			            Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"), 2))
			        End If
			    End If
			    If Trim(dtItemHdr.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(0).Item("SetColorDescr")) & ")")
			    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 65, "Closed", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 50, "Cancel", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
			    Response.Write("</a>&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCommercialInfo, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")), "") & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    If blnShowCommercialInfo Then Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt")) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    ' -- Customer Item Ref, Vendor Item Ref, & Conf. Delivery ------------------------------
			    Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "</a>")
			    Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Set Item Visibility' " _
           & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(0).Item("HotStatus"))) & "' " _
           & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtItemHdr.Rows(0).Item("ItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
           & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
			    Response.Write("&nbsp;</td>")
			    Response.Write("<td nowrap align='left' valign='middle' " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='38%'", "width='68%' colspan='3'") & " class='BorderRight BorderBottom'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtItemHdr.Rows(0).Item("VendorItemRef"), dtItemHdr.Rows(0).Item("CustomerItemRef")) & "</a>")
			    Response.Write("&nbsp;</td>")

			    If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

			        If Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) <> "" Then
			            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("SOID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("SOItemHdrID") & Chr(34) & ")' class='questions'>")
			            Response.Write(IIf(Trim(dtItemHdr.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtItemHdr.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("SOID"), 3))))
			            If Not IsDBNull(dtItemHdr.Rows(0).Item("SODeliveryDate")) Then
			                Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SODeliveryDate")))
			            ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("SOReciptDate")) Then
			                Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SOReciptDate")))
			            End If
			            Response.Write("</a>")
			        End If
			        Response.Write("&nbsp;</td>")
			    ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
			        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</a>")
			        Response.Write("&nbsp;</td>")
			        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("VendorItemRef") & "</a>")
			        Response.Write("&nbsp;</td>")
			    End If
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & IIf(blnShowCommercialInfo, "22", "23"))) & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item(IIf(blnShowCommercialInfo, "ConfirmDelDt", "ShipTargetDt"))) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    ' -- UPC, Ship Via, & Ex Factory ------------------------------------
			    Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;BarCode&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
			    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("UPCNo") & "</a>")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Ship Via&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & Trim(dtItemHdr.Rows(0).Item("ShipModeDescr")) & "")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    ' -- Ship Term, Padding, & Last Extension ------------------------------------
			    Response.Write("<TR>")
			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Ship Term&nbsp;</td>")
			    Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    Response.Write("" & Format(dtItemHdr.Rows(0).Item("ShiptTermDays"), "0") & "&nbsp;days")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCommercialInfo, "Padding", "") & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
			    If blnShowCommercialInfo Then Response.Write("" & Format(dtItemHdr.Rows(0).Item("PaddingDays"), "0") & "&nbsp;days")
			    Response.Write("&nbsp;</td>")

			    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Last " & strExtensionCaption & "&nbsp;</td>")
			    Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
			    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "")
			    Response.Write("&nbsp;</td>")
			    Response.Write("</TR>")
			    ' -----------------------------------------------------------------------------

			    Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
			    Response.Write("</Table>")
			    ' ======================================================================================================

			    ' ======= Extend Devlivery =============================================================================
			    If intMode > 0 Then
			        Response.Write("<TABLE id='tblAsk' cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			        Response.Write("<tr class='yellow'><td align='center' valign='middle' colspan='6'>")
			        Response.Write("<a href='javascript:ExtentionFeed(0)' class='ErrorMessage Bold'>Add Delivery " & strExtensionCaption & "</a>")
			        Response.Write("<span class='questext2 Bold'>&nbsp;&nbsp;|&nbsp;&nbsp;</span>")
			        Response.Write("<a href='javascript:RemoveLastExtension()' class='ErrorMessage Bold'>Remove Last " & strExtensionCaption & "</a>")
			        Response.Write("</td></tr>")
			        Response.Write("<tr><td class='FourPX' colspan='6'>&nbsp;</td></tr>")
			        Response.Write("</table>")
			    End If
			    ' ======================================================================================================

			    ' ======= Delivery Extension History ===================================================================
			    Dim intLoop As Integer
			    If dtDlyExtnLog.Rows.Count > 0 Then
			        Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")

			        ' ---------------- Heading -----------------------------------------------------------------
			        Response.Write("<tr>")
			        Response.Write("<td nowrap align='left' valign='middle' class='silver SmallCaps Bold BorderLeftSilver BorderRightSilver BorderTopSilver' colspan='6'>" & strExtensionCaption & " History</td>")
			        Response.Write("</tr>")

			        Response.Write("<tr>")
			        Response.Write("<td width='2%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderBottomWhite BorderTopSilver'>Sr.<br />No.</td>")
			        Response.Write("<td width='12%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>Date of<br />" & strExtensionCaption & "</td>")
			        Response.Write("<td width='12%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>Ex-Factory</td>")
			        Response.Write("<td width='50%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>Remarks</td>")
			        Response.Write("<td width='12%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>User</td>")
			        Response.Write("<td width='12%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderBottomWhite BorderTopSilver'>Date</td>")
			        Response.Write("</tr>")

			        ' ---------------- Details -----------------------------------------------------------------
			        For intLoop = 0 To dtDlyExtnLog.Rows.Count - 1
			            Response.Write("<tr>")
			            ' Sr. No.
			            Response.Write("<td width='2%' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderBottom'>")
			            Response.Write("" & Format(intLoop + 1, "0") & ".&nbsp;")
			            Response.Write("</td>")
                        
			            ' Extended Date
			            Response.Write("<td width='12%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDlyExtnLog.Rows(intLoop).Item("ExtendedDt")) & "&nbsp;")
			            Response.Write("</td>")
                        
                        
			            ' Ex Factory
			            Response.Write("<td width='12%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDlyExtnLog.Rows(intLoop).Item("ExFactory")) & "&nbsp;")
			            Response.Write("</td>")
                        
			            ' Remarks
			            Response.Write("<td width='50%' align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("" & Replace(Replace(dtDlyExtnLog.Rows(intLoop).Item("ExtnRemarks"), Chr(10), ""), Chr(13), "") & "&nbsp;")
			            Response.Write("</td>")
                        
			            ' recUser
			            Response.Write("<td width='12%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>")
			            Response.Write("" & Trim(dtDlyExtnLog.Rows(intLoop).Item("recUserName")) & "&nbsp;")
			            Response.Write("</td>")
                        
			            'recDt
			            Response.Write("<td width='12%' nowrap align='left' valign='top' class='BorderRightSilver BorderBottom'>")
			            Response.Write("" & CommonFxn.DateCheck.DateToString(dtDlyExtnLog.Rows(intLoop).Item("recDt")) & "&nbsp;")
			            Response.Write("</td>")

			            Response.Write("</tr>")
			        Next
			        Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
			        Response.Write("</Table>")
			    End If
			    ' ======================================================================================================

			    ' ======= Feed Extend Devlivery ========================================================================
			    If intMode > 0 Then
                
			        Response.Write("<TABLE id='tblDo' style='visibility: hidden' cellSpacing='0' cellPadding='2' width='100%' border='0'>")
			        ' ---------------- Heading -----------------------------------------------------------------
			        Response.Write("<tr>")
			        Response.Write("<td nowrap align='left' valign='middle' class='silver SmallCaps Bold BorderLeftSilver BorderTopSilver' colspan='7'>Delivery " & strExtensionCaption & "</td>")
			        Response.Write("<td nowrap align='right' valign='middle' class='silver SmallCaps Bold BorderRightSilver BorderTopSilver'>&nbsp;")
			        If Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
			            Response.Write("<a class='AncHomePage XXSmall' href='javascript:ExtentionFeed(1)'>Cancel</a>&nbsp;")
			        End If
			        Response.Write("</td>")
			        Response.Write("</tr>")

			        ' Extended Dt, Ex-Factory
			        strValue = ""
			        If Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
			            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"))
			        Else
			            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"))
			        End If
			        Response.Write("<tr>")
			        
			        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderTop BorderBottom' width='5%' valign='middle'>&nbsp;Delivery " & strExtensionCaption & " Date&nbsp;</td>")
			        Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom' width='5%'>")
			        Response.Write(FrontObject.GetC1DateTextHTML("txtNowExtendedDt", "hdNowExtendedDt", strValue, , intMode > 0, True))
			        Response.Write("</td>")
			        
			        Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom' width='5%' valign='middle'>&nbsp;Ex-Factory&nbsp;</td>")
			        Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom' width='5%'>")
			        Response.Write(FrontObject.GetC1DateTextHTML("txtNowExFactory", "hdNowExFactory", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")), , intMode > 0, False))
			        Response.Write("</td>")
			        
			        Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom' width='5%' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) &"&nbsp;</td>")
			        Response.Write("<td nowrap class='BorderRight BorderTop BorderBottom' width='5%'>")
			        Response.Write(FrontObject.GetC1DateTextHTML("txtNowShipTargetDt", "hdNowShipTargetDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")), , intMode > 0, False))
			        Response.Write("</td>")
			        
			        Response.Write("<td nowrap class='BorderRightSilver BorderTop BorderBottom' width='80%' valign='middle' align='right' colspan='2'>")
			        Response.Write("<input type='button' id='btnExtendNow' name='btnExtendNow' value='Update' onclick='ExtendNow()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px' tabindex ='10' />")
			        Response.Write("&nbsp;</td>")
			        Response.Write("</tr>")

			        ' Extension Remarks
			        Response.Write("<tr>")
			        Response.Write("<td nowrap class='BorderLeftSilver BorderRight BorderBottomSilver' width='5%' valign='Top'>")
			        Response.Write("&nbsp;Reason for " & strExtensionCaption & "&nbsp;")
			        Response.Write("</td>")
			        Response.Write("<td nowrap class='BorderRightSilver BorderBottomSilver' width='95%' colspan='7'>")
			        Response.Write("<textarea id='txtExtnRemarks' name='txtExtnRemarks' TabIndex='3' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & "></textarea>")
			        Response.Write("</td>")

			        Response.Write("<tr><td class='FourPX' colspan='6'>&nbsp;</td></tr>")
			        Response.Write("</table>")
			            
			    End If
			    ' ======================================================================================================

			%>
			<% If lblErrorMsg.Visible Then %>
			    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			<% End If %>
			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px; visibility: hidden;" />
			<input type="button" name="btnDelete" id="btnDelete" value="Delete" runat="server" style="Width: 0px; Height: 0px; visibility: hidden;" />
            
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
