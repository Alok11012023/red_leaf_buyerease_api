<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionReportEntry" CodeFile="InspectionReportEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <script type="text/javascript" language="javascript">
        
        function PrintDocs(jrptType, jRowID, jModule, jMode) {
            if (jMode > 0)
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=" + jRowID + "&module=" + jModule + "&rptType=" + jrptType + "");
            else
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=" + jRowID + "&rptType=" + jrptType + "");
        }
        function ShowImages(QRPOItemHdrID) {
            if (QRPOItemHdrID == undefined)
                QRPOItemHdrID = '';

            Selected_QRPOItemHdrID = QRPOItemHdrID;
            Selected_QRPOItemHdrID_ImageCount = 0;
            Show_ImageCount = -1;
            
            if (IsBlank(QRPOItemHdrID))
                Selected_QRPOItemHdrID_ImageCount = InspectionReportEntry_ImgArray.length;
            else {
                for (var i = 0; i < InspectionReportEntry_ImgArray.length; i++) {
                    if (Selected_QRPOItemHdrID == InspectionReportEntry_ImgArray[i].split('~')[2])
                        Selected_QRPOItemHdrID_ImageCount++;
                }
            }
            
            SetAttributeByID('imgDigitals','','display','none');
            InspectionReportEntry_SelectedImgIndex = -1;
            jsC1Window_ShowWithOutUrl('C1Window1', '', 'Digitals ...', 1, false, true, 980, 615, true);
            showImage(1);
        }

        function showImage(CalledFrom) {
            
            if ((CalledFrom == 0 && InspectionReportEntry_SelectedImgIndex < 1) || (CalledFrom == 1 && (InspectionReportEntry_SelectedImgIndex + 1) >= InspectionReportEntry_ImgArray.length)) return false;
            InspectionReportEntry_SelectedImgIndex = (CalledFrom == 0 ? --InspectionReportEntry_SelectedImgIndex : ++InspectionReportEntry_SelectedImgIndex);
            
            // If current image is not of same item then check next image in array.
            if (!IsBlank(Selected_QRPOItemHdrID)) {
                if (Selected_QRPOItemHdrID != InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[2])
                    if(!showImage(CalledFrom)) return false;
            }
            Show_ImageCount = (CalledFrom == 0 ? --Show_ImageCount : ++Show_ImageCount);

            SetAttributeByID('imgDigitals', '', 'src', jRootPath + '/ImageThumb/frmThumbNail.aspx?ImageName=' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[4] + '&Width=750&Height=505');
            SetAttributeByID('anchDigitals', '', 'href', jRootPath + '/Helps/DownloadFile.aspx?PathToken=' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[5] + '&FileName=Community/QRImages/' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[6]);

            SetAttributeByID('imgDigitals', '', 'display', '');

            SetAttributeByID('imgDigitalsLeft', '', 'display', (Show_ImageCount > 0 ? '' : 'none'));
            SetAttributeByID('imgDigitalsRight', '', 'display', (Show_ImageCount + 1 >= Selected_QRPOItemHdrID_ImageCount ? 'none' : ''));
            //Set Title
            SetValueByID('tdInspectionReportEntry_ImgTitle', 'html', InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[3]);

            //Set PO No, Item Descr
            for (i = 0; i < iQRItemDtlCount; i++) {
                if (GetValueByID('hdQRPOItemHdrID_' + i) == InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[2]) {
                    SetValueByID('tdInspectionReportEntry_ImgPONo', 'html', 'PO No. : ' + GetValueByID('hdItemPONo_' + i) + ',&nbsp;');
                    SetValueByID('tdInspectionReportEntry_ImgItem', 'html', 'Item Descr : ' + GetValueByID('hdItemRefNo_' + i) + ' - ' + GetValueByID('hdItemDescr_' + i));
                }
            }            
        }

        function onMouseOver(id) { 
            
        }
    </script>
		<form id="Form1" method="post" runat="server">
             <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

			<table cellpadding="1" cellspacing="0" width="100%" border="0" style='margin:0 0 0 0'>
            <%  'Apply Header and Footer 22June15(By DK)
                 FrontObject.GetPageHeader("InspectionReportEntry", False, False, 5, 1, "&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~544") & " - " & FrontObject.removeZeros(strpRowID, 3) & "&nbsp;", "<input type='button' id='btnbck' name='btnbck' value='" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")) & "' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")
              %>
	
				<%--<tr class='GroupHead' style='height:22'>
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~544") & " - " & FrontObject.removeZeros(strpRowID, 3) %></a></td>
					<td noWrap align="right">
						<input type="button" id='btnbck' name='btnbck' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")  %>' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick="javascript:CloseME()"/>&nbsp;
					</td>
				</tr>--%>

				<tr style='height:26'>
					<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
					<td align="right" colspan="4" class="BorderRight BorderBottom" nowrap>
					        <table cellpadding="0" cellspacing="0" width="100%" border="0">
                                <tr>
					                <td nowrap align="right" style="width:30%">&nbsp;
                                        <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name="btnRework" id="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px;visibility:hidden;" />
                                        <input type="submit" name='btnQAApproval' id='btnQAApproval' value='' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px;visibility:hidden;' />
                                        <input type="submit" name='btnRefresh' id='btnRefresh' value='' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px;visibility:hidden;' />
                                     </td>	
			                        <%If mnuDocPrint.DisplayVisible Then%>
					                    <td style="WIDTH: 70%; HEIGHT: 20px; text-align: right;">
                                        <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" Height ="100%"  />
                                        </td>	
			                        <% End If %>
                                </tr>
					        </table>
					 </td>			
				</tr>

    			<!--========== QR Inspection Header ==========================================================================-->
				<!-----Customer, Inspection date , & inspection level-------------------------->
				<tr>
				    <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "91", "01") & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "31", "30")) & "</a>&nbsp;")
				        %>
				    </td>
					<td width="28%" class="BorderRight BorderBottom questext2">
                         <% 
                             Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
                             If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
                             Else
                                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "</a>")
                             End If
					    %>
					</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;
                        <%
                            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~32") & "&nbsp;")
                        %>
                    </td> 
					<td width="38%" class="BorderRight BorderBottom questext2">
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtInspectionDate", "hdInspectionDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")), , intMode > 0 And blnModifyInspectionDt, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
						%>
					</td>	
					<td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & ", " & Chr(34) & "301066000" & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33") & "</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom questext2" >
				        <asp:DropDownList id="cboInspectionLvl" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboInspectionLvl.Visible And cboInspectionLvl.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboInspectionLvl.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboInspectionLvl.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>
				
                <!-----Vendor , Vendor Address, & Quality Defect(Minor) ----------------------->
				<tr>
    				<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "91", "02") & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "31", "35")) & "</a>&nbsp;")
				        %>
				    </td>
					<td width="28%"class="BorderRight BorderBottom questext2">
                        <%
						    Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtHdr.rows(0).Item("VendorID") & "' />")
    					    
                            If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
                            Else
                                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
                            End If
					    %>
					</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=IIf(Trim(dtHdr.Rows(0).Item("pRowID")) <> "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~34"), "")%>&nbsp;</td>
					<td width="38%"class="BorderRight BorderBottom questext2">
						<asp:dropdownlist id="cboVendorAddress" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="26"></asp:dropdownlist>
				        <%
				            If Not cboVendorAddress.Visible And cboVendorAddress.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboVendorAddress.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboVendorAddress.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
                    <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
				        <%
				            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34") & "</a>&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~134") & "</sup>"
				            strValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34") & "</a>&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~134") & "</sup>"
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & "301065000" & Chr(34) & ")' class='questions'>" &  strValue & IIf(strValue <> strValue2 , strValue2, "") &"&nbsp;")
				        %>
					</td>
					<td width="28%"class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboQLMajor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboQLMajor.Visible And cboQLMajor.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboQLMajor.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboQLMajor.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>				
				
                <!-----QR, Vendor Rep, &  Quality Level (Major) ------------------------------->
				<tr>
					<td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "03" & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03") & "</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom questext2" >
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QR" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("QRID")) & Chr(34) & ")' class='AncHomePage'>" & Trim(dtHdr.Rows(0).Item("QR")) & "</a>&nbsp;")
				        %>
            		</td>
            		<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 20, "529", "531"))%>&nbsp;</td> 
					<td width="38%" class="BorderRight BorderBottom questext2">
                	    <%Response.Write("<input id='txtVenContact' name='txtVenContact' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "&#39;") & "' " & IIf(intMode > 0, " ", " readOnly ") & " maxlength='100' class='InputNoBorder' style='width:100%' >")%>
					</td>
            		
					<td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
				        <%
				            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34") & "</a>&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~135") & "</sup>"
				            strValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34") & "</a>&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~135") & "</sup>"
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & "301065000" & Chr(34) & ")' class='questions'>" & strValue & IIf(strValue <> strValue2, strValue2, "") & "&nbsp;") ' Quanlity Lavel Major 
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboQLMinor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboQLMinor.Visible And cboQLMinor.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboQLMinor.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboQLMinor.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>

				<!----- Inspector, Activity, & Type Of Inspection ----------------------------->
            <%  If Trim(dtHdr.Rows(0).Item("pRowID")) <> "" Then%>			
				<tr>
			        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533")%>&nbsp;</td>
					<td width="28%" class="BorderRight BorderBottom questext2" >					
                	    <asp:DropDownList id="cboInspectorId" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboInspectorId.Visible And cboInspectorId.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboInspectorId.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboInspectorId.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
            		</td>
					<td width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37")%>&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questext2 Bold" >
				        <%
				            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("Activity")) & "&nbsp;")
				            Response.Write("<input type='hidden' name='hdActivityDescr' id='hdActivityDescr' value='" & Replace(Trim(dtHdr.Rows(0).Item("Activity")), "'", "&#39;") & "' />")
				        %>
					</td>
					
					<td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "505" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~05") & "</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom questext2">
                        <asp:DropDownList id="cboTypeInspection" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>                        			  
				        <%
				            If Not cboTypeInspection.Visible And cboTypeInspection.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboTypeInspection.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboTypeInspection.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>
				
				<!----- PO QA Status, Reason, Inspection Plan --------------------------------->
        		<tr>
			        <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" nowrap valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "360" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~35") & "</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderBottom questext2" >					
                	    <asp:DropDownList id="cboPOQAStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboPOQAStatus.Visible And cboPOQAStatus.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboPOQAStatus.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboPOQAStatus.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
            		</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2">&nbsp;
            	    <%
            	        If dtHdr.Rows(0).Item("Count") <> 0 Then 'Color History
            	            Response.Write("<img style='cursor: pointer' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~18") & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif" & "' " & _
            	                    " onclick='javascript:jsCallMasterForm(" & Chr(34) & "COLOR_HIS" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' />")
            	        End If
            	    %>	
					</td>
					<td class="BorderRight BorderBottom questext2">&nbsp;
					<%
					    Response.Write(Trim(dtHdr.Rows(0).Item("POQAStatusReason")))
					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "510" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~36") & "</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboInspectionPlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboInspectionPlan.Visible And cboInspectionPlan.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboInspectionPlan.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboInspectionPlan.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>

                <!----- Status, PO NO., Sample Plan ------------------------------------------->
                <tr>
                    <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38")%>&nbsp;</td> 
					<td width="28%" class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboStatus.Visible And cboStatus.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboStatus.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboStatus.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
                    <%
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2'>")
                        If intInspectionMode = 1 Then Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"))
                        Response.Write("&nbsp;</td>")
					%>

					<td class="BorderRight BorderBottom questext2">&nbsp;
					<%
					    If intInspectionMode = 1 Then
					        strQry = IIf(Trim(dtHdr.Rows(0).Item("BuyerPONo")) = "", Trim(dtHdr.Rows(0).Item("PONo")), Trim(dtHdr.Rows(0).Item("BuyerPONo")))
					        If Trim(strQry) <> "" Then
					            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
					            Response.Write(strQry)
					            Response.Write("</a>")
					            strQry = IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 65, "Closed", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 50, "Cancel", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 70, "Approved", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending to Approve", "")))))
					            If Trim(strQry) <> "" Then Response.Write("&nbsp;<sup>" & strQry & "</sup>&nbsp;")
					        End If
					    End If
					        
					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle">
                        <%
                            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "515" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~37") & "</a>&nbsp;")
				        %>
                    </td> 
					<td width="28%" class="BorderRight BorderBottom questext2">
						<asp:DropDownList id="cboSamplePlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
				        <%
				            If Not cboSamplePlan.Visible And cboSamplePlan.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboSamplePlan.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboSamplePlan.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
					</td>
				</tr>

                 <!----- Inspection Time and AQL Formulae ---------------------------------------->
                 <% 
                     If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 OrElse intAQLFormula < 2 Then
                         Response.Write("<tr>")
                         Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~43"), "") & "&nbsp;</td>")

                         Response.Write("<td colspan='3' width='68%' class='BorderRight BorderBottom'>")
                         If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                             Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                             Response.Write("<tr>")
                             Response.Write("<td nowrap width='1%' class='questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~40") & "&nbsp;</td> ")
                             Response.Write("<td nowrap width='1%' class='questext2'>")
                             Response.Write("<input id='txtArrivalTime' name='txtArrivalTime' type='text' maxLength='5' value='" & Replace(Trim(dtHdr.Rows(0).Item("ArrivalTime")), "'", "&#39;") & "' " & IIf(intMode > 0, " onblur='checkTime(this, 0)' ", " readonly ") & "  class='InputBorder questext2' style='width:80px' />")
                             Response.Write("&nbsp;</td>")
                         
                             Response.Write("<td nowrap width='1%' class='questext2'>&nbsp;&nbsp;&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~41") & "&nbsp;</td>")
                             Response.Write("<td nowrap width='1%' class='questext2'>")
                             Response.Write("<input id='txtInspStartTime' name='txtInspStartTime' type='text' maxLength='5' value='" & Replace(Trim(dtHdr.Rows(0).Item("InspStartTime")), "'", "&#39;") & "' " & IIf(intMode > 0, " onblur='checkTime(this, 0)' ", " readonly ") & "  class='InputBorder questext2' style='width:80px' />")
                             Response.Write("&nbsp;</td>")
                         
                             Response.Write("<td nowrap width='1%' class='questext2' valign='middle'>&nbsp;&nbsp;&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~42") & "&nbsp;</td> ")
                             Response.Write("<td nowrap width='1%' class='questext2'>")
                             Response.Write("<input id='txtCompleteTime' name='txtCompleteTime' type='text' maxLength='5' value='" & Replace(Trim(dtHdr.Rows(0).Item("CompleteTime")), "'", "&#39;") & "' " & IIf(intMode > 0, " onblur='checkTime(this, 0)' ", " readonly ") & "  class='InputBorder questext2' style='width:80px' />")
                             Response.Write("&nbsp;</td>")
                             Response.Write("<td width='94%' class='questext2' valign='middle'>&nbsp;</td> ")
                             Response.Write("</tr>")
                             Response.Write("</table>")
                         Else : Response.Write("&nbsp;")
                         End If
                         Response.Write("</td>")

                         Response.Write("<td width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf(intAQLFormula < 2, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~07"), "") & "</td>")
                         Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
                         If intAQLFormula < 2 Then
                             sVal = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intInspectionMode = 1, "68", "69")) & "~0|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & (60 + intInspectionMode)) & "~1"
                             Response.Write(FrontObject.BuildHTMLRadioList(sVal, "AQLFormula", intAQLFormula, intMode > 0, "", "javascript:ChangeAQLFormula(##VALUE##)", True))
                         Else : Response.Write("&nbsp;")
                         End If
                         Response.Write("<input type='hidden' id='hdAQLFormula' name='hdAQLFormula' value='" & intAQLFormula & "' />")
                         Response.Write("</td>")
                         Response.Write(" </tr>")
                     End If
                    %>
                <%if blnApprovalDate AndAlso btnQAApproval.Visible Then %>
                <tr>
                    <td class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Approval Date</td>
                    <td class="BorderRight BorderBottom">
                    <% Response.Write(FrontObject.GetC1DateTextHTML("txtApprovalDate", "hdApprovalDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecApproveDt")), , btnRework.Visible, False, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))%>
                    </td>
                    <td colspan='4' class='BorderRight BorderBottom'>&nbsp;</td>
                </tr>
                <%End If %>
				<tr><td colspan='6' class="FourPX">&nbsp;</td></tr>

				<tr bgcolor='lightyellow'>
                <td align='center' valign='middle' colspan='6'>
                    <%
                        Dim blnCompliant as Boolean
                        blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                        Response.Write("<a href='javascript:javascript:jsCallMasterForm(" & Chr(34) & "CMPL_CUST_VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' " & _
                           " class='" & IIf(blnCompliant, "questext", "ErrorMessage Bold") & "'>")
                        Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~15") & ": <span class='SmallCaps'>" & IIf(blnCompliant, "Pass", "Fail") & "</span></a>")

                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:javascript:jsCallMasterForm(" & Chr(34) & "UDP" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & "Inspection No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", " & intMode & ")' " & _
                           " class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~16") & "</a>")

			            Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
			            Dim strCommText, strCommStyle as String
                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText("71", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, False)
                        strCommText = Replace(strCommText, "Comments", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~11"))
                        Response.Write("<a href='javascript:javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & "Inspection No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' " & _
                           "class='" & strCommStyle & "'>" & strCommText & "</a>")

		                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & "Inspection No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' " & _
                           " class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                        Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~17") & "</a>")
		            %>
                </td>
                </tr>
            <%End If%>		
			<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
	</table>

	<!--===============================================================================================-->
	 
	<%  
	    DisplayVendorAcceptance()
	    DisplayPOItemDetails()
	    DisplayQualityParameters()
	    DisplayProductionStatus()
	    Response.Write("<br />")
	    DisplayInspectionReportComments()
    %>
              <table cellpadding="0" cellspacing="0" width="100%" border="0">
		        <tr><td colspan='3' class='NinePx'>&nbsp;</td></tr>
		        <tr style="visibility:hidden;">
			        <td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
			        <td class="BorderPageBottom silver XXSmall Italic" align='right'>
				        <%
				            strValue = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~559") & " " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~560") & " &nbsp;</font> ")
				            strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~559") & " " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~560") & " &nbsp;</font> ")
				            Response.Write(strValue & " " & IIf(strValue <> strValue2, " " & strValue2, ""))
				        %>
			        </td>
                    <td class="BorderPageBottom silver XXSmall Italic" align="right">&nbsp;
                    <%
                        Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                            & " href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                    %>
                    </td>
		        </tr>
                <% 'Apply Header and Footer 22June15(By DK)
                    Dim sRightHTML As String = "<div style='float:left; width:45%;clear:left;'>"
                    sRightHTML &= strValue & " " & IIf(strValue <> strValue2, " " & strValue2, "")
                    sRightHTML &= "</div>"
                    sRightHTML &= "<div style='float:Right; width:45%;clear:Right;'>"
                    sRightHTML &= "<a id='ancRestoreFormContent' name='ancRestoreFormContent'  style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a> "
                    sRightHTML &= "</div>"
                    FrontObject.GetPageFooter("InspectionReportEntry", False, False, 2, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'>" & sRightHTML & "</div>")
                %>
	        </table>
            <input type="hidden" id="hdSave" name="hdSave" />
            <input type="hidden" id="hdAddPOItemID" name="hdAddPOItemID" /> 
            <input name="hdRefresh" id="hdRefresh" type="hidden" />
            <input type="hidden" id="hdOpenWindow" name="hdOpenWindow" value="2" />
            <input type="hidden" id="hdPOQAStatusID" name="hdPOQAStatusID" value="<%=dtHdr.Rows(0).Item("POQAStatusID") %>" />
            <input type="hidden" id="hdChangeReason" name="hdChangeReason" value="<%=dtHdr.Rows(0).Item("POQAStatusChangeID") & "|" & FrontObject.FixURL(dtHdr.Rows(0).Item("POQAStatusChangeDescr"), False) %>" />
            <input type="hidden" id="hdQRPOItemHdrIDNotToUpdate" name="hdQRPOItemHdrIDNotToUpdate" value=""/>
            <!-- <input type="hidden" name="hdGetValues" id="hdGetValues" /-->
           <%
               Response.Write("<input type='hidden' name='hdQRStatus' id='hdQRStatus' value='" & Trim(strQRStatus) & "' />")
               Response.Write("<input type='hidden' name='hdRowID' id='hdRowID' value='" & Trim(strpRowID) & "' />")
               Response.Write("<input type='hidden' name='hdIntimateVendorAcceptance' id='hdIntimateVendorAcceptance' value='' />")
               Response.Write("<input type='button' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' onclick='SaveData()' />")
               Response.Write("<input type='button' id='btnSaveDataNow' name='btnSaveDataNow' style='visibility: hidden' onclick='SaveDataNow(2)' />")
               For i = 0 To dtDigitals.Rows.Count - 1
                   
               Next
               Response.Write("<input type='hidden' name='hdDigitalsInfo' id='hdDigitalsInfo' value='' />")
           %>
           <!-- ------------- C1 Calendar ------------------------------------------------ -->
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
            <!-- -------------------------------------------------------------------------- -->

            <!-- ------------- C1 Window -------------------------------------------------- -->
            <div id='dvWin'>
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True">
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
            </div>

            <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
                <ContentTemplate>
                    <table width="100%" cellpadding="0" cellspacing="0" height="100%" border="0">
                        <tr style='height:35px;'>
                            <td  valign="middle" align="left" style="background-color:#eee;" width='10%'>
                            </td>
                            <td  width="80%" align="center" valign="middle">
                                <table style="font-size: 12px; color: #333;" width="100%" style="height:100%">
                                    <tr>
                                        <td nowrap style="width:1%">
                                            <div id="tdInspectionReportEntry_ImgPONo" name="tdInspectionReportEntry_ImgPONo"
                                                style="background-color: #F2F9FF;font-size: 12px; color: #333; padding: 4px; width: 100%; height: 25px; line-height: 25px;
                                                text-align: left;">
                                            </div>
                                        </td>
                                        <td>
                                        <div id="tdInspectionReportEntry_ImgItem" name="tdInspectionReportEntry_ImgItem" style="background-color:#F2F9FF;font-size: 12px; color: #333; padding:4px; width:100%; height:25px; line-height:25px; text-align:left;"></div>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                            </td>
                        </tr>
                        <tr style='height:35px;'>
                            <td  valign="middle" align="left" style="background-color:#eee;" width='10%'>
                            </td>
                            <td width="80%" id="tdInspectionReportEntry_ImgTitle" style="font-size:12px; font-weight:bold; background-color:#F2F9FF; color:#444;" name="tdInspectionReportEntry_ImgTitle" align="center" valign="middle">
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                            </td>
                        </tr>
                        <tr>
                            <td valign="middle" align="center" style="background-color:#eee;" width="10%">
                                <img id="imgDigitalsLeft" onclick='showImage(0);' style='cursor: pointer; display: none;'
                                    alt='' src="../SysImages/SliderLeftArrow.png" />
                            </td>
                            <td width="80%" align="center" valign="middle" height="100%">
                                <a id='anchDigitals' href='' target="_blank">
                                    <img id='imgDigitals' name='imgDigitals' alt='' src="" />
                                </a>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                                <img id='imgDigitalsRight' onclick='showImage(1);' style='cursor: pointer;' alt=''
                                    src="../SysImages/SliderRightArrow.png" />
                            </td>
                        </tr>
                        <%--<tr style='height:50px;'>
                            <td valign="middle" align="center" style="background-color: #eee;" width='10%'>                                
                            </td>
                            <td>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">                                
                            </td>
                        </tr>--%>
                    </table>
                </ContentTemplate>
            </cw1:C1Window>
             <!-- -------------------------------------------------------------------------- -->
        </form>
	</body>
</html>
