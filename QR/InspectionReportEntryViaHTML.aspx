<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionReportEntryViaHTML"
    CodeFile="InspectionReportEntryViaHTML.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<script type="text/javascript" language="javascript">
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

        SetAttributeByID('imgDigitals', '', 'display', 'none');
        InspectionReportEntry_SelectedImgIndex = -1;
        jsC1Window_ShowWithOutUrl('C1Window1', '', 'Digitals ...', 1, false, true, 800, 550, true);
        showImage(1);
    }

    function showImage(CalledFrom) {

        if ((CalledFrom == 0 && InspectionReportEntry_SelectedImgIndex < 1) || (CalledFrom == 1 && (InspectionReportEntry_SelectedImgIndex + 1) >= InspectionReportEntry_ImgArray.length)) return false;
        InspectionReportEntry_SelectedImgIndex = (CalledFrom == 0 ? --InspectionReportEntry_SelectedImgIndex : ++InspectionReportEntry_SelectedImgIndex);

        // If current image is not of same item then check next image in array.
        if (!IsBlank(Selected_QRPOItemHdrID)) {
            if (Selected_QRPOItemHdrID != InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[2])
                if (!showImage(CalledFrom)) return false;
        }
        Show_ImageCount = (CalledFrom == 0 ? --Show_ImageCount : ++Show_ImageCount);

        SetAttributeByID('imgDigitals', '', 'src', jRootPath + '/ImageThumb/frmThumbNail.aspx?ImageName=' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[4] + '&Width=510&Height=300');
        SetAttributeByID('anchDigitals', '', 'href', jRootPath + '/Helps/DownloadFile.aspx?PathToken=' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[5] + '&FileName=Community/QRImages/' + InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[6]);

        SetAttributeByID('imgDigitals', '', 'display', '');

        SetAttributeByID('imgDigitalsLeft', '', 'display', (Show_ImageCount > 0 ? '' : 'none'));
        SetAttributeByID('imgDigitalsRight', '', 'display', (Show_ImageCount + 1 >= Selected_QRPOItemHdrID_ImageCount ? 'none' : ''));
        //Set Title
        SetValueByID('tdInspectionReportEntry_ImgTitle', 'html', InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[3]);

        //Set PO No, Item Descr
        for (i = 0; i < iQRItemDtlCount; i++) {
            if (GetValueByID('hdQRPOItemHdrID_' + i) == InspectionReportEntry_ImgArray[InspectionReportEntry_SelectedImgIndex].split('~')[2]) {
                SetValueByID('tdInspectionReportEntry_ImgPONo', 'html', 'PO No. : ' + GetValueByID('hdItemPONo_' + i));
                SetValueByID('tdInspectionReportEntry_ImgItem', 'html', 'Item Descr : ' + GetValueByID('hdItemRefNo_' + i) + ' - ' + GetValueByID('hdItemDescr_' + i));
            }
        }
    }
    </script>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellpadding="1" cellspacing="0" width="100%" border="0" style='margin: 0 0 0 0'>
        <tr class='GroupHead' style='height: 22'>
            <td nowrap align="left" colspan="4">
                <a id="Top" class='GroupHead'>&nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~544") & " - " & FrontObject.removeZeros(strpRowID, 3)%></a> <!-- Inspection Report No.-->
            </td>
            <td nowrap align="right"> 
             <%
                 If Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = 8 Then
                     Response.Write("<a class='InputTopButton' href=javascript:jsOpenCrystalReport(" & Chr(34) & "INSP_REP_ENTRY_8" & Chr(34) & "," & Chr(34) & "900084050" & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ",'" & strpRowID & "'); " & Chr(34) & ">")
                 Else
                     Response.Write("<a class='InputTopButton' href=javascript:jsOpenCrystalReport(" & Chr(34) & "INSP_REP_ENTRY_1" & Chr(34) & "," & Chr(34) & "900084050" & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ",'" & strpRowID & "'); " & Chr(34) & ">")
                 End If
                 Response.Write("<img style='cursor: pointer' alt='Download PDF File' class='C1LeftImage' align='middle' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/app-pdf-icon.png" & "'  /> ")
              %>
              Download PDF File 
              </a>
            </td>
            <td nowrap align="right">
                <input type="button" id="btnbck" name="btnbck" value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99") %>' class="InputTopButton" style="width: 60px; height: 20px" onclick="javascript:CloseME()" />&nbsp; <!-- Caption = 'Exit' -->
            </td>
        </tr>
        <!--========== QR Inspection Header ==========================================================================-->
        <!-----Customer, Inspection date, & inspection level-------------------------->
        <tr>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~31"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~30")) & "&nbsp;") 'Company (00~31), Customer (00~30)
                %>
            </td>
            <td width="28%" class="BorderRight BorderBottom questext2">
                <%  
                    If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                        Response.Write(dtHdr.Rows(0).Item("CompanyName"))
                    Else
                        Response.Write(dtHdr.Rows(0).Item("Customer"))
                    End If
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~32")%>&nbsp; <!--Caption = 'Date' -->
            </td>
            <% Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")) & "&nbsp;</td> ")%>
            <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33")%>  <!--Caption = 'Inspection Level' -->
            </td>
            <%	Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("InspectionLvlDescr")), "'", "&#39;") & "&nbsp;</td> ")%>
        </tr>

        <!-----Vendor, Vendor Address, & Quality Defect(Major) ----------------------->
        <tr>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <% Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~31"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~35")))%> <!-- Caption = 'Company'(00~31) , Vendor(00~35)  -->
            </td>
            <td width="28%" class="BorderRight BorderBottom questext2">
                <%						   
                    If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                        Response.Write(dtHdr.Rows(0).Item("CompanyName"))
                    Else
                        Response.Write(dtHdr.Rows(0).Item("Vendor"))
                    End If
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= IIf(Trim(dtHdr.Rows(0).Item("pRowID")) <> "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~34"), "")%>&nbsp; <!--Caption = 'Location' -->
            </td>
            <% Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("VendorAddress")), "'", "&#39;") & "&nbsp;</td> ")%>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%  
                    Dim str1, str2 As String
                    str1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34") & "&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~134") & "</sup>&nbsp;")
                    str2 =Trim( DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34") & "&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~134") & "</sup>&nbsp;")
                    Response.Write("&nbsp;" & str1 & IIf(str1 <> str2, str2, ""))
                %>
            </td>
            <% Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("QualityMajorDescr")), "'", "&#39;") & "&nbsp;</td> ")%>
        </tr>

        <!-----Inspector, Vendor Rep, &  Quality Level (Minor) ------------------------------->
        <tr>
            <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533")%> &nbsp; <!--Caption = 'Inspector' -->
            </td>
            <td width="28%" class="BorderRight BorderBottom questext2">
                <% Response.Write(Replace(Trim(dtHdr.Rows(0).Item("Inspector")), "'", "&#39;"))%>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 20, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~529"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~531"))%>&nbsp; <!-- Caption = 'Factory Rep' (51~529) , Vendor Rep (51~531) -->
            </td>
            <% Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "&#39;") & "&nbsp;</td> ")%>
            <td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    str1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34") & "&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~135") & "</sup>&nbsp;")
                    str2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34") & "&nbsp;<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~135") & "</sup>&nbsp;")
                    Response.Write("&nbsp;" & str1 & IIf(str1 <> str2, str2, "") & "&nbsp;")
                %>
            </td>
            <% Response.Write("<td nowrap width='38%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("QualityMinorDescr")), "'", "&#39;") & "&nbsp;</td> ")%>
        </tr>

        <!----- Activity, Status ----------------------------------------------------->
        <tr>
            <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37")%>&nbsp; <!--Caption = 'Activity' -->
            </td>
            <% Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2 Bold' valign='middle'>" & Trim(dtHdr.Rows(0).Item("Activity")) & "&nbsp;</td> ")%>
            <td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38")%>&nbsp;<!--Status-->
            </td>
            <td width="38%" colspan='3' class="BorderRight BorderBottom questext2">
                <% Response.Write("&nbsp;" &  Replace(Trim(dtHdr.Rows(0).Item("StatusDescr")), "'", "&#39;") & "&nbsp;")%>
            </td>            
        </tr>

        <!----- PO QA Status, Reason, ------------------------------------------------->
        <% 
            If Trim(dtHdr.Rows(0).Item("POQAStatusDs")) <> "" OrElse intInspectionMode = 1 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft " & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusDs")) <> "", "BorderRight", "") & " BorderBottom questext2' valign='middle'>")
                Response.Write(IIf(Trim(dtHdr.Rows(0).Item("POQAStatusDs")) <> "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~35"), ""))
                Response.Write("</td>")
                Response.Write("<td nowrap width='28%' class='BorderBottom questext2' valign='middle'>" & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusDs")) <> "", Replace(Trim(dtHdr.Rows(0).Item("POQAStatusDs")), "'", "&#39;"), "") & "&nbsp;</td> ")
                Response.Write("<td width='2%' class='BorderBottom questext2' valign='middle'>&nbsp;")
                 If dtHdr.Rows(0).Item("Count") <> 0 Then Response.Write("<img style='cursor: pointer' alt=' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~18") & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif" & "' />")
                Response.Write("</td>")
                Response.Write("<td colspan='" & IIf(intInspectionMode = 1, 1, 3) & "' class='" & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusDs")) <> "", "BorderRight", "") & " BorderBottom questext2' valign='middle'>&nbsp;")
                Response.Write(Trim(dtHdr.Rows(0).Item("POQAStatusReason")))
                Response.Write("</td>")
                
                If intInspectionMode = 1 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                    sVal = IIf(Trim(dtHdr.Rows(0).Item("BuyerPONo")) = "", Trim(dtHdr.Rows(0).Item("PONo")), Trim(dtHdr.Rows(0).Item("BuyerPONo")))
                    If Trim(sVal) <> "" Then Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"))
                    Response.Write("</td>")
                End If
            
                If intInspectionMode = 1 Then
                    Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>")
                    sVal = IIf(Trim(dtHdr.Rows(0).Item("BuyerPONo")) = "", Trim(dtHdr.Rows(0).Item("PONo")), Trim(dtHdr.Rows(0).Item("BuyerPONo")))
                    If Trim(sVal) <> "" Then Response.Write(sVal)
                End If
                Response.Write("</tr>")
            End If
       %>

        <% If Trim(dtHdr.Rows(0).Item("TypeofInspectionDescr")) <> "" OrElse Trim(dtHdr.Rows(0).Item("InspectionPlanDescr")) <> "" OrElse Trim(dtHdr.Rows(0).Item("SamplingPlanDescr")) <> "" Then%>
        <tr>
            <td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= IIf (Trim(dtHdr.Rows(0).Item("TypeofInspectionDescr")) <> "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~05"),"")%> &nbsp; <!-- Caption = 'Type of<br />&nbsp;Inspection '-->
            </td>
            <% Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf (Trim(dtHdr.Rows(0).Item("TypeofInspectionDescr")) <> "", Replace(Trim(dtHdr.Rows(0).Item("TypeofInspectionDescr")), "'", "&#39;"),"") & "&nbsp;</td> ")%>
            
            <td width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%= IIf(Trim(dtHdr.Rows(0).Item("InspectionPlanDescr")) <> "",DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~36"),"")%> &nbsp; <!--Caption = 'Inspection Plan'-->
            </td>
            <% Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf(Trim(dtHdr.Rows(0).Item("InspectionPlanDescr")) <> "", Replace(Trim(dtHdr.Rows(0).Item("InspectionPlanDescr")), "'", "&#39;"), "") & "&nbsp;</td> ")%> 

            <td width="2%" class="BorderRight BorderBottom" valign="middle">
                &nbsp;<%= IIf(Trim(dtHdr.Rows(0).Item("SamplingPlanDescr")) <> "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~37"),"")%>&nbsp;<!--Caption = 'Sample Plan'-->
            </td>
            <% Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & IIf(Trim(dtHdr.Rows(0).Item("SamplingPlanDescr")) <> "", Replace(Trim(dtHdr.Rows(0).Item("SamplingPlanDescr")), "'", "&#39;"),"") & "&nbsp;</td> ")%>

        </tr>
        <% End If %>

        <% 
            sVal = DisplayVendorAcceptance()
            If Trim(sVal) <> "" Then
                Response.Write("<tr><td width='100%' colspan='6' class='BorderRight BorderBottom questext2' valign='middle' align='left'>")
                Response.Write(sVal)
                Response.Write("</td></tr>")
            End If
            %>

        <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
    </table>
    <!--===============================================================================================-->
    <%  
        DisplayPOItemDetails()
        DisplayQualityParameters()
        DisplayProductionStatus()
        Response.Write("<br />")
        DisplayInspectionReportComments()
    %>
    <table cellpadding="0" cellspacing="0" width="100%" border="0">
        <tr><td class='NinePx'>&nbsp;</td></tr>
      
    </table>
    <%
        Response.Write("<input type='hidden' name='hdRowID' id='hdRowID' value='" & Trim(strpRowID) & "' />")
        Response.Write("<input type='hidden' name='hdVendorEmailID' id='hdVendorEmailID' value='" & Trim(strVendorEmailID) & "'/>")
    %>
    <!-- ------------- C1 Calendar ------------------------------------------------ -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- -------------------------------------------------------------------------- -->
    <!-- ------------- C1 Window -------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False"
        OnEscPressedClose="True">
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

    <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" 
        AllowMove="False" OnEscPressedClose="True" AutoExpand="True" ImageHeight="0" 
        ImageWidth="0">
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
                            <td  style="font-size:12px; color:#333;"  width="80%" align="center" valign="middle" >
                                <div id="tdInspectionReportEntry_ImgPONo" name="tdInspectionReportEntry_ImgPONo" style="background-color:#F2F9FF; padding:4px; width:100%; height:25px; line-height:25px; text-align:left;"></div>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                            </td>
                        </tr>
                        <tr style='height:35px;'>
                            <td  valign="middle" align="left" style="background-color:#eee;" width='10%'>
                            </td>
                            <td style=" font-size:12px; color:#333;" width="80%" align="center" valign="middle" >
                            <div id="tdInspectionReportEntry_ImgItem" name="tdInspectionReportEntry_ImgItem" style="background-color:#F2F9FF; padding:4px; width:100%; height:25px; line-height:25px; text-align:left;"></div>
                            </td>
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
                        <tr style='height:50px;'>
                            <td valign="middle" align="center" style="background-color: #eee;" width='10%'>                                
                            </td>
                            <td width="80%" id="tdInspectionReportEntry_ImgTitle" style="font-size:12px; font-weight:bold; background-color:#F2F9FF; color:#444;" name="tdInspectionReportEntry_ImgTitle" align="center" valign="middle">                                
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">                                
                            </td>
                        </tr>
                    </table>
                </ContentTemplate>
            </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
