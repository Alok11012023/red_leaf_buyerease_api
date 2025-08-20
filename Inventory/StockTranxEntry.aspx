<%@ Page Language="VB" AutoEventWireup="false" CodeFile="StockTranxEntry.aspx.vb" Inherits="BuyerEaseBH.StockTranxEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="2" width="100%" border="0">
        <!--------------- Challan Header ---------------------------------------------->
        <%  FrontObject.GetPageHeader("StockTranxEntry", False, False, 7, 1, strTrxTypeDs, "<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick=javascript:CloseME()  type='button' value='Exit' name='btnbck' />&nbsp; ")%>

        <%If lblErrorMsg.Visible Then%>
        <tr>
            <td nowrap colspan='8' align="left" valign="middle" class="BorderLeft BorderRight">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
                
        <tr height='26'>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                &nbsp;
            </td>
            <td nowrap colspan='6' align='right' class="BorderBottom BorderRight">
                <table cellpadding="0" cellspacing="0" width="100%" border="0">
                    <tr>
                        <td nowrap align='right' style='width: 70%;'>
                            &nbsp;
                            <input type="submit" id="btnUpdate" name="btnUpdate" value="Save" runat="server"
                                class="InputButtonBorder XXSmall" style="display: none; width: 0px; height: 0px" />
                            <input type="submit" id="btnReady" name="btnReady" value="Ready" runat="server" class="InputButtonBorder XXSmall"
                                style="display: none; width: 60px; height: 20px" />
                            <input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server"
                                class="InputButtonBorder XXSmall" style="display: none; width: 0px; height: 0px" />
                            <input type="submit" id="btnApprove" name="btnApprove" value="Approve" runat="server"
                                class="InputButtonBorder XXSmall" style="display: none; width: 60px; height: 20px" />
                            <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server"
                                class="InputButtonBorder XXSmall" style="display: none; width: 0px; height: 0px" />
                            <input type="button" id="btnRework" name="btnRework" value="Rework" runat="server"
                                class="InputButtonBorder XXSmall" style="display: none; width: 60px; height: 20px" />
                            <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server"
                                style="display: none; width: 0; height: 0" />
                        </td>
                        <td style="height: 20px; text-align: right;">
                                 <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                    CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                    VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
      
        <!----- Store, Fiscal Year, Stock Date --------------------------->
        <tr>
            <!-----From/To Store----By--Vinay Kr Rai----30/Sep/2014------------------->
           <%
               If InStr("__23__24__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                   Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                   Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm('445', '')' class='questions'>From Stores</a>&nbsp; </td>")
               End If
               If InStr("__11__13__14__31__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                   Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                   Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm('445', '')' class='questions'>To Stores</a>&nbsp; </td>")
               End If
               If InStr("__81__86__76__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                   Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                   Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm('445', '')' class='questions'>Stores</a>&nbsp; </td>")
               End If
            %>
            
            <td colspan='2' width='38%' class='BorderRight BorderBottom questext2 Bold'>
                <asp:DropDownList ID="cboStores" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="2">
                </asp:DropDownList>
                <%
                    Dim strValue, strValue1 As String
			            
                    If Not cboStores.Visible And cboStores.Items.Count > 0 Then
                        Response.Write("&nbsp;" & cboStores.SelectedItem.Text & "&nbsp;")
                    ElseIf Not cboStores.Visible Then
                        Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("StoreName")) & "&nbsp;")
                    End If
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                nowrap>
                <%
                    If Val(strTrxTypeID) = 81 Then
                        Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "FINYRLIST" & Chr(34) & ")' class='questions'>Fiscal Year</a>&nbsp;")
                        
                        ' <!-----Production Feedback No----By--Vinay Kr Rai----01/Oct/2014------------------->
                   
                    ElseIf Val(strTrxTypeID) = 76 Then
                        Response.Write("&nbsp; Feedback No &nbsp;")
                    Else
                        Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;")
                    End If
                %>
            </td>
            <td colspan='2' width="28%" class="BorderRight BorderBottom questext2 Bold">
                <asp:DropDownList ID="cboYear" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="4">
                </asp:DropDownList>
                <%
                    If Val(strTrxTypeID) = 81 Then
                        strValue = "" : strValue1 = ""
                        If Not cboYear.Visible And cboYear.Items.Count > 0 Then
                            strValue = cboYear.SelectedItem.Text
                            strValue1 = cboYear.SelectedValue
                        ElseIf Not cboYear.Visible Then
                            strValue = Trim(dtHdr.Rows(0).Item("FinYearName"))
                            strValue1 = Trim(dtHdr.Rows(0).Item("FinYearID"))
                        End If
                        If Trim(strValue) <> "" Then
                            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "FINYRENTRY" & Chr(34) & ", " & Chr(34) & strValue1 & Chr(34) & ")' class='questions'>")
                            Response.Write("" & Trim(strValue) & "</a>&nbsp;")
                        End If
                    Else
                        Response.Write("&nbsp;<input type='text' id='txtChallanNo' name='txtChallanNo' value='" & Replace(dtHdr.Rows(0).Item("ChallanNo"), "'", "&#39;") & "' maxlength=50 " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable("41"), " ", "readonly") & " class='InputNoBorder questext2 Bold' style='width: 98%' TabIndex='6' />")
                    End If
                %>
            </td>
                ' <!-----Production Feedback Date----By--Vinay Kr Rai----01/Oct/2014------------------->

           <%  If Val(strTrxTypeID) = 76 Then
                    Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Feedback Date&nbsp; </td>")
               Else
                   Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Stock Date&nbsp; </td>")
               End If
               %>
           
            <td width="28%" class="BorderRight BorderBottom">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtStockDt", "hdStockDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt")), , intMode > 0 And Trim(strChallanHdrID) = "" And Val(strTrxTypeID) <> 81, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, IIf(strTrxTypeID = 76, "Select Feedback Date", "Select Stock Date")), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, IIf(strTrxTypeID = 76, "Feedback Date", "Stock Date"))))
			            
                    'Response.Write("<input id='txtStockDt' name='txtStockDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat) & "' " & IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Val(strTrxTypeID) <> 81, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='7' />")
                    'If intMode > 0 And Trim(strChallanHdrID) = "" And Val(strTrxTypeID) <> 81 Then
                    '    Response.Write("<img style='cursor: pointer' onclick=javascript:ShowCalendar('D','txtStockDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='81' />")
                    'End If
                %>
            </td>
        </tr>
        <!----- Company, Transaction Date -------------------------------->
        <tr>
            <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ")' class='questions'>Company</a>&nbsp;")
                %>
            </td>
            <td width="68%" colspan="5" class="BorderRight BorderBottom questext2 Bold">
                <asp:DropDownList ID="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="12">
                </asp:DropDownList>
                <%
                    strValue = "" : strValue1 = ""
                    If Not cboCompany.Visible And cboCompany.Items.Count > 0 Then
                        strValue = cboCompany.SelectedItem.Text
                        strValue1 = cboCompany.SelectedValue
                    ElseIf Not cboCompany.Visible Then
                        strValue = Trim(dtHdr.Rows(0).Item("CompanyName"))
                        strValue1 = Trim(dtHdr.Rows(0).Item("CompanyID"))
                    End If
                    If Trim(strValue) <> "" Then
                        Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & strValue1 & Chr(34) & ")' class='questions'>")
                        Response.Write("" & Trim(strValue) & "</a>&nbsp;")
                    End If
                %>
            </td> 
            <%
                ' <!-----Remove Trx Date for Production Feedback----By--Vinay Kr Rai----01/Oct/2014------------------->
                If Val(strTrxTypeID) <> 76 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Trx Date&nbsp; </td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom'> ")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtTrxDt", "hdTrxDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TrxDt")), , intMode > 0 And Trim(strChallanHdrID) = "", ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Trx Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Trx Date")))
                    Response.Write("</td>")
                End If
                %>
                <%
                  
			            
                    'Response.Write("<input id='txtTrxDt' name='txtTrxDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TrxDt"), intDtFormat) & "' " & IIf(intMode > 0 And Trim(strChallanHdrID) = "", " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='13'>")
                    'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    '    Response.Write("<IMG style='cursor: pointer' onclick=javascript:ShowCalendar('D','txtTrxDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='82' />")
                    'End If
                %>
           
        </tr>
        <%
            strHelpValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & "true" & ", " & Chr(34) & "##ICON##" & Chr(34) & ", " & Chr(34) & "##ICON##" & Chr(34) & ", ##SHOW##)"
        %>
        <%
            '' ----- Processor, Processor Challan Ref No., Processor Challan Ref Date -------By--Vinay Kr Rai-------30/Sep/2014------
            
            If InStr("__13__23__33__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                 
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "17" & Chr(34) & ")' class='questions'>")
                Response.Write(IIf(Val(strTrxTypeID) = 23, "To", IIf(Val(strTrxTypeID) = 33, "To", "From")) & " Processor</a>&nbsp;")
                Response.Write("</td>")
		            
                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgProcessor")
                Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom' " _
                                        & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                Response.Write("&nbsp;<input type='text' id='txtProcessorName' name='txtProcessorName' maxLength='100' readonly " & _
                               "value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanHdrID) = "", "", "onclick = 'javascript:jsCallMasterForm(" & Chr(34) & "PROCESS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & _
                               "class='InputNoBorder AncHomePage' style='width:75%' />&nbsp;")
		            
                Response.Write("<input type='hidden' id='txtProcessorID' name='txtProcessorID' value='" & dtHdr.Rows(0).Item("VendorID") & "'/>")
                If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    Response.Write("<img id='imgProcessor' name='imgProcessor' " & _
                          "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:jsOpenHelp('993','txtProcessorName','txtProcessorID','','')" + Chr(34) + "  " & _
                          "alt='Select Processor'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Processor") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                ''-----------Receipt from Processor----By--Vinay Kr Rai -----30/Sep/2014----------
                If Val(strTrxTypeID) = 13 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefInvoiceHelp")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                      & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
                    Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                                   "id='txtChallanRefNo' name='txtChallanRefNo' maxLength='100' " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ChallanRefNo"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & _
                                   " onchange='javascript:LoadVendorIssueChallanDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>")
                    Response.Write("<input type='hidden' id='hdChallanID' name='hdChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' " & _
                              "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("VendorID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:OpenVendorIsuueChallanHelp()" + Chr(34) + "  " & _
                              "alt='Select Challan Ref. No.' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Challan Ref. No.") & "  " & _
                              "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    Else
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENTMAT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                        Response.Write("" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "</a>")
                    End If
                
                    Response.Write("</td>")
                    'strValue = "Inv.Date" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat)
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap id='tdRefInvoiceDt'>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("<input id='txtChallanRefDt' name='txtChallanRefDt' type='text' value='" & dtHdr.Rows(0).Item("ChallanRefDt") & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                    Response.Write("</td>")
                    ''-----------Return from Processor----By--Vinay Kr Rai -----30/Sep/2014----------
                ElseIf Val(strTrxTypeID) = 53 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefInvoiceHelp")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                      & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
                    Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                                   "id='txtChallanRefNo' name='txtChallanRefNo' maxLength='100' " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ChallanRefNo"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & _
                                   " onchange='javascript:LoadVendorIssueChallanDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>")
                    Response.Write("<input type='hidden' id='hdChallanID' name='hdChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' " & _
                              "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("VendorID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:OpenVendorIsuueChallanHelp()" + Chr(34) + "  " & _
                              "alt='Select Challan Ref. No.' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Challan Ref. No.") & "  " & _
                              "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    Else
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENTMAT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                        Response.Write("" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "</a>")
                    End If
                
                    Response.Write("</td>")
                    'strValue = "Inv.Date" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat)
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap id='tdRefInvoiceDt'>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("<input id='txtChallanRefDt' name='txtChallanRefDt' type='text' value='" & dtHdr.Rows(0).Item("ChallanRefDt") & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='5' width='60%' class='BorderRight BorderBottom questions' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
             
            End If
            '' ----- Jobworker, Jobworker Challan Ref No., Jobworker Challan Ref Date --------By--Vinay Kr Rai--------30/Sep/2014----
            
            If InStr("__14__24__34__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                 
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "18" & Chr(34) & ")' class='questions'>")
                Response.Write(IIf(Val(strTrxTypeID) = 24, "To", IIf(Val(strTrxTypeID) = 34, "To", "From")) & " Jobworker</a>&nbsp;")
                Response.Write("</td>")
		            
                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgJobworker")
                Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom' " _
                                        & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                Response.Write("&nbsp;<input type='text' id='txtJobworkerName' name='txtJobworkerName' maxLength='100' readonly " & _
                               "value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanHdrID) = "", "", "onclick = 'javascript:jsCallMasterForm(" & Chr(34) & "JOBWO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & _
                               "class='InputNoBorder AncHomePage' style='width:75%' />&nbsp;")
		            
                Response.Write("<input type='hidden' id='txtJobworkerID' name='txtJobworkerID' value='" & dtHdr.Rows(0).Item("VendorID") & "'/>")
                If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    Response.Write("<img id='imgJobworker' name='imgJobworker' " & _
                          "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:jsOpenHelp('995','txtJobworkerName','txtJobworkerID','','')" + Chr(34) + "  " & _
                          "alt='Select Job Worker' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Job Worker") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                ''-----------Receipt from Jobworker----By--Vinay Kr Rai -----30/Sep/2014----------
                If Val(strTrxTypeID) = 14 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefInvoiceHelp")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                      & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
                    Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                                   "id='txtChallanRefNo' name='txtChallanRefNo' maxLength='100' " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ChallanRefNo"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & _
                                   " onchange='javascript:LoadVendorIssueChallanDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>")
                    Response.Write("<input type='hidden' id='hdChallanID' name='hdChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' " & _
                              "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("VendorID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:OpenVendorIsuueChallanHelp()" + Chr(34) + "  " & _
                              "alt='Select Challan Ref. No.'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Challan Ref. No.") & " " & _
                              "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    Else
                       If Val(strMaterialType)=1 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                       If Val(strMaterialType)=0 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENTMAT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                        Response.Write("" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "</a>")
                    End If
                
                    Response.Write("</td>")
                    'strValue = "Inv.Date" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat)
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap id='tdRefInvoiceDt'>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("<input id='txtChallanRefDt' name='txtChallanRefDt' type='text' value='" & dtHdr.Rows(0).Item("ChallanRefDt") & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                    Response.Write("</td>")
                    ''-----------Return from Jobworker----By Vinay Kr Rai -----30/Sep/2014----------
                ElseIf Val(strTrxTypeID) = 54 Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefInvoiceHelp")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                      & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
                    Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                                   "id='txtChallanRefNo' name='txtChallanRefNo' maxLength='100' " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ChallanRefNo"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & _
                                   " onchange='javascript:LoadVendorIssueChallanDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>")
                    Response.Write("<input type='hidden' id='hdChallanID' name='hdChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' " & _
                              "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("VendorID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:OpenVendorIsuueChallanHelp()" + Chr(34) + "  " & _
                              "alt='Select Challan Ref. No.' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Challan Ref. No.") & " " & _
                              "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    Else
                        If Val(strMaterialType) = 1 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                       If Val(strMaterialType)=0 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENTMAT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                        Response.Write("" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "</a>")
                    End If
                
                    Response.Write("</td>")
                    'strValue = "Inv.Date" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat)
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap id='tdRefDt'>&nbsp;Ref. Date &nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("<input id='txtChallanRefDt' name='txtChallanRefDt' type='text' value='" & dtHdr.Rows(0).Item("ChallanRefDt") & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='5' width='60%' class='BorderRight BorderBottom questions' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
             
            End If
            
            '' ----- Vendor, Vendor Challan Ref No., Vendor Challan Ref Date --------------------
            If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                If strMaterialType = "1" Then ''-----Vendor Caption For FG------
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")' class='questions'>")
                    Response.Write(IIf(Val(strTrxTypeID) = 11, "From", "To") & " Vendor</a>&nbsp;")
                    Response.Write("</td>")
		            
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgVendor")
                    Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom' " _
                                            & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                    Response.Write("&nbsp;<input type='text' id='txtVendorName' name='txtVendorName' maxLength='100' readonly " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "", "", "onclick = 'javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & _
                                   "class='InputNoBorder AncHomePage' style='width:75%'  />&nbsp;")
		            
                    Response.Write("<input type='hidden' id='txtVendorID' name='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgVendor' name='imgVendor' " & _
                              "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:jsOpenHelp('209','txtVendorName','txtVendorID','','')" + Chr(34) + "  " & _
                              "alt='Select Vendor' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Vendor") &" src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    End If
                Else
                    ''-----Supplier Caption For RM--------By--Vinay Kr Rai----------30/Sep/2014------
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "16" & Chr(34) & ")' class='questions'>")
                    Response.Write(IIf(Val(strTrxTypeID) = 11, "From", "To") & " Supplier</a>&nbsp;")
                    Response.Write("</td>")
		            
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgSupplier")
                    Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom' " _
                                            & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                    Response.Write("&nbsp;<input type='text' id='txtSupplierName' name='txtSupplierName' maxLength='100' readonly " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "", "", "onclick = 'javascript:jsCallMasterForm(" & Chr(34) & "SUPP" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & _
                                   "class='InputNoBorder AncHomePage' style='width:75%' />&nbsp;")
		            
                    Response.Write("<input type='hidden' id='txtSupplierID' name='txtSupplierID' value='" & dtHdr.Rows(0).Item("VendorID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgSupplier' name='imgSupplier' " & _
                              "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:jsOpenHelp('994','txtSupplierName','txtSupplierID','','')" + Chr(34) + "  " & _
                              "alt='Select Supplier' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Supplier") &" src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    
                    End If
                End If
           
		           	            
		            
                'Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom'>")
                'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                '    Response.Write("<input type='text' name='txtVendorName' id='txtVendorName' readOnly value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' class='InputNoBorder' style='width: 80%' TabIndex='92' />")
                '    Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                '    Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "209" & Chr(34) & "," & Chr(34) & "txtVendorID" & Chr(34) & ", " & Chr(34) & "txtVendorName" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='91' />")
                'Else
                '    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                '    Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                '    Response.Write("<input type='hidden' name='txtVendorName' id='txtVendorName' value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' />")
                '    Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                'End If
                Response.Write("</td>")

                If Val(strTrxTypeID) = 11 Then  ' Receipt from Vendor
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom questext2'>")
                    Response.Write("<input type='text' id='txtChallanRefNo' name='txtChallanRefNo' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("ChallanRefNo"), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='26' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questions'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtChallanRefDt", "hdChallanRefDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt")), , intMode > 0, , , , , , , , , "width:90px", ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Ref. Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Ref. Date")))
		                
                    'Response.Write("<input id='txtChallanRefDt' name='txtChallanRefDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='27' />")
                    'If intMode > 0 Then
                    '    Response.Write("<img style='cursor: pointer' onclick=javascript:ShowCalendar('D','txtChallanRefDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='84' />")
                    'End If
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='5' width='60%' class='BorderRight BorderBottom questions' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            
            '' ----- Store, Issue Challan Ref No., Issue Challan Ref Date -------------------->
            If InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "445" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='questions'>")
                Response.Write(IIf(Val(strTrxTypeID) = 31, "From", "To") & " Store</a>&nbsp;")
                Response.Write("</td>")
		            
                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgStore")
                Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom '" _
                                  & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                Response.Write("&nbsp;<input type='text' id='txtToStoreName' name='txtToStoreName' maxLength='100' readonly " & _
                                "value='" & Replace(dtHdr.Rows(0).Item("ToStoreName"), "'", "&#39;") & "' " & _
                                "class='InputNoBorder questext2 Bold' style='width:75%' />&nbsp;")
		            
                Response.Write("<input type='hidden' id='txtToStoreID' name='txtToStoreID' value='" & dtHdr.Rows(0).Item("ToStoreID") & "'/>")
                If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    Response.Write("<img id='imgStore' name='imgStore' " & _
                          "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:OpenStoreHelp()" + Chr(34) + "  " & _
                          "alt='Select Store'  "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Store") &" src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
		            
                'Response.Write("<input type='text' name='txtToStoreName' id='txtToStoreName' readOnly value='" & Replace(dtHdr.Rows(0).Item("ToStoreName"), "'", "&#39;") & "' class='InputNoBorder' style='width: 80%' TabIndex='92' />")
                'Response.Write("<input type='text' name='txtToStoreID' id='txtToStoreID' value='" & dtHdr.Rows(0).Item("ToStoreID") & "' />")
                'Response.Write("<input type='text' id='txtToStoreName2' name='txtToStoreName2' value='' style='width:100px; height: 20px' onfocus='StoreSelectedOld()' TabIndex='73' />")
                'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                '    Response.Write("<img style='cursor: pointer' onclick='OpenStoreHelpOld()' alt='Select Store' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='91' />")
                'End If
                Response.Write("</td>")

                If Val(strTrxTypeID) = 31 Then  ' Receipt from Store
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Issue " & _
                                   Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    
                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefIssueChallanHelp")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                      & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                    Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                                   "id='hdRefIssueChallanNo' name='hdRefIssueChallanNo' maxLength='100' " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "' " & _
                                   IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("ToStoreID")) <> "", " ", "readonly") & _
                                   " onchange='javascript:LoadIssueChallanDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>&nbsp;")
		            
                    Response.Write("<input type='hidden' id='hdRefIssueChallanID' name='hdRefIssueChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "'/>")
                    If intMode > 0 And Trim(strChallanHdrID) = "" Then
                        Response.Write("<img id='imgRefIssueChallanHelp' name='imgRefIssueChallanHelp' " & _
                              "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("ToStoreID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" + Chr(34) + "javaScript:OpenIssuedChallanHelp()" + Chr(34) + "  " & _
                              "alt='Select Issue' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "72~41~41", "Select Issue") & "  " & _
                              "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    Else
                        Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                        Response.Write("" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "</a>")
                    End If
                    
                    'Response.Write("<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                    '               "id='hdRefIssueChallanNo' name='hdRefIssueChallanNo' value='" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "' " & _
                    '               IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("ToStoreID")) <> "", " ", "readonly") & _
                    '               " onchange='javascript:LoadIssueChallanDetails(1)' class='InputNoBorder' style='width:80%' TabIndex='94' />")
                    'Response.Write("<input type='hidden' name='hdRefIssueChallanID' id='hdRefIssueChallanID' value='" & dtHdr.Rows(0).Item("ChallanRefID") & "' />")
                    
                    'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    '    Response.Write("<input type='text' id='hdRefIssueChallanNo2' name='hdRefIssueChallanNo2' value='' style='width:0px; height: 0px' onfocus='IssueChallanSelected()' TabIndex='73' />")
                    '    Response.Write("<img style='cursor: pointer' onclick='OpenIssuedChallanHelp()' alt='Select Issue " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgRefIssueChallanHelp' TabIndex='91' " & IIf(Trim(dtHdr.Rows(0).Item("ToStoreID")) <> "", "", "style='visibility:hidden'") & " />")
                    'Else
                    '    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                    '    Response.Write("" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "</a>")
                    'End If
                    Response.Write("</td>")
                    
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issued on&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
                    Response.Write("<input id='txtRefIssueChallanDt' name='txtRefIssueChallanDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefIssueChallanDt"), intDtFormat) & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                    Response.Write("</td>")
                ElseIf Trim(dtHdr.Rows(0).Item("RefRecvChallanNo")) <> "" Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Receipt " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("RefRecvChallanID")) & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write("" & Replace(dtHdr.Rows(0).Item("RefRecvChallanNo"), "'", "&#39;") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Received on&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext Bold'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefRecvChallanDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='5' width='60%' class='BorderRight BorderBottom ErrorMessage' valign='middle' nowrap>&nbsp;")
                    If dtHdr.Rows(0).Item("Status") > 0 Then Response.Write("Pending to Receive&nbsp;")
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
            End If

            '' ----- Customer, Invoice No., Invoice Date --------------------------->
            If Val(strTrxTypeID) = 46 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASSR" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")' class='questions'>")
                Response.Write("To Customer</a>&nbsp;")
                Response.Write("</td>")
		       
                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgVendor")
                Response.Write("<td colspan='2' width='38%' class='BorderRight BorderBottom' " _
                                        & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                Response.Write("&nbsp;<input type='text' id='txtVendorName' name='txtVendorName' maxLength='100' readonly " & _
                               "value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanHdrID) = "", "", "onclick = 'javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & _
                               "class='InputNoBorder AncHomePage' style='width:75%' />&nbsp;")
		            
                Response.Write("<input type='hidden' id='txtVendorID' name='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "'/>")
                If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    Response.Write("<img id='imgVendor' name='imgVendor' " & _
                          "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:jsOpenHelp('208','txtVendorName','txtVendorID','btnVendorHelpSelected','')" + Chr(34) + "  " & _
                          "alt='Select Customer' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Customer") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
		           	      
                
                'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                '    Response.Write("<input type='text' name='txtVendorName' id='txtVendorName' readOnly value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' class='InputNoBorder' style='width: 80%' TabIndex='92' />")
                '    Response.Write("<input type='text' id='txtVendorName2' name='txtVendorName2' value='' style='width:0px; height: 0px' onfocus='VendorSelected()' TabIndex='73' />")
                '    Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                '    Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & Chr(34) & "208" & Chr(34) & "," & Chr(34) & "txtVendorID" & Chr(34) & ", " & Chr(34) & "txtVendorName2" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' alt='Select Customer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='91' />")
                'Else
                '    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                '    Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                '    Response.Write("<input type='hidden' name='txtVendorName' id='txtVendorName' value='" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' />")
                '    Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                'End If
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Invoice No.&nbsp;</td>")
                
                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgRefInvoiceHelp")
                Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom'" _
                                  & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")
		            
                Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' " & _
                               "id='hdRefInvoiceNo' name='hdRefInvoiceNo' maxLength='100' " & _
                               "value='" & Replace(dtHdr.Rows(0).Item("RefInvoiceNo"), "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & _
                               " onchange='javascript:LoadDispatchInvoiceDetails(1)' class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='94'/>")
		            
                Response.Write("<input type='hidden' id='hdRefInvoiceID' name='hdRefInvoiceID' value='" & dtHdr.Rows(0).Item("InvoiceRefID") & "'/>")
                If intMode > 0 And Trim(strChallanHdrID) = "" Then
                    Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' " & _
                          "style='cursor: pointer;" & IIf((Trim(dtHdr.Rows(0).Item("VendorID")) = "") Or (CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:OpenDispatchInvoiceHelp()" + Chr(34) + "  " & _
                          " alt='Select Challan Ref. No.' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Invoice No.") & " " & _
                          "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                Else
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write("" & Trim(dtHdr.Rows(0).Item("RefInvoiceNo")) & "</a>")
                End If
                
                
                'Response.Write("<td colspan='2' width='28%' class='BorderRight BorderBottom questions'>")
                'Response.Write("<input type='" & IIf(intMode > 0 And Trim(strChallanHdrID) = "", "text", "hidden") & "' id='hdRefInvoiceNo' name='hdRefInvoiceNo' value='" & Replace(dtHdr.Rows(0).Item("RefInvoiceNo"), "'", "&#39;") & "' " & IIf(intMode > 0 And Trim(strChallanHdrID) = "" And Trim(dtHdr.Rows(0).Item("VendorID")) <> "", " ", "readonly") & " onchange='javascript:LoadDispatchInvoiceDetails(1)' class='InputNoBorder' style='width:80%' TabIndex='94' />")
                'Response.Write("<input type='hidden' name='hdRefInvoiceID' id='hdRefInvoiceID' value='" & dtHdr.Rows(0).Item("InvoiceRefID") & "' />")
                'If intMode > 0 And Trim(strChallanHdrID) = "" Then
                '    Response.Write("<input type='text' id='hdRefInvoiceNo2' name='hdRefInvoiceNo2' value='' style='width:0px; height: 0px' onfocus='DispatchInvoiceSelected()' TabIndex='73' />")
                '    Response.Write("<img style='cursor: pointer' onclick='OpenDispatchInvoiceHelp()' alt='Select Shipping Invoice No.' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgRefInvoiceHelp' TabIndex='91' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) <> "", "", "style='visibility:hidden'") & " />")
                'Else
                '    Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & Chr(34) & ")' class='AncHomePage'>")
                '    Response.Write("" & Trim(dtHdr.Rows(0).Item("RefInvoiceNo")) & "</a>&nbsp;")
                'End If
                Response.Write("</td>")

                If Not IsDBNull(dtHdr.Rows(0).Item("RefVesselActETD")) Then
                    strValue = "Sailed-out" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefVesselActETD"), intDtFormat)
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item("RefVesselETD")) Then
                    strValue = "ETD" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefVesselETD"), intDtFormat)
                Else
                    strValue = "Inv.Date" : strValue1 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefInvoiceDt"), intDtFormat)
                End If
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap id='tdRefInvoiceDt'>&nbsp;" & strValue & "&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("<input id='txtRefInvoiceDt' name='txtRefInvoiceDt' type='text' value='" & strValue1 & "' readOnly class='InputNoBorder questext Bold' style='width:90px' TabIndex='96' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            '' ----- Yellow Band --------------------------------------------------->
            If Trim(strChallanHdrID) <> "" Then
                Response.Write("<tr class='yellow'><td align='center' valign='middle' colspan='8'>")
		            
                ' Calculate Opening Balance
                If btnCalculateOpeningBalance.Visible Then
                    Response.Write("<a href='javascript:CalculateOpeningBalance()' class='questions'>Calculate Last Year's Closing Balance</a>")
                    Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                End If
		            
                ' Comments
                Dim strCommText, strCommStyle, strContextString As String
                strContextString = Trim(dtHdr.Rows(0).Item("ChallanNo")) _
                    & " dated " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat, True)
                strCommText = "" : strCommStyle = ""
                strCommText = POFxn.GetCommentText("36", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & ", " & Chr(34) & Trim(strChallanHdrID) & Chr(34) & ", " & _
                               "" & Chr(34) & "36" & Chr(34) & ", " & Chr(34) & Trim(Replace(strContextString, "'", "&#039;")) & Chr(34) & ", " & _
                               "" & Chr(34) & strOptionID & Chr(34) & ")' " _
                    & " class='" & strCommStyle & "' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Comments") &" >" & strCommText & "</a>")

                Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")

                ' Enclosures
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & ", " & Chr(34) & Trim(strChallanHdrID) & Chr(34) & ", " & _
                               "" & Chr(34) & "36" & Chr(34) & ", " & Chr(34) & Trim(Replace(strContextString, "'", "&#039;")) & Chr(34) & ", " & _
                               "" & Chr(34) & strOptionID & Chr(34) & ")' " _
                    & " class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Enclosure") &" >" _
                    & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                Response.Write("</td></tr>")
            End If

            '' ----- GAP ----------------------------------------------------------->
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
            '' ========== END - HEADER =======================================================================
        %>
    </table>
    <%
        '' --------------- Item Details --------------------------------
        DisplayItemDetails()

        '' ========== FOOTER =============================================================================
        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
        '' --------------- Remarks ----------------------------------------------------->
        If Trim(strChallanHdrID) <> "" Then
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap align='left' colspan='7'>&nbsp;<a id='A1' class='questions Bold SmallCaps' href='#Top'>Remarks</a></td>")
            Response.Write("<td align='right' valign='middle'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='8' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtRemarks'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") & "  name='txtRemarks' TabIndex='76' rows='5' class='inputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
        End If

        '' -------------- Audit Log --------------------------------------------------->
        FrontObject.GetPageFooter("StockTranxEntry", False, True, 6, 2, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")
        
        Response.Write("</table>")
        
    %>
    <!--===============================================================================================-->
    <%
        Response.Write("<input type='hidden' id='hdChallanHdrID' name='hdChallanHdrID' value='" & Trim(strChallanHdrID) & "' />")
        Response.Write("<input type='hidden' id='hdSaveItem' name='hdSaveItem' value='' />")

        Response.Write("<input type='hidden' id='hdItemIDNot2Save' name='hdItemIDNot2Save' value='' />")
        Response.Write("<input type='hidden' id='hdSearchPageForString' name='hdSearchPageForString' value='' />")
        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "' />")
        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "' />")
        Response.Write("<input type='hidden' id='hdBulkActionType' name='hdBulkActionType'  />")
        Response.Write("<input type='hidden' id='hdBulkActionParameter' name='hdBulkActionParameter' />")
        Response.Write("<input type='hidden' id='hdFromStoreType' name='hdFromStoreType' value='' />")
    %>
    <div style="display:none">
        <input type="submit" id="btnDeleteItem" name="btnDeleteItem" value="Delete" runat="server" />
        <input type="submit" id="btnCalculateOpeningBalance" name="btnCalculateOpeningBalance" value="Calculate Opening Balance" runat="server" />
        <input type="button" id="btnStoreHelpSelected" name="btnStoreHelpSelected" value="" onclick="javascript:StoreSelected()"  />
        <input type="button" id="btnRefIssueChallanNoHelpSelected" name="btnRefIssueChallanNoHelpSelected" value="" onclick="javascript:LoadIssueChallanDetails(0)"  />
        <input type="button" id="btnVendorHelpSelected" name="btnVendorHelpSelected" value="" onclick="javascript:VendorSelected()"  />
        <input type="button" id="btnDispatchInvoiceHelpSelected" name="btnDispatchInvoiceHelpSelected" value="" onclick="javascript:LoadDispatchInvoiceDetails(0)"  />
        <input type="button" id="btnIssueChallanHelpSelected" name="btnIssueChallanHelpSelected" value="" onclick="javascript:LoadVendorIssueChallanDetails(0)"  />
    </div>
    
    <!-- --------------C1 Calender ------------------------------------------------ -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- -------------------------------------------------------------------------- -->
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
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
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
