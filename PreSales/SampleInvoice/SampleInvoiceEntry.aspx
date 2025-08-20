<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SampleInvoiceEntry" CodeFile="SampleInvoiceEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrSampleInvoiceEntry" runat="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/> 
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
        </asp:ScriptManager>
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
            <tr class="GroupHead" style="height: 26px;">
                <td nowrap align="left" colspan="5">
                    <a id="Top" class='GroupHead'>&nbsp;<%=strDescr%></a>
                </td>
                <td nowrap align="right">
                    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="width: 60px; height: 20px" onclick="javascript:CloseME()" />&nbsp;
                </td>
            </tr>
            <tr style="height: 26px;">
                <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;</td>
                <td nowrap colspan="4" align="right" class="BorderBottom BorderRight">
                    <table cellpadding="0" cellspacing="2" width="100%" border="0">
                        <tr>
                            <td nowrap align="right" style="width: 70%;">&nbsp;</td>
                             <td style="width: 30%; height: 20px" align="right">
                                <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                                    CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                                    VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"
                                    Orientation="Horizontal" />
                            </td>
                        </tr>
                    </table>
                </td>
            </tr>
            <% If lblErrorMsg.Visible Then%>
            <tr>
                <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                        ForeColor="Red"></asp:Label>&nbsp;
                </td>
            </tr>
            <%End If%>
            <!--==========Sample Invoice Header ===================================================-->
            <!-----Company, Customer, Ship via --------------------->
            <%
                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                        & " " & "true" & ", " & Chr(34) & "##ICON##" & Chr(34) & ", " & Chr(34) & "##ICON##" & Chr(34) & ", ##SHOW##)"
                Response.Write("<tr class='questext2'>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & "," & Chr(34) & "91" & Chr(34) & ")' class='questext'>Company</a>&nbsp;")
                Response.Write("</td>")
                
                strNewValue = Replace(strValue, "##ICON##", "imgHelpCompany")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                        & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input id='txtCompany' name='txtCompany' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Company"), "'", "&#39;") & "' readonly  class='InputNoBorder AncHomePage' style='width:75%' " & _
                               IIf((Trim(dtHdr.Rows(0).Item("CompanyID")) <> ""), "onclick= 'javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")'", "") & " />")
                
                Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' name='hdCompanyID' id='hdCompanyID'  /> ")
                If intMode <> 0 And intStatus = 0 And strSampleInvoiceID = "" Then
                    Response.Write("<img id='imgHelpCompany' name='imgHelpCompany'  style='cursor: pointer; " & _
                                   IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'   " & _
                                   " onclick='javascript:jsOpenHelp(" & Chr(34) & "214" & Chr(34) & "," & Chr(34) & "txtCompany" & Chr(34) & "," & Chr(34) & "hdCompanyID" & Chr(34) & ")'  " & _
                                   " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='2' />")
                End If
                Response.Write("</td>")
               
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'  class='questext'>Customer</a>&nbsp;")
                Response.Write("</td>")
                
                strNewValue = Replace(strValue, "##ICON##", "imgHelpCustomer")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                          & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input id='txtCustomer' name='txtCustomer' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' " & _
                               IIf((Trim(dtHdr.Rows(0).Item("CustomerID")) <> ""), "onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'", "") & " />")
                Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' name='hdCustomerID' id='hdCustomerID'  /> ")
                If intMode <> 0 And intStatus = 0 And strSampleInvoiceID = "" Then
                    Response.Write("&nbsp;<img id='imgHelpCustomer' name='imgHelpCustomer' style='cursor: pointer; " & _
                                   IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                                   " onclick='javascript:jsOpenHelp(" & Chr(34) & "230" & Chr(34) & "," & Chr(34) & "txtCustomer" & Chr(34) & "," & Chr(34) & "hdCustomerID" & Chr(34) & ")'  " & _
                                   " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='3' />")
                End If
                Response.Write("</td>")
                
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Department" & Chr(34) & ")'  class='questext'>Ship via</a>&nbsp;")
                Response.Write("</td>")
                
                strNewValue = Replace(strValue, "##ICON##", "imgHelpShipvia")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                        & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input id='txtShipvia' name='txtShipvia' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("ShipviaDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write(" <input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("Shipvia")) & "' name='hdShipvia' id='hdShipvia' /> ")
                If intMode <> 0 And intStatus = 0 Then
                    Response.Write("&nbsp;<img id='imgHelpShipvia' name='imgHelpShipvia' style='cursor: pointer; " & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  onclick='javascript:jsOpenHelp(" & Chr(34) & "225" & Chr(34) & "," & Chr(34) & "txtShipvia" & Chr(34) & "," & Chr(34) & "hdShipvia" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='4' />")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            %>
            <!--------Invoice No., Buyer ,AWB No. ---------------------->
            <tr>
                <%
                    Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
                    Response.Write("&nbsp;Invoice No.&nbsp;")
                    Response.Write("</td>")
                
                    Response.Write("<td nowrap width='31%' class='BorderRight BorderBottom'>")
                    Response.Write("<input type='text' id='txtSampleInvoiceNo' name='txtSampleInvoiceNo' class='InputNoBorder questext2 Bold' " & _
                                   IIf(CommonFxn.CodeGenerationLogic.IsFeedable("18"), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "&#39;") & "' style='width: 150px' TabIndex='1' />")
                    Response.Write("</td>")
                   
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpBuyer")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Buyer</a>&nbsp;")
                    Response.Write("</td>")
                    
               
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                              & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtBuyer' name='txtBuyer' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Buyer"), "'", "&#39;") & "' readonly  class='InputNoBorder AncHomePage' style='width:75%' " & _
                                   IIf((Trim(dtHdr.Rows(0).Item("BuyerID")) <> ""), " onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")'  ", "") & " />")
                    Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("BuyerID") & "' name='hdBuyerID' id='hdBuyerID'   /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpBuyer' name='imgHelpBuyer' style='cursor: pointer;" & _
                                       IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:OpenSourceHelp('231')" + Chr(34) + "  alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='5' />")
                    End If
                    Response.Write("</td>")
               
                   
                %>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                    &nbsp;AWB No.&nbsp;
                </td>
                <td width="31%" class="BorderRight BorderBottom">
                    <input id="txtAWBno" name="txtAWBno" type="text" maxlength="100" value="<%= Trim(dtHdr.Rows(0)("AWBNo"))%>"
                        <%=iif(intStatus < 21,""," readonly ") %> class="InputNoBorder AncHomePage" style="width: 75%" />
                </td>
            </tr>
            <!----- Date , Department, Awb Date ----------------------->
            <%
                Response.Write(" <tr>")
                
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;Date")
                Response.Write("</td>")
                Response.Write("<td nowrap width='31%' class='BorderRight BorderBottom' valign='middle'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtInvoiceDate", "hdInvoiceDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SampleDate")), , intMode > 0 And intStatus < 20))
                Response.Write("</td>")
                
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Department" & Chr(34) & ")'  class='questext'>Department</a>&nbsp;")
                Response.Write("</td>")
                strNewValue = Replace(strValue, "##ICON##", "imgHelpDepartment")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                        & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input id='txtDepartment' name='txtDepartment' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Department"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' ")
                If (Trim(dtHdr.Rows(0).Item("DeptID")) <> "") Then
                    Response.Write("onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Department" & Chr(34) & ")' ")
                End If
                Response.Write("/> <input type='hidden' value='" & dtHdr.Rows(0).Item("DeptID") & "' name='hdDepartmentID' id='hdDepartmentID' /> ")
                If Trim(strSampleInvoiceID) = "" Then
                    Response.Write("<img id='imgHelpDepartment' name='imgHelpDepartment' style='cursor: pointer;" & _
                                   IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" & Chr(34) & "javaScript:OpenSourceHelp('10')" & Chr(34) & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
                
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;AWB Date.")
                Response.Write("</td>")
                Response.Write(" <td nowrap width='31%' class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtAWBDate", "hdAWBDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate")), , intStatus < 21))
                Response.Write("</td>")
                
                Response.Write("  </tr>")
            %>
            <!----- Season,Currency ,Awb Remarks ---------------------->
            <tr>
                <%
                    
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpSeason")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Season" & Chr(34) & ")' class='questext'>Season</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtSeason' name='txtSeason' type='text' maxLength='100'  value='" & Replace(dtHdr.Rows(0).Item("Season"), "'", "&#39;") & "' readonly  class='InputNoBorder AncHomePage' style='width:75%' ")
                    If (Trim(dtHdr.Rows(0).Item("SeasonID")) <> "") Then
                        Response.Write("onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Season" & Chr(34) & ") ' ")
                    End If
                    Response.Write(" /> <input type='hidden' value='" & dtHdr.Rows(0).Item("SeasonID") & "' id='hdSeasonID' name='hdSeasonID'   /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpSeason' id='imgHelpSeason'  style='cursor: pointer; " & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick='javascript:jsOpenHelp(" & Chr(34) & "203" & Chr(34) & "," & Chr(34) & "txtSeason" & Chr(34) & "," & Chr(34) & "hdSeasonID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='6' />")
                    End If
                    Response.Write("</td>")
                    
                    Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='middle'>")
                    Response.Write("   &nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "180" & Chr(34) & ")' class='questext'>Currency</a>&nbsp;")
                    Response.Write("</td>")
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpCurrency")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtCurrency' name='txtCurrency' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Currency"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' ")
                    Response.Write("/> <input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' id='hdCurrencyID' name='hdCurrencyID'   /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpCurrency' name='imgHelpCurrency'  style='cursor: pointer; " & _
                                       IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' " & _
                                       "onclick='javascript:jsOpenHelp(" & Chr(34) & "6" & Chr(34) & "," & Chr(34) & "txtCurrency" & Chr(34) & "," & Chr(34) & "hdCurrencyID" & Chr(34) & ")' " & _
                                       "alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='8' />")
                    End If
                    Response.Write("</td>")
                %>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">
                    &nbsp;AWB Remarks&nbsp;
                </td>
                <td width="31%" class="BorderRight BorderBottom">
                    <textarea id="txtAWBRemarks" name="txtAWBRemarks" class="InputNoBorder questext2"
                        rows="2" cols="165" style="width: 99%" <%= IIf(intStatus < 21, "", " Readonly ") %>><%= Trim(dtHdr.Rows(0)("AWBRemarks"))%></textarea>
                </td>
            </tr>
            <!------------Payment Term,Price Term ,Delivery Date------------>
            <tr>
                <%
                    Response.Write("<td nowrap class='BorderRight BorderBottom questext2' width='2%' valign='middle'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "170" & Chr(34) & ")' class='questext'>Payment Term</a>&nbsp;")
                    Response.Write("</td>")
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpPaymentTerm")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtPaymentTerm' name='txtPaymentTerm' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("PaymentTerm"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' /> ")
                    Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("PaymentID") & "' name='hdPaymentTermID' id='hdPaymentTermID'  /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("&nbsp;<img id='imgHelpPaymentTerm' name='imgHelpPaymentTerm' style='cursor: pointer; " & _
                                       IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  onclick='javascript:jsOpenHelp(" & Chr(34) & "224" & Chr(34) & "," & Chr(34) & "txtPaymentTerm" & Chr(34) & "," & Chr(34) & "hdPaymentTermID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='10' />")
                    End If
                    Response.Write("</td>")
                
                    Response.Write("<td nowrap class='BorderRight BorderBottom questext2' width='2%' valign='middle'>")
                    Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "165" & Chr(34) & ")' class='questext'>Price Term</a>&nbsp;")
                    Response.Write("</td>")
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpPrice")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtPrice' name='txtPrice' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("PriceTerm"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' ")
                    Response.Write("/> <input type='hidden' value='" & dtHdr.Rows(0).Item("PriceTermID") & "' name='hdPriceID' id='hdPriceID'  /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpPrice' name='imgHelpPrice' style='cursor: pointer; " & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick='javascript:jsOpenHelp(" & Chr(34) & "7" & Chr(34) & "," & Chr(34) & "txtPrice" & Chr(34) & "," & Chr(34) & "hdPriceID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='9' />")
                    End If
                    Response.Write("</td>")
             
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Delivery Date")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='31%' class='BorderRight BorderBottom' valign='middle'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtDeliveryDate", "hdDeliveryDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DeliveryDate")), , intStatus < 61))
                    Response.Write("</td>")
                %>
            </tr>
            <!------------Port of Loading,Port of Discharge,Delivery Remarks------------>
            <tr>
                <%
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Port Of Loading&nbsp;")
                    Response.Write("</td>")
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpShipmentPort")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtShipmentPort' name='txtShipmentPort' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("ShipmentPortDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' ")
                    Response.Write("/> <input type='hidden' value='" & dtHdr.Rows(0).Item("ShipmentPort") & "' name='hdShipmentPortID' id='hdShipmentPortID'  /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpShipmentPort' name='imgHelpShipmentPort' style='cursor: pointer; " & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick='javascript:jsOpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtShipmentPort" & Chr(34) & "," & Chr(34) & "hdShipmentPortID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='9' />")
                    End If
                    Response.Write("</td>")
                    
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'> &nbsp;Port Of Discharge&nbsp;")
                    Response.Write("</td>")
                    strNewValue = Replace(strValue, "##ICON##", "imgHelpDischargePort")
                    Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                    Response.Write("<input id='txtDischargePort' name='txtDischargePort' type='text' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("DischargePortDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' ")
                    Response.Write("/> <input type='hidden' value='" & dtHdr.Rows(0).Item("DischargePort") & "' name='hdDischargePortID' id='hdDischargePortID'  /> ")
                    If intMode <> 0 And intStatus = 0 Then
                        Response.Write("<img id='imgHelpDischargePort' name='imgHelpDischargePort' style='cursor: pointer; " & _
                                       IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick='javascript:jsOpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtDischargePort" & Chr(34) & "," & Chr(34) & "hdDischargePortID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='9' />")
                    End If
                    Response.Write("</td>")
                %>
                <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">
                    &nbsp;Delivery Remarks&nbsp;
                </td>
                <td width='31%' class='BorderRight BorderBottom'>
                    <textarea id='txtDeliveryRemarks' name='txtDeliveryRemarks' <%= IIf(intStatus < 61, "", " Readonly ") %>
                        class='InputNoBorder questext2' style='width: 99%'><%= Trim(dtHdr.Rows(0)("DeliveryRemarks"))%></textarea>
                </td>
            </tr>
          <!-------------Comment,Enclosure ------------>
            <tr class="yellow">
                <td align="center" valign="middle" colspan="6">
                    <%
                        Dim strCommText, strCommStyle, strParam As String
                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText("85", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
                        strParam = ""
                        strParam = " Sample Invoice No. - " & Replace(Trim(dtHdr.Rows(0).Item("SampleInvoiceNo")), "'", "&#39;") & "; " & "Customer - " & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "; "
                       
                        strValue = "jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(strSampleInvoiceID) & Chr(34) & "," & Chr(34) & "85" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Trim(strParam) & Chr(34) & ")"
			                
                        Response.Write("<a href='javascript:" & strValue & "' class='" & strCommStyle & "'>" & strCommText & "</a>")
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                        ' Enclosures
                        strValue = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(strSampleInvoiceID) & Chr(34) & "," & Chr(34) & "85" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        Response.Write("<a href='javascript:" & strValue & "' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                    %>
                </td>
            </tr>
            <tr>
                <td class="NinePX" colspan="6">
                </td>
            </tr>
        </table>
        <!--===============================================================================================-->

        <!--========== Item Details =======================================================================-->
        <% 
            Response.Write("<table name='exHdrSIItemDetails' id='exHdrSIItemDetails' " _
                & " style='' " _
                & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:22px'>")
            Response.Write("<td colspan='3' class='BorderLeftSilver BorderTopSilver Bold'>")
            Response.Write("Item Details")
            Response.Write("</td>")
            Response.Write("<td width='30%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver' align='right'>")
	            
            If intMode <> 0 And blnAddItem And intStatus < 20 Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POADDENTRY" & Chr(34) & "," & Chr(34) & strSampleInvoiceID & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='AncHomePage XXSmall'>Add Item</a>")
                Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                If intMode <> 0 And blnAddOffer And intStatus < 20 Then
                    Response.Write("<a href='javascript:AddOffer2Inv()' class='AncHomePage XXSmall'> Add from Offer</a>")
                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                End If
                If intMode <> 0 And blnAddSample  And intStatus < 20 Then
                    Response.Write("<a href='javascript:AddSample2Inv()' class='AncHomePage XXSmall'> Add Sample</a>")
                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                End If
            End If
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")
            
            '<!--======================================================================================================-->
            Response.Write("<tr>")
            Response.Write(" <td colspan='6'>")
            Response.Write("<table id='SampleInvoice_Table' name='SampleInvoice_Table' cellpadding='2' cellspacing='0' border='0' style='width:100%'></table>")
            Response.Write("</td>")
            Response.Write("&nbsp;</tr>")
            
            ' ------ Format Footer -------------------------------------------------------
            Response.Write("<tr width='100%' >")
            Response.Write("<td colspan='6'  align='right' >")
        %>
        <input type='submit' name='btnRemove' id='btnRemove' value='Delete' class='InputButtonBorder XXSmall'
            style='width: 60px; height: 20px' runat='server' />
        <%
            
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            ' ===============================================================================================
        %>
        <!--===== SI Level Remarks ========================================================================-->
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
            <tr class="silver" style="height: 22px">
                <td nowrap align="left"  class='BorderLeftSilver BorderRight BorderTopSilver'>
                    <%
                        Response.Write("&nbsp;<a id='RemarksDetails' name='RemarksDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "TermsDetails" & Chr(34) & ", true)'>")
                        Response.Write("Remarks</a>")
                    %>
                </td>
                <td align="right"   width="4%"  valign="middle" class="BorderRightSilver BorderLeftWhite BorderTopSilver">
                    <a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;&nbsp;
                </td>
            </tr>
            <tr>
                <td colspan="2" style="width: 100%" class="NinePX BorderTopSilver">
                    <% 
                        Response.Write("<textarea id='txtInvoiceRemarks' name='txtInvoiceRemarks' TabIndex='189' rows='5' cols='165'  >" & Trim(dtHdr.Rows(0).Item("InvoiceRemarks")) & "</textarea>")
                    %>
                </td>
            </tr>
            <tr>
                <td colspan="2" class="FourPX BorderTopSilver">
                    &nbsp;
                </td>
            </tr>
        </table>
        <!--===============================================================================================-->
        <table cellpadding="0" cellspacing="0" width="100%" border="0">
            <tr>
                <td colspan="2" class="NinePx">
                    &nbsp;
                </td>
            </tr>
            <tr>
                <td class="BorderPageBottom silver XXSmall Italic" height="20">
                    &nbsp;<%=strAuditLog%>&nbsp;
                </td>
                <td class="BorderPageBottom silver XXSmall Italic" align="right">
                    <%Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")%>
                </td>
            </tr>
        </table>
        <input type='hidden' name='hdSampleInvoiceID' id='hdSampleInvoiceID' value='<%=strSampleInvoiceID%>'/>
        <input type="hidden" name="hdStatus" id="hdStatus" />
        <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
        <input type="hidden" id="hdItemDtl" name="hdItemDtl" value="" />
        <!-- ----------------------------------------------------------------------------->
        
        <!-- ----------------------------------------------------------------------------->
        <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" style="width: 0px; height: 0px; visibility: hidden" tabindex='192' />
        <input type="submit" id="btnReady" name="btnReady" value="Ready" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <input type="submit" id="btnDispatched" name="btnDispatched" value="Dispatched" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <input type="submit" id="btnDelivered" name="btnDelivered" value="Delivered" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <input type="button" id="btnCancel" name="btnCancel" value="Cancel" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <input type="button" id="btnRework" name="btnRework" value="Rework" runat="server" style="width: 0px; height: 0px; visibility: hidden" />
        <!-- ----------------------------------------------------------------------------->
        
        <!-- ------------ C1 Date Picker-------------------------------------------------->        
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
            Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
            ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
            UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        <!-- --------------C1 Window------------------------------------------------------>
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
        <!-- ----------------------------------------------------------------------------->
        </form>
	</body>
</html>
