<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferEntry"
    CodeFile="~/PreSales/ProductOffer/ProductOfferEntry.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" runat="server">
     <div id="Div1" runat ="server" >
     <script language="javascript">
         function OpenItemHelp(jHelpID, TxtText, txtID, BtnSelect) {
             var sParam = "HelpNo=70&IdField=" + txtID + "&TextField=" + TxtText + "&BtnField=" + BtnSelect + "&EXISTITEM=<%=strExistingItem%>&TextAlso=T&FieldIndex=-1";
           OpenFormParamEx(jRootPath + '/PreSales/ProductOffer/ItemHelplist.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes, left=200, width=600, height=600", 0);
       }
      
        </script>
   </div>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellpadding="1" cellspacing="0" width="100%" border="0">
        <tr class='GroupHead' height='26'>
            <td nowrap align="left" colspan="5">
                <a id="Top" class='GroupHead'>&nbsp;Product Offer</a>
            </td>
            <td nowrap align="right">
                <input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton'
                    style='width: 60px; height: 20px' onclick='javascript:CloseME()' />&nbsp;
            </td>
        </tr>
        <tr height='26'>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                &nbsp;
            </td>
            <td nowrap colspan='4' align='right' class="BorderBottom BorderRight">
                <table cellpadding="0" cellspacing="0" width="100%" border="0">
                    <tr>
                        <td nowrap align='right' style='width: 50%;'>
                            &nbsp;
                            <input type='submit' id='btnSubmit' name='btnSubmit' value='Update' runat='server'
                                class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; visibility: hidden'
                                tabindex='192' />
                            <input type='submit' id='btnApprove' name='btnApprove' value='Approve' runat='server'
                                class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; visibility: hidden' />
                            <input type='submit' id='btnCopy' name='btnCopy' value='Copy' runat='server' class='InputButtonBorder XXSmall'
                                style='width: 0px; height: 0px; visibility: hidden' />
                            <input type='submit' id='btnDelete' name='btnDelete' value='Delete' runat='server'
                                class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; visibility: hidden' />
                            <input type='button' id='btnRework' name='btnRework' value='Rework' runat='server'
                                class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; visibility: hidden' />
                            <input type='submit' id='btnClose' name='btnClose' value='Close' runat='server' class='InputButtonBorder XXSmall'
                                style='width: 0px; height: 0px; visibility: hidden' />
                        </td>
                        <td style="height: 20px; text-align: right;width: 50%;">
                            <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                                CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                                VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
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
        <!--========== Product Offer Header ==========================================================================-->
        <!-----Offer No., Company, & Team ------------------------>
        <%
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & "true" & ", " & Chr(34) & "##ICON##" & Chr(34) & ", " & Chr(34) & "##ICON##" & Chr(34) & ", ##SHOW##)"
        %>
        <tr>
            <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;<%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~15~15"))%>&nbsp;
            </td>
            <td nowrap width="31%" class="BorderRight BorderBottom">
                <%Response.Write("<input type='text' id='txtOfferNo' name='txtOfferNo' class='InputNoBorder questext2 Bold' " & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("15"), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("OfferNo"), "'", "&#39;") & "' style='width: 150px' TabIndex='2' />")%>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                nowrap>
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & "," & Chr(34) & "91" & Chr(34) & ")' class='questext'>Company</a>&nbsp;")
                %>
            </td>
            <td width="31%" class="BorderRight BorderBottom">
                <%
                    Response.Write("<input type='text' id='txtCompany' id = 'txtCompany' name='txtCompany' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Company"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                    Response.Write("<input type='hidden' id ='hdCompanyID' name='hdCompanyID' value='" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' TabIndex='15' /> ")
                    If Trim(strpRowID) = "" Then
                        Response.Write("<img id='imgHelpCompany' name='imgHelpCompany' style='cursor: pointer' onclick=" + Chr(34) + "javaScript:jsOpenHelp('214','txtCompany','hdCompanyID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='25' />")
                    End If
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "TEAME" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("TeamID") & Chr(34) & ", " & Chr(34) & "99" & Chr(34) & ")' class='questext'>Team&nbsp;</a>&nbsp;")
                %>
            </td>
            <td width="31%" class="BorderRight BorderBottom">
                <%
                    Response.Write("<input type='text' id='txtTeam' name='txtTeam' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Team"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                    Response.Write("<input type='hidden' id='hdTeamID' name='hdTeamID' value='" & dtHdr.Rows(0).Item("TeamID") & "' TabIndex='15' />")
                    If Trim(strpRowID) = "" Then
                        Response.Write("<img style='cursor: pointer' onclick=" + Chr(34) + "jsOpenHelp('350','txtTeam','hdTeamID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                    End If
                %>
            </td>
        </tr>
        <!----- Offer Name , Customer, & MR Team ------------------>
        <tr>
            <td style="width: 2%" class="BorderLeft BorderRight BorderBottom questext2" nowrap
                valign="middle">
                &nbsp;Offer Name&nbsp;
            </td>
            <td style="width: 31%; white-space: nowrap" class="BorderRight BorderBottom">
                <%Response.Write("<input type='text' id='txtOfferName' name='txtOfferName' class='InputNoBorder'  value = '" & Replace(Trim(dtHdr.Rows(0).Item("OfferName")), "'", "&#39;") & "' style='width: 99%' TabIndex='2'/>")%>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%  
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questext'>Customer</a>&nbsp;")
                %>
            </td>
            <td width="31%" class="BorderRight BorderBottom">
                <%
                    Response.Write("<input type='text' id='txtCustomer' name='txtCustomer' maxLength='100' readonly " & _
                                   " value='" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' " & _
                                   " style='width:75%' onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Season" & Chr(34) & ")'>")
                    Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' TabIndex='15' /> ")
                    If Trim(strpRowID) = "" Then
                        Response.Write("<img id='imgHelp' name='imgHelp' style='cursor: pointer' onclick=" + Chr(34) + "javaScript:jsOpenHelp('230','txtCustomer,'hdCustomerID,'','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                    End If
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;M R&nbsp;
            </td>
            <td width="31%" nowrap class="BorderRight BorderBottom questext2">
                &nbsp;<a href="javascript:jsCallMasterForm('SUBT', '<%=dtHdr.Rows(0).Item("MRTeam") %>', '01')"
                    class="AncHomePage"><%=dtHdr.Rows(0).Item("MR") %>&nbsp;</a>
            <input type='hidden' id='hdMRTeamID' name='hdMRTeamID' value='<%=dtHdr.Rows(0).Item("MRTeam") %>' />

            </td>
        </tr>
        <!-----  Offer Date, Department, Season ------------------>
        <tr>
            <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Offer Date&nbsp;
            </td>
            <td nowrap width="31%" class="BorderRight BorderBottom" valign="middle">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtOfferDate", "hdOfferDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferDt")), , intMode > 0 And intStatus = 0))
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <% 
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & "," & Chr(34) & "#Department" & Chr(34) & ")'  class='questext'>Department</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpDepartment")
                Response.Write("<td width='31%' class='BorderRight BorderBottom'  " _
                       & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                       
                Response.Write("<input type='text' id='txtDepartment' name='txtDepartment' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Department"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdDepartmentID' name='hdDepartmentID' value='" & dtHdr.Rows(0).Item("DeptID") & "' TabIndex='15' />")
                If Trim(strpRowID) = "" Then
                    Response.Write("<img id='imgHelpDepartment' name='imgHelpDepartment' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('10','txtDepartment','hdDepartmentID','','AD.AssoID =\'" & dtHdr.Rows(0).Item("CustomerID") & "\'')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "005" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='questext'>Season</a>&nbsp;")
                %>
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpSeason")
                Response.Write("<td width='31%' class='BorderRight BorderBottom'  " _
                       & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                         
                Response.Write("<input type='text' id='txtSeason' name='txtSeason' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Season"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdSeasonID' name='hdSeasonID' value='" & dtHdr.Rows(0).Item("SeasonID") & "' TabIndex='15' /> ")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpSeason' name='imgHelpSeason' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('203','txtSeason','hdSeasonID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='25' />")
                End If
                Response.Write("</td>")
                        
            %>
        </tr>
        <!----- Offer Validity Date, Buyer, & Shipment Terms --------->
        <tr>
            <td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Offer Validity&nbsp;
            </td>
            <td nowrap width="31%" class="BorderRight BorderBottom questext2">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtOfferValidityDt", "hdOfferValidityDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferValidDt")), , intMode > 0 And intStatus = 0))
                %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"
                nowrap>
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & "#Contact" & Chr(34) & ")' class='questext'>Buyer</a>&nbsp;")
                %>
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpBuyer")
                Response.Write("<td width='31%' class='BorderRight BorderBottom'  " _
                       & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input type='text' id='txtBuyer' name='txtBuyer' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Buyer"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdBuyerID' name='hdBuyerID' value='" & dtHdr.Rows(0).Item("BuyerID") & "' TabIndex='15' />")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpBuyer' name='imgHelpBuyer' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('231','txtBuyer','hdBuyerID','','AssoID =\'" & dtHdr.Rows(0).Item("CustomerID") & "\'')" & Chr(34) & "  alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
            <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">                
                &nbsp;<a href="javascript:jsCallMasterForm('160', '')" class="questext">Shipment Terms</a>&nbsp;
            </td>
             <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpShipmentTerm")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                                        & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "' >")
                Response.Write("<input type='text' id='txtShipmentTerm' name='txtShipmentTerm' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("ShipmentDateTermDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdShipmentTermID' name='hdShipmentTermID' value='" & dtHdr.Rows(0).Item("ShipmentDateTerm") & "' TabIndex='15' />")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpShipmentTerm' name='imgHelpShipmentTerm' " & _
                                "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                                "onclick=" + Chr(34) + "javaScript:jsOpenHelp('220','txtShipmentTerm','hdShipmentTermID','','')" + Chr(34) + "  " & _
                                "alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
        </tr>
        <!----- Currency, Payment Term & Price Term ----------------------------->
        <% If intOfferPricing = 0 Then%>
        <tr>
            <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                
                &nbsp;<a href="javascript:jsCallMasterForm('180', '')" class="questext">Currency</a>&nbsp;
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpCurrency")
                Response.Write("<td width='31%' class='BorderRight BorderBottom'  " _
                       & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input type='text' id='txtCurrency' name='txtCurrency' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Currency"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdCurrencyID' name='hdCurrencyID' value='" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' TabIndex='15' />")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpCurrency' name='imgHelpCurrency' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('6','txtCurrency','hdCurrencyID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif'  TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
           
            <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                &nbsp;<a href="javascript:jsCallMasterForm('170', '')" class="questext">Payment Term</a>&nbsp;
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpPaymentTerm")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                                          & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "' >")
                Response.Write("<input type='text' id='txtPaymentTerm' name='txtPaymentTerm' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("PaymentTerm"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdPaymentTermID' name='hdPaymentTermID' value='" & dtHdr.Rows(0).Item("PaymentID") & "' TabIndex='15' />")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpPaymentTerm' name='imgHelpPaymentTerm' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('224','txtPaymentTerm','hdPaymentTermID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
            <td nowrap class="BorderRight BorderBottom questext2" width="2%" valign="middle">
                &nbsp;<a href="javascript:jsCallMasterForm('165', '')" class="questext">Price Term</a>&nbsp;
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpPrice")
                Response.Write("<td width='31%' class='BorderRight BorderBottom'  " _
                                           & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input type='text' id='txtPrice' name='txtPrice' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("PriceTerm"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdPriceID' name='hdPriceID' value='" & dtHdr.Rows(0).Item("PriceTermID") & "' TabIndex='15' /> ")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpPrice' name='imgHelpPrice' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('7','txtPrice','hdPriceID','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
        </tr>
        <%End If %>
        <!----- Port of Shipment, Port of discharge, Bank------------------>
        <tr>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='questext'>Port of Shipment</a>&nbsp;")
                %>
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpShipPort")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                        & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                        
                Response.Write("<input type='text' id='txtShipport' name='txtShipport' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("ShipmentPortDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdShipport' name='hdShipport' value='" & dtHdr.Rows(0).Item("ShipmentPort") & "' TabIndex='15' /> ")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpShipPort' name='imgHelpShipPort' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('240','txtShipport','hdShipport','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='questext'>Port of Destination</a>&nbsp;")
                %>
                &nbsp;
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpDestPort")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                       & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "'>")
                Response.Write("<input type='text' id='txtDestPort' name='txtDestPort' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("DischargePortDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdDestPort' name='hdDestPort' value='" & dtHdr.Rows(0).Item("DischargePort") & "' TabIndex='15' /> ")
                If intMode > 0 And intStatus = 0 Then
                    Response.Write("<img id='imgHelpDestPort' name='imgHelpDestPort' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('240','txtDestPort','hdDestPort','','')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href= '" & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) <> "","javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & "," & Chr(34) & "#Address" & Chr(34) & ")","#") & " ' class='questext'>Vendor's Bank</a>")
                %>
            </td>
            <%
                strNewValue = Replace(strValue, "##ICON##", "imgHelpBank")
                Response.Write("<td width='31%' class='BorderRight BorderBottom' " _
                            & "onmouseover='" & Replace(strNewValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewValue, "##SHOW##", "false") & "' >")
                            
                Response.Write("<input type='text' id='txtBank' name='txtBank' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("VendorBankDescr"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                Response.Write("<input type='hidden' id='hdBank' name='hdBank' value='" & dtHdr.Rows(0).Item("VendorBankID") & "' TabIndex='15' />")
                
                If intMode > 0 And intStatus = 0 And Trim(dtHdr.Rows(0).Item("VendorID")) <> "" Then
                    Response.Write("<img id='imgHelpBank' name ='imgHelpBank' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" + Chr(34) + "javaScript:jsOpenHelp('265','txtBank','hdBank','','AssoID = \'" & dtHdr.Rows(0).Item("VendorID") & "\'')" + Chr(34) + " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='25' />")
                End If
                Response.Write("</td>")
            %>
        </tr>
        <!----- ShowVendor,Show Currency, Vendor -->
        <tr>
            <td style="width: 2%; white-space: nowrap" class="BorderRight BorderBottom questext2"
                valign="middle">
                <%  Response.Write("<input type='checkbox' id='chkrcat' name='chkrcat' " & IIf(Val(dtHdr.Rows(0).Item("ShowCurrency")) > 0, " checked=true ", "") & " value=1 " & IIf(intMode > 0 And intStatus = 0, "", " disabled ") & " &nbsp; />")
                    Response.Write("<a href='javascript:SetCheckBoxByID(" & Chr(34) & "chkrcat" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' class='questext2 XXSmall'> Show Rate in Offer </a>")
                %>
                &nbsp;
            </td>
            <td style="width: 31%; white-space: nowrap" class="BorderRight BorderBottom questext2"
                valign="middle">
                <%  Response.Write("<input type='checkbox' id='chkvcat' name='chkvcat' " & IIf(Val(dtHdr.Rows(0).Item("ShowVendor")) > 0, " checked=true ", "") & " value=1 " & IIf(intMode > 0 And intStatus = 0, "", " disabled ") & " &nbsp; />")
                    Response.Write("<a href='javascript:SetCheckBoxByID(" & Chr(34) & "chkvcat" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' class='questext2 XXSmall'> Show Vendor in Offer </a>")
                %>
                &nbsp;
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                <%
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & "," & Chr(34) & "#Vendor" & Chr(34) & ")' class='questext'>Vendor</a>&nbsp;")
                %>
            </td>
            <td width="65%" class="BorderRight BorderBottom" colspan="6">
                <%
                    Response.Write("<input type='text' id='txtVendor' name='txtVendor' maxLength='100' readonly value='" & Replace(dtHdr.Rows(0).Item("Vendor"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='width:75%' />")
                    Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' TabIndex='15' /> ")
                %>
            </td>
        </tr>
        <tr class='yellow'>
            <td align='center' valign='middle' colspan='6'>
                <%
                    If strpRowID <> "" Then
                        Dim strCommText, strCommStyle As String
                        strCommText = "" : strCommStyle = ""
                        strCommText = POFxn.GetCommentText("86", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, True)
			                
                        strParam = ""
                        strParam = " Offer No. - " & "FSL-PRI-1-FSL" & "; " & "Customer - " & "100084 - PRIMARK" & "; " & "Vendor - " & "Frontline Securities Ltd."
                        strValue = "jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "86" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("OfferNo")) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Trim(strParam) & Chr(34) & ")"
			                
                        Response.Write("<a href='javascript:" & strValue & "' class='" & strCommStyle & "'>" & strCommText & "</a>")
                        Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")

                        ' Enclosures
                        strValue = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "86" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("OfferNo")) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        Response.Write("<a href='javascript:" & strValue & "' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                        Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                            & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                            & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                        Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                        Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                    End If
                %>
            </td>
        </tr>
        <tr>
            <td class='NinePX' colspan='6'>
                &nbsp;
            </td>
        </tr>
    </table>
    <!--===============================================================================================-->
    <!--========== Item Details =======================================================================-->
    <% 
        Response.Write("<table name='exHdrPOItemDetails' id='exHdrPOItemDetails' " _
               & " style='' " _
               & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
        Response.Write("<tr class='silver' height='22'>")
        Response.Write("<td colspan='3' class='BorderLeftSilver BorderTopSilver Bold'>")
        Response.Write("Item Details")
        Response.Write("</td>")
        Response.Write("<td width=20%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
        If intMode > 0 And intStatus = 0 Then
            Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdNewItemDesc" & Chr(34) & ", " & Chr(34) & "hdNewItemID" & Chr(34) & ", " & Chr(34) & "btnHelpSelected" & Chr(34) & ")' class='AncHomePage XXSmall'>Add Item</a>")
            Response.Write("&nbsp;&nbsp;<span class='AncHomePage questext2'>|</span>&nbsp;&nbsp;")
        End If
        Response.Write("<a href='#Top' class='AncHomePage questext2'>Top</a></td>")
        Response.Write("</tr>")
        ' -- Item Details -------------------------------------
        Response.Write("<tr>")
        Response.Write("    <td colspan='6' valign='top'>")
        Response.Write("        <table id='ProductOfferAddItem_Table' name = 'ProductOfferAddItem_Table' cellpadding='2' cellspacing='0' border='0' style='width:100%'></table>")
        Response.Write("    </td>")
        Response.Write("</tr>")
        Response.Write("<tr>")
        Response.Write("    <td colspan='6' valign='top' align='Right'>")
    %>
   <%-- <input type='submit' id='btnRemove' name='btnRemove' value='Delete' class='InputButtonBorder XXSmall'
        style='width: 60px; height: 20px' runat='server' />--%>
    <%
        Response.Write("    </td>")
        Response.Write("</tr>")
	            
        Response.Write("<tr  class='Silver'><td colspan='18' class='NinePX BorderTopSilver'><b>Remarks</b></td></tr>")

        Response.Write("<tr><td colspan='18' class='NinePX BorderTopSilver'>")
        Response.Write("<textarea  id='txtRemarks' name='txtRemarks' rows='4' width='100%' cols=165 " & IIf(Val(dtHdr.Rows(0)("Status")) > 0, " ReadOnly ", "") & " >" & Replace(dtHdr.Rows(0).Item("OfferRemarks"), "'", "&#39;") & "</textarea>")
        Response.Write("</td></tr>")
        Response.Write("<tr><td colspan='18' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
        Response.Write("</table>")
			         
    %>
    <!--===============================================================================================-->
    <table cellpadding="0" cellspacing="0" width="100%" border="0">
        <tr>
            <td colspan='2' class='NinePx'>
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
    <input type='hidden' id='hdStatus' name='hdStatus' />
    <input type="hidden" id="hdColorValue" name="hdColorValue" value="<%=dtHdr.Rows(0).Item("ColorID") %>" />
    <input type='hidden' id='hdColorRemarks' name='hdColorRemarks' value='' />
    <input type='hidden' id='hdCancelReason' name='hdCancelReason' value='' />
    <input type='hidden' id='hdItemDtl' name='hdItemDtl' value='' />
    <input type='hidden' id='hdPriceList' name='hdPriceList' value='' />
    <input type='hidden' name='hdNewItemID' id='hdNewItemID' />
	<input type='hidden' name='hdNewItemDesc' id='hdNewItemDesc' />
    <input type='hidden' name='hdDuplicate' id='hdDuplicate' />
    <input type='button' name='btnHelpSelected' id='btnHelpSelected' onclick='Item_HelpSelected()' style='width:0px;height:0px;visibility:hidden'>
    <!-- ----------------------------------------------------------------------- -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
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
