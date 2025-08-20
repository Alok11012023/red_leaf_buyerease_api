<%@ Page Language="VB" AutoEventWireup="false" CodeFile="StockReconciliation.aspx.vb" Inherits="BuyerEaseBH.StockReconciliation" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
   
 <script type="text/javascript" language="javascript">

     function Vendor_OnHelpSelected() {
         if (GetValueByID('hdVendorID') == GetValueByID('hdVendor')) //prevent postback on every onfocus event
             return;               
         var sID;
         sID = GetValueByID('hdVendorID');
         SetValueByID('hdVendor', '', sID);
         checkPendingVPO();
     }
     function Activity_OnHelpSelected() {
         if (GetValueByID('hdActivityID') == GetValueByID('hdActivity')) //prevent postback on every onfocus event
             return;   
         var sVID, sAID;
         sAID = GetValueByID('hdActivityID');
         SetValueByID('hdActivity', '', sAID);
         checkPendingVPO();
     }
     function PO_OnHelpSelected() {
         if (GetValueByID('hdPOID') == GetValueByID('hdPO')) //prevent postback on every onfocus event
             return;
         var sPOVID, sPOAID;
         sPOAID = GetValueByID('hdPOID');
         SetValueByID('hdPO', '', sPOAID);
         checkPendingVPO();
     }
     function checkPendingVPO() {
         var sVID, sAID;
         sVID = GetValueByID('hdVendorID')
         sAID = GetValueByID('hdActivityID')
         if (sVID != '' && sAID != '')
           GetObjectByID('btnPageReload').click();
     }
    
     </script>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="2" width="100%" border="0">
        <!--------------- Stock Reconciliation Header ---------------------------------------------->
        <tr class="GroupHead" style="height: 22">
            <td nowrap align="left" colspan="5">
                <a id="Top" class='GroupHead'>&nbsp;Stock Reconciliation</a>&nbsp;
            </td>
            <td nowrap align="right">&nbsp;
                <input id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
            </td>
        </tr>  
        <tr style="height:30px;">
            <td align="left" colspan="2" valign="middle" class="BorderLeft BorderBottom">                
               &nbsp; <%If lblErrorMsg.Visible Then%>
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
                
                <%  ElseIf blnSaved Then 'Display save successful message
                    Response.Write("<span class='Bold' style='font-size:x-small;color:Green;'> Reconciliation has been done with Challan No. - </span> " & _
                                     " <a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(strOrderType = "PRO", "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " & Chr(34) & strChallanHdrID & Chr(34) & ")' class='AncHomePage'>" & strChallanNo  & "</a>")
                    
                    %>

                     <%  ElseIf SelectPOMesz = 1 Then 'Display Select PO
                             Response.Write("<span class='Bold' style='font-size:x-small;color:Green;'> Please Select PO - </span> " )
                    End If
                    %>
                <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server"
                    style="display: none; width: 0; height: 0" />
            </td>
            <td nowrap colspan='4' align='right' class="BorderBottom BorderRight">
                <%If IsPostBack AndAlso blnFound AndAlso VPOID <>"" Then%>
                <table cellpadding="0" cellspacing="0" width="100%" border="0">
                    <tr>
                        <td nowrap align='right' style='width: 70%;'>
                            &nbsp;
                            <input type="submit" id="btnUpdate" name="btnUpdate" value="Save" runat="server"
                                class="InputButtonBorder XXSmall" style="width: 80px; height: 20px; margin-left:2px;" />  
                        </td>
                    </tr>
                </table>
                <%End If %>
            </td>
        </tr>
        <tr>
        <%  ' ---------------- Processor / Job Worker ---------------------------
            Response.Write("<td nowrap align='left' width='200px' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~34~02")) & "/" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~36~02")))
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' width='30%' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' class='questext2' id='txtVendor' name='txtVendor' style='width:92%;' readonly value='" & Trim(Request("txtVendor")) & "' onfocus='Vendor_OnHelpSelected()'" & "' />")
            Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(Request("hdVendorID")) & "' />")
            Response.Write("<input type='hidden' name='hdVendor' id='hdVendor' value='" & Trim(Request("hdVendor")) & "' />")
            Response.Write("<img style='CURSOR: pointer' onclick=javaScript:jsOpenHelp('1008','txtVendor','hdVendorID','','',-1,1) alt='" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~34~02")) & "/" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~36~02")) & "'   " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~34~02")) & "/" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~36~02")) & "") & "  src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' width='200px' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("Select PO")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' width='30%' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' class='questext2' id='txtPO' name='txtPO' style='width:92%;' readonly value='" & Trim(Request("txtPO")) & "' onfocus='PO_OnHelpSelected()'" & "' />")
            Response.Write("<input type='hidden' name='hdPOID' id='hdPOID' value='" & Trim(Request("hdPOID")) & "' />")
            Response.Write("<input type='hidden' name='hdPO' id='hdPOID' value='" & Trim(Request("hdPO")) & "' />")
            'Response.Write("<img style='CURSOR: pointer' onclick=javaScript:jsOpenHelp('1053','txtPO','hdPOID','','',-1,1,'','','','hdPOtype','hdStrVal1','hdStrVal2') alt='" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~34~02")) & "/" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~36~02")) & "'   " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~34~02")) & "/" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~36~02")) & "") & "  src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
            Response.Write("<img style='CURSOR: pointer' title='Select PO' onclick=javaScript:jsOpenHelp(" & Chr(34) & "1053" & Chr(34) & "," & Chr(34) & "txtPO" & Chr(34) & ",'hdPOID'," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",-1,1," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",'" & strOrderType & "','" & strVal11 & "','" & strVal12 & "') alt='Select PO'" & "  src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
            Response.Write("</td>")
            %>            
        </tr>
        <tr>
        <%  ' ---------------- Production / Process Activity --------------------
            Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Production/Process Activity</td>")
            Response.Write("<td nowrap align='left' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' class='questext2' id='txtActivity' name='txtActivity' style='width:92%;' readonly value='" & Trim(Request("txtActivity")) & "' onfocus='Activity_OnHelpSelected()'" & "' />")
            Response.Write("<input type='hidden' name='hdActivityID' id='hdActivityID' value='" & Trim(Request("hdActivityID")) & "' />")
            Response.Write("<input type='hidden' name='hdActivity' id='hdActivity' value='" & Trim(Request("hdActivity")) & "' />")
            Response.Write("<img style='CURSOR: pointer' onclick=javaScript:jsOpenHelp('1009','txtActivity','hdActivityID','','',-1,1) alt='Production/Process Activity' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Production/Process Activity") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' colspan='4' valign='middle' class='BorderRight BorderBottom'>&nbsp;</td>")
            %>              
        </tr>
        <%If VPOID <> "" AndAlso blnFound Then
                
                %>    
        <tr>

        <%  ' ----------------- PRO / JWO No., Date -----------------------------
            Response.Write("<td nowrap width='2%' height='20px' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;")
            'Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & "302044000" & Chr(34) & "," & Chr(34) & IIf(strOrderType = "PRO", "11", "31") & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & IIf(strOrderType = "PRO", "34", "36") & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VPOID") & Chr(34) & ")' class='questions'>")            
            Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Trim(dtHdr.Rows(0).Item("VPOTypeID")) = "11", "34", "36") & "~16") & " No.&nbsp; </td>"))
            Response.Write("<td width='38%' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("&nbsp;<a href=javascript:jsCallMasterForm('VPO_ENT','302044000','" & IIf(Trim(strOrderType) = "PRO", "11", "31") & "','2','" & IIf(Trim(strOrderType) = "PRO", "34", "36") & "','" & dtHdr.Rows(0).Item("VPOID") & "') class='questions'>")
             Response.Write( dtHdr.Rows(0).Item("VPONo") & " </a></td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;")
            Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Trim(dtHdr.Rows(0).Item("VPOTypeID")) = "11", "34", "36") & "~16") & " Date</a>&nbsp;</td> "))
            
            Response.Write("<td width='28%' colspan='" & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("41"),"1","3") & "' class='BorderBottom questext2'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VPODate")) & "</td>")
            
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") Then ' If Challan No. feedable
                Response.Write("<td nowrap width='2%' class=' BorderBottom questext2' valign='middle' nowrap> &nbsp;")
                Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='28%' class=' BorderBottom'>&nbsp;")
                Response.Write("<input type='text' id='txtChallanNo' name='txtChallanNo' value='' maxlength=50 class='InputNoBorder questext2 Bold' style='width: 98%' TabIndex='6' />")
                Response.Write("</td>")
            End If
            %>
        </tr>        
        <tr>
        <%  ' ----------------- Company, Delivery Place, Delivery Date ----------
            Response.Write("<td nowrap width='2%' height='20px' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ")' class='questions'>Company</a>&nbsp;</td>")
            Response.Write("<td class='BorderRight BorderBottom questext2'>&nbsp;" & dtHdr.Rows(0).Item("CompanyDescr") & "</td>")
            Response.Write("<input type='hidden' id='hdCompany' name='hdCompany' value='" & dtHdr.Rows(0).Item("CompanyID") & "' />")
            %>
        <%                
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Delivery Place </td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext2'>&nbsp;" & dtHdr.Rows(0).Item("Del_Place") & "</td> ")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Delivery Date</td>")
            Response.Write("<td nowrap width='2%' class=' BorderBottom questext2' valign='middle' nowrap>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")) & "</td>")
            %>
        </tr>
        <tr>            
           <%  ' ------------- To Store, Stock Date, Trx Date -------------------          
               Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>")
               Response.Write(" &nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "445" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='questions'>To Store</a>&nbsp; </td>")
            %>            
            <td width='38%' class='BorderRight BorderBottom questext2 Bold'>
                <asp:DropDownList ID="cboStores" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="2">
                </asp:DropDownList>                
            </td>
            <% 
                Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Stock Date&nbsp; </td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtStockDt", "hdStockDt", CommonFxn.DateCheck.DateToString(Date.Now), , True))
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap> &nbsp;Trx Date&nbsp; </td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtTrxDt", "hdTrxDt", CommonFxn.DateCheck.DateToString(Now()), ,True ))
                Response.Write("</td>")
                %>
        </tr>
        <%End If%>        
        <% 
            '' ----- GAP ----------------------------------------------------------->
            Response.Write("<tr><td colspan='6' class='NinePx'>&nbsp;</td></tr>")
            '' ========== END - HEADER =======================================================================
        %>
    </table>
    <%
        '' --------------- Item Details --------------------------------
        If (IsPostBack) AndAlso blnFound Then
            DisplayItemDetails()
        End If

        '' ========== FOOTER =============================================================================
        Response.Write("<table cellspacing='0' class='BorderTopSilver BorderLeftSilver BorderRightSilver' cellpadding='2' width='100%' border='0'>")
        '' --------------- Remarks ----------------------------------------------------->
        If (IsPostBack) AndAlso blnFound AndAlso VPOID <>"" Then
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap align='left' colspan='7'>&nbsp;<a id='A1' class='questions Bold SmallCaps' href='#Top'>Remarks</a></td>")
            Response.Write("<td align='right' valign='middle'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='8' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtRemarks' name='txtRemarks' TabIndex='76' rows='5' class='inputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' ></textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
        End If

        '' -------------- Audit Log --------------------------------------------------->
        Response.Write("<tr>")
        Response.Write("<td colspan='6' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
        Response.Write("<td colspan='2' class='BorderPageBottom silver XXSmall Italic' align=right>")
        Response.Write("All dates are in dd-MMM-yyyy Format&nbsp;</font> ")
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("</table>")
    %>
    <!--===============================================================================================-->
    <%
        Response.Write("<input type='hidden' id='hdChallanHdrID' name='hdChallanHdrID' value='" & Trim(strChallanHdrID) & "' />")
        Response.Write("<input type='hidden' id='hdSaveItem' name='hdSaveItem' value='' />")
        Response.Write("<input type='hidden' id='hdToStore' name='hdToStore' value='' />")
        Response.Write("<input type='hidden' id='hdOutItemCount' name='hdOutItemCount' value='' />")
        Response.Write("<input type='hidden' id='hdItemIDNot2Save' name='hdItemIDNot2Save' value='' />")
    %>
    <div style="display: none">
        <input type="button" id="btnStoreHelpSelected" name="btnStoreHelpSelected" value="" onclick="javascript:StoreSelected()" />
    </div>
    
    <!-- --------------C1 Calender ------------------------------------------------ -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
