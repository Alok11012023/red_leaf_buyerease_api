<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PIEntry" CodeFile="~/PO/PI/PIEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 1 0 1">
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <div id="divUpdate" runat="server" style="border: thin solid; background: white;
        width: 100%">
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
            <tr class='GroupHead' height='26'>
                <td nowrap align="left" colspan="4" style="width: 97%">
                    <a id="Top" class='GroupHead'>&nbsp;Performa Invoice</a>
                </td>
                <td nowrap colspan="2" align="right" style="width: 1%">
                    <input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton'
                        style='width: 60px; height: 20px' onclick='javascript:CloseME()' />&nbsp;
                </td>
            </tr>
            <tr>
                <td nowrap align="left" colspan="4" valign="top" class="BorderLeft BorderBottom">
                    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                        ForeColor="Red"></asp:Label>&nbsp;
                </td>
                <td nowrap align="right" colspan="2" valign="top" class="BorderRight BorderBottom">
                    <input type='submit' id='btnSubmit' name='btnSubmit' value='Update' runat='server'
                        class='InputButtonBorder XXSmall' style='width: 60px; height: 20px; visibility: hidden' />
                    <input type='button' id='btnPrint' name='btnPrint' value='Print' runat='server' class='InputButtonBorder XXSmall'
                        style='width: 60px; height: 20px;' />
                    <input type='submit' id='btnDelete' name='btnDelete' value='Delete' runat='server'
                        class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;' />
                </td>
            </tr>
        </table>
    </div>
    <ajaxToolkit:AlwaysVisibleControlExtender ID="divUpdate_AlwaysVisibleControlExtender"
        runat="server" TargetControlID="divUpdate" HorizontalSide="Center">
    </ajaxToolkit:AlwaysVisibleControlExtender>
    <%
        PIHeader_DisplayData()
    %>
    <!--===============================================================================================-->

    <!--========== Filter =============================================================================-->
    <table cellspacing='0' cellpadding='0' width='100%' border='0' id='tblFilter' name='tblFilter' style='display:none'>
        <tr>
            <td style="width: 70%" class=''>&nbsp;</td>
            <td style="width: 30%" class='BorderTopSilver BorderLeftSilver BorderRightSilver'>
                <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                    <tr class='silver' height='24'>
                        <td nowrap width='99%' colspan='3' align='left' valign='middle' class='questext2 Bold SmallCaps'>
                            &nbsp;&nbsp;Select Filter
                        </td> 
                        <td nowrap width='1%'  align='right' valign='middle' class=''>
                            &nbsp;&nbsp;<a href='javascript:PerformaInvoice_PO_ShowFilterBand(false)' class='AncHomePage'>X</a>&nbsp;&nbsp;
                        </td>
                    </tr>
                    <tr height='26'>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRight questext2'>
                            &nbsp;&nbsp;Season
                        </td>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRightSilver questext2'>
                            <asp:DropDownList ID="cboSeason" runat="server" Width="140px" CssClass="InputNoBorder questext2 XXSmall">
                            </asp:DropDownList>
                            <%
                                If Not cboSeason.Visible And cboSeason.Items.Count > 0 Then
                                    Response.Write("&nbsp;<span class='questext2'>" & cboSeason.SelectedItem.Text & "</span>&nbsp;")
                                ElseIf Not cboSeason.Visible Then
                                    Response.Write("&nbsp;")
                                End If
                                Response.Write("<input type='hidden' id='hdSeason' name='hdSeason' value='" & Trim(dtHdr.Rows(0).Item("SeasonID")) & "' />")
                            %>
                        </td>

                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRight questext2'>
                            &nbsp;For Period&nbsp;
                        </td>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver questext2'>
                            <%
                                strValue = "Any~0" & _
                                    "|Receiving Period~1" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "~2" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~3" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~4" & _
                                    "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~5" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~6" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~7" & _
                                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~8"
                                Response.Write(FrontObject.BuildHTMLCombo(strValue, "cboDateType", 0, "PerformaInvoice_PO_SelectDateType()", 0, intMode > 0, "120px", ""))
                            %>
                            <input type='hidden' name='hdDateType' id='hdDateType' value='0' />
                        </td>
                    </tr>
                    <tr height='26'>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRight questext2'>
                            &nbsp;&nbsp;Department
                        </td>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRightSilver questext2'>
                            <asp:DropDownList ID="cboDepartment" runat="server" Width="140px" CssClass="InputNoBorder questext2 XXSmall">
                            </asp:DropDownList>
                            <%
                                If Not cboDepartment.Visible And cboDepartment.Items.Count > 0 Then
                                    Response.Write("&nbsp;<span class='questext2'>" & cboDepartment.SelectedItem.Text & "</span>&nbsp;")
                                ElseIf Not cboDepartment.Visible Then
                                    Response.Write("&nbsp;")
                                End If
                                Response.Write("<input type='hidden' id='hdDepartment' name='hdDepartment' value='" & Trim(dtHdr.Rows(0).Item("DeptID")) & "' />")
                            %>
                        </td>
                        <td nowrap width='3%' align='right' valign='middle' class='BorderTopSilver BorderRight questext2'>
                            <div id='divLblFrom' name='divLblFrom' style='display: none'>From&nbsp;</div>
                        </td>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver questext2'>
                            <div id='divTxtFrom' name='divTxtFrom' style='display: none'>
                                <%
                                    Response.Write(FrontObject.GetC1DateTextHTML("txtFrom", "hdFromDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , intMode > 0))
                                %>
                            </div>
                        </td>
                    </tr>
                    <tr height='26'>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRight questext2'>
                            &nbsp;&nbsp;Buyer
                        </td>
                        <td nowrap width='3%' align='left' valign='middle' class='BorderTopSilver BorderRightSilver questext2 '>
                            <asp:DropDownList ID="cboBuyer" runat="server" Width="140px" CssClass="InputNoBorder questext2 XXSmall">
                            </asp:DropDownList>
                            <%
                                If Not cboBuyer.Visible And cboBuyer.Items.Count > 0 Then
                                    Response.Write("&nbsp;<span class='questext2'>" & cboBuyer.SelectedItem.Text & "</span>&nbsp;")
                                ElseIf Not cboBuyer.Visible Then
                                    Response.Write("&nbsp;")
                                End If
                                Response.Write("<input type='hidden' id='hdBuyer' name='hdBuyer' value='" & Trim(dtHdr.Rows(0).Item("BuyerID")) & "' />")
                            %>
                        </td>
                        <td nowrap width='3%' align='right' valign='middle' class='BorderTopSilver BorderRight questext2 '>
                            <div id='divLblTo' name='divLblTo' style='display: none'>To&nbsp;</div>
                        </td>
                        <td nowrap width='3%'  align='left' valign='middle' class='BorderTopSilver questext2 '>
                            <div id='divTxtTo' name='divTxtTo' style='display: none'>
                                <%
                                    Response.Write(FrontObject.GetC1DateTextHTML("txtTo", "hdToDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , intMode > 0))
                                %>
                            </div>
                        </td>
                    </tr>
                    <tr height='28'>
                        <td nowrap width='100%' colspan='4'  align='right' valign='middle' class='BorderTopSilver questext2 '>
                             <input type='button' id='btnSelectPO' name='btnSelectPO' value='Select PO...' onclick='PerformaInvoice_PO_OpenHelp()' class='InputButtonBorder XXSmall' style='width: 120px; height: 20px;' />
                        &nbsp;</td>
                    </tr>
                    
                </table>
            </td>
        </tr>
    </table>
    <!--===============================================================================================-->

    <!--========== Item Details =======================================================================-->
    <% 
        PIDetail_DisplayData()

        Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
        Response.Write("<tr>")
            Response.Write("<td colspan='2' class='NinePx'>&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr>")
            Response.Write("<td class='BorderPageBottom silver XXSmall Italic' height='20'>")
                Response.Write("&nbsp;" & Trim(strAuditLog) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td class='BorderPageBottom silver XXSmall Italic' align='right'>")
                Response.Write("All dates are in dd-MMM-yyyy Format&nbsp;")
            Response.Write("</td>")
        Response.Write("</tr>")
    Response.Write("</table>")
        Response.Write("<input type='hidden' id='hdSearchPageForString' name='hdSearchPageForString' value='' />")
    Response.Write("<input type='hidden' id='hdPIHdrID' name='hdPIHdrID' value='" & Trim(strPIHdrID) & "' />")
    %>
    <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server" style="display: none; width: 0; height: 0" />
    <input type="submit" name="btnSubmitPaging" id="btnSubmitPaging" value="Update" runat="server" class="InputButtonBorder XXSmall" style="display: none; width: 0; height: 0" />
    <!--===============================================================================================-->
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
