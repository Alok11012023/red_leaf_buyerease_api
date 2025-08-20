<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QuotationNav" CodeFile="QuotationNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
   
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
        <script type="text/javascript" language="javascript">
            function OpenImportBox() {
                //jsC1Window_ShowWithOutUrl('C1Window1', '', 'Import Quotation ...', 1, false, true, 480, 115, true);
                SetAttributeByID('btnFile', '', 'click');
            }

            function UploadFile() {
                if (!IsBlank(GetValueByID('btnFile')))
                    SetAttributeByID('btnImport', '', 'click');
            }            

        </script>
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
 		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="smUserTaskNav" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="4">&nbsp;Quotation </td>
					<td noWrap align="right">
					    <%--<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" />&nbsp;--%>
					</td>
				</tr>
                <tr height="22">
                    <td nowrap width='1%' class='questext2'>&nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="BtnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					    <%
					        sValue = "jsOpenReport(" & Chr(34) & "301038000" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
                    </td>								
					<td nowrap align="center" valign='middle' colspan='2' class='questext2'> 
                        <%
                            Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                            If intTotalPages > 1 And intSelectedPage > 0 Then
                                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If
                            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If

                            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
                        <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:Label>&nbsp;
					</td>
					<td noWrap align="right" valign='middle' colspan='2' class='questext2'>&nbsp;
                    <%
                        If intMode > 0 Then
                            Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Import Quotation' " & _
                                " onclick='javascript:OpenImportBox();' " & _
                                " class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px' />&nbsp;")
                        End If
                     %>
					</td>
				</tr>
				<tr><td nowrap class="BorderLeftRight" colspan="5" align="left" valign='top'></td></tr>
                <tr>
                    <td colspan="5">
                <%
                    Dim i, intStartRow, intIncr, intEnable, intDisable As Integer
                    Dim strAnchorString As String
                    
                    Dim dr() As DataRow
                    Dim dtTemp As DataTable
                    dtTemp = dtOverhead.DefaultView.ToTable(True, "MainDescr","VendorOverheadID")
                    
                    If Not IsNothing(dtQuotation) Then
                        Response.Write("<table cellspacing='0' cellpadding='3' width='100%' border='0'>")
                        Response.Write("<tr style='height:30px;'>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Sr.No.</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Quotation No.</td>")
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Enquiry No.</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Vendor</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Quotation Date</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Item</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Size</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Material</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Color</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Price</td>")
                        For j = 0 to dtTemp.Rows.Count -1
                            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>"& Trim(dtTemp.Rows(j)("MainDescr")) &"</td>")    
                        Next
                        'Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Valid Till</td>")
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Remarks</td>")
                        Response.Write("<td class='silver Bold XXSmall BorderRightSilver BorderBottomSilver BorderTopSilver' align='center' valign='middle'>&nbsp;Select&nbsp;&nbsp;")
                        If dtQuotation.Rows.Count > 1 Then
                            Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true)>")
                        End If
                        Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtQuotation.Rows.Count & "' />")
                        Response.Write("</td>")
                        Response.Write("</tr>")

                        intStartRow = (intSelectedPage * intPageSize)
                        
                        For i = 0 To dtQuotation.Rows.Count - 1
                            'If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                            
                            Response.Write("<tr>")

                            '--- Sr.No -----------------------------------------
                            Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write("&nbsp;" & intStartRow + 1 & "&nbsp;")
                            Response.Write("</td>")

                            '--- Quotation No ------------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(FrontObject.removeZeros(Trim(dtQuotation.Rows(i).Item("pRowID")), 3) & "</a>")
                            Response.Write("&nbsp;</td>")

                            '--- Enquiry No ------------------------------------------
                            strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "EnquiryEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&pRowID=" & dtQuotation.Rows(i).Item("EnqHdrID") & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ");"
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtQuotation.Rows(i).Item("EnqNo")) & "</a>")
                            Response.Write("&nbsp;</td>")
                            strAnchorString = "#"

                            '--- Vendor --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write("" & dtQuotation.Rows(i).Item("Vendor"))
                            Response.Write("&nbsp;</td>")
                            
                            '--- Quotation Date --------------------------------------
                            Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            If Not IsDBNull(dtQuotation.Rows(i).Item("recAddDt")) Then
                                Response.Write(Convert.ToDateTime(dtQuotation.Rows(i).Item("recAddDt")).ToString("dd-MMM-yyyy"))
                            End If
                            Response.Write("&nbsp;</td>")
                            
                            '--- Item --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write( Replace(Replace(Trim(dtQuotation.Rows(i).Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />"))
                            Response.Write("&nbsp;</td>")
                            
                            '--- Size --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(Replace(Replace(Trim(dtQuotation.Rows(i).Item("Size")), Chr(10), ""), Chr(13), "<br />"))
                            Response.Write("&nbsp;</td>")
                            
                            '--- Material --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(Replace(Replace(Trim(dtQuotation.Rows(i).Item("Material")), Chr(10), ""), Chr(13), "<br />"))
                            Response.Write("&nbsp;</td>")
                            
                            '--- Color --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(Replace(Replace(Trim(dtQuotation.Rows(i).Item("Color")), Chr(10), ""), Chr(13), "<br />"))
                            Response.Write("&nbsp;</td>")
                            
                            '--- Price --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(Val(dtQuotation.Rows(i).Item("Price")))
                            Response.Write("&nbsp;</td>")
                            
                            For j = 0 To dtTemp.Rows.Count - 1
                                dr = dtOverhead.Select("VendorOverheadID = '" & dtTemp.Rows(j)("VendorOverheadID") & "' And QuotationHdrID = '" & Trim(dtQuotation.Rows(i).Item("pRowID")) & "'")
                                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                                If dr.Length > 0 Then
                                    Response.Write(dr(0)("Value"))
                                End If
                                Response.Write("&nbsp;</td>")
                            Next
                            
                            ''--- Valid Till --------------------------------------
                            'Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            'Response.Write(dtQuotation.Rows(i).Item("ValidTill"))
                            'Response.Write("&nbsp;</td>")
                            
                            '--- Remarks --------------------------------------
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                            Response.Write(dtQuotation.Rows(i).Item("Remark"))
                            Response.Write("&nbsp;</td>")
                           
                            '--- Remove Checkbox -------------------------------
                            Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                            Response.Write("<input type=checkbox id='chkRemove_" & i & "' name='chkRemove_" & i & "' " & " value = '" & Trim(dtQuotation.Rows(i).Item("pRowID")) & "'>")
                            Response.Write("</td>")
                            Response.Write("</tr>")
                            
                            intStartRow += 1
                            intIncr += 1
                        Next
                        If intIncr > 0 Then
                            Response.Write("<tr>")
                            Response.Write("<td colspan='" & (11 + dtTemp.Rows.Count) &"' nowrap align='left' valign='top' class='BorderTopSilver questext2'>&nbsp;</td>")
                            Response.Write("<td align='right' class='BorderTopSilver' valign='top'> ")
                            If blnDelete Then Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction()" & Chr(34) & "; />&nbsp;")
                            Response.Write("</td>")
                            Response.Write("</tr>")

                        End If
                        Response.Write("</table>")
                    End If
                %>
                </td>
            </tr>
        </table>
        <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
        <input type="file" id="btnFile" name="btnFile" runat="server" onchange="javascript:UploadFile()" style='display:none;' />
        <input type="submit" id="btnImport" name="btnImport" style='display:none;' value="Import Quotation" runat="server" />
        <%
            Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
            Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
        %>

        <!-- ------------- C1 Calender ------------------------------------------------ -->
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        <!-- -------------------------------------------------------------------------- -->

        <!-- ------------- C1 Window--------------------------------------------------- -->
        <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
