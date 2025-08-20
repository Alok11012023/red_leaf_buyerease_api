<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VendorRatingEntry"
    CodeFile="VendorRatingEntry.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="javascript:pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" enctype="multipart/form-data" runat="server">
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <%
            Response.Write("")
	            
            ' ----- Context String ------------------------------------------
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td colspan='7'>&nbsp;Group Testing&nbsp;</td>")
            Response.Write("<td align='right'>")
            Response.Write("<input id='btnExit' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnExit'>&nbsp;")
            Response.Write("</td>")

            Response.Write("<tr height='30px'><td align='right' colspan='8' class='NinePX'>")
            If Val(dtHdr.Rows(0).Item("Status")) = 0 AndAlso blnAddGroupTest Then
                Response.Write("<input type='button' id='btnCloseTest' name='btnCloseTest' value='Close Testing' " & _
                         " onclick='javascript:SetAttributeByID(" & Chr(34) & "btnClose" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "click" & Chr(34) & ")'" & _
                         " class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 20px' />&nbsp;&nbsp;&nbsp;")
            End If
            Response.Write("</td></tr>")
	            
            ' ----- Print Header Info ---------------------------------------
            Response.Write("<tr height='22px'>")
	            
            ' Group No.
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderBottom questext2'>&nbsp;Group Testing No.&nbsp;</td>")
            Response.Write("<td width='10%' nowrap align='left' valign='middle' class='BorderTop BorderLeft BorderBottom Bold'>&nbsp;" & FrontObject.removeZeros(strGroupID, 3) & "&nbsp;")
            Response.Write("&nbsp;</td>")

            ' Customer
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderBottom questext2'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderLeft BorderBottom Bold'>&nbsp;")
            Response.Write("<a class = 'AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtHdr.Rows(0).Item("Customer") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Vendor
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderBottom questext2'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderBottom Bold'>&nbsp;")
            Response.Write("<a class = 'AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtHdr.Rows(0).Item("Vendor") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Status
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderBottom questext2'>&nbsp;Status&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderTop BorderBottom Bold'>&nbsp;")
            Response.Write(IIf(dtHdr.Rows(0).Item("Status") = 65, "Closed", "Open"))
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' ---------------------------------------------------------------       

            Response.Write("<tr><td colspan='8' class='NinePX'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='8' class='NinePX'>&nbsp;</td></tr>")
            Response.Write("<tr class='silver questext Bold' height='25'><td colspan='8' class='NinePX BorderTopSilver BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;PO Item Details&nbsp;</td></tr>")
            ' ==================================================================================================================
            
            ' Container Row
            Response.Write("<tr>")
            Response.Write("<td colspan='8' align='center' class='BorderBottomSilver' valign='top'>")

            ' ========= PO Item Details ========================================================================================
            Response.Write("<table width='650px' cellspacing='0' cellpadding='2'>")

            ' -----------------------------------------------------------------------------			        

            ' [Add Item] Button
            'If Val(dtHdr.Rows(0).Item("Status")) = 0 AndAlso Val(dtHdr.Rows(0).Item("ActivityDoneCount")) < 1 AndAlso blnAddItem Then
            If Val(dtHdr.Rows(0).Item("Status")) = 0 AndAlso blnAddItem Then
                blnSelectItem = True
                Response.Write("<tr>")
                Response.Write("<td colspan='5'></td>")
                Response.Write("<td align='right' valign='middle'>")
                Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add Item' " & _
                                     " onclick='javascript:OpenFormParamEx(" & Chr(34) & "POItemListHelp.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & _
                                     "&Mode=" & intMode & "&GroupHdrID=" & strGroupID & "&CustomerID=" & dtHdr.Rows(0).Item("CustomerID") & _
                                     "&ActivityCount=" & dtAct.Rows.Count & _
                                     "&VendorID=" & dtHdr.Rows(0).Item("VendorID") & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ");' " & _
                                     " class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")

                Response.Write("</td>")
                Response.Write("</tr>")
                
                sVal = " BorderTopSilver "
            Else
                'blnSelectItem = False
            End If
            
            ' ----- Print Item Heading ------------------------------------------
            Response.Write("<tr style='height:22px;' class='silver'>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderLeftSilver " & sVal & " BorderBottomSilver questext2 Bold'>&nbsp;Sr. No.&nbsp;</td>")
            Response.Write("<td width='29%' nowrap align='left' valign='middle' class='BorderLeftSilver " & sVal & " BorderBottomSilver questext2 Bold'>&nbsp;PO No.&nbsp;</td>")
            Response.Write("<td width='30%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver " & sVal & " questext2 Bold'>&nbsp;Item Ref&nbsp;</td>")
            Response.Write("<td width='15%' nowrap align='middle' valign='middle' class='BorderLeftSilver BorderBottomSilver " & sVal & " questext2 Bold'>&nbsp;Delivery Date&nbsp;</td>")
            Response.Write("<td width='15%' nowrap align='middle' valign='middle' class='BorderLeftSilver BorderBottomSilver " & sVal & " questext2 Bold'>&nbsp;TnA&nbsp;</td>")
            'If blnSelectItem Then
            Response.Write("<td width='15%' nowrap align='middle' valign='middle' class='BorderLeftSilver BorderRightSilver BorderBottomSilver " & sVal & " questext2 Bold'>&nbsp;Select&nbsp;</td>")
            'End If
            Response.Write("</tr>")
            Dim showInRed As Boolean = False
            Dim addSeperator As Boolean = False
            ' ----- Print Item Detail -------------------------------------------
            For i = 0 To dtDtl.Rows.Count - 1
                
                ' ----- Check if Delivery Date is beyond Test Validity Date -----
                showInRed = False
                If dtTR.Rows.Count > 0 Then
                    If DateTime.Compare(dtDtl.Rows(i).Item("DeliveryDt"), dtTR.Rows(0).Item("TestValidUpto")) > 0 Then
                        showInRed = True
                    End If
                End If
                ' ---------------------------------------------------------------
                If Not addSeperator Then
                    If dtDtl.Rows(i)("GTItemID") = "ZZZZZZ" AndAlso i > 0 Then
                        Response.Write("<tr><td class='BorderBottomSilver' colspan='6' style='height:10px;'></td></tr>")
                        addSeperator = True
                    End If
                End If
                Response.Write("<tr " & IIf(dtDtl.Rows(i)("GTItemID") = "ZZZZZZ", "class='redColor'", "") & ">")
                
                ' Sr. No.
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & i + 1 & "&nbsp;</td>")
                Response.Write("<input type='hidden' id='hdItemID_" & i & "' name='hdItemID_" & i & "' value='" & Trim(dtDtl.Rows(i).Item("GTItemID")) & "'>")
                Response.Write("<input type='hidden' id='hdPOItemDtlID_" & i & "' name='hdPOItemDtlID_" & i & "' value='" & Trim(dtDtl.Rows(i).Item("POItemDtlID")) & "'>")
                
                ' PO No.
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver'>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & "301015000" & Chr(34) & ")' class='questions'>" & IIf(Trim(dtDtl.Rows(i).Item("PONO")) = "", Trim(dtDtl.Rows(i).Item("IIPONo")), Trim(dtDtl.Rows(i).Item("PONO"))) & "</a>")
                Response.Write("&nbsp;</td>")
	            
                ' Item Descr
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver'>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POItemHdrID") & Chr(34) & "," & Chr(34) & "301015000" & Chr(34) & ")' class='questions'>" & dtDtl.Rows(i).Item("CustomerItemRef") & "</a>")
                Response.Write("&nbsp;</td>")
                
                ' Delivery Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver'>")
                Response.Write("<a " & IIf(showInRed, " style='color:red;' ", "") & " href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POItemHdrID") & Chr(34) & "," & Chr(34) & "301015000" & Chr(34) & ")' class='questions'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("DeliveryDt")) & "</a>")
                Response.Write("&nbsp;</td>")
                
                ' TnA
                Response.Write("<td nowrap align='middle' valign='middle' class='BorderBottomSilver BorderLeftSilver'>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & dtDtl.Rows(i).Item("POItemDtlID") & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & ")' class='questions'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("EndDt")) & "</a>")
                Response.Write("&nbsp;</td>")
                
                ' Remove
                'If blnSelectItem Then
                Response.Write("<td nowrap align='middle' valign='middle' class='BorderBottomSilver BorderLeftSilver BorderRightSilver'>")
                Response.Write("<input type='checkbox' name='chkRem_" & i & "' id='chkRem_" & i & "' " & IIf(blnSelectItem OrElse showInRed, "", " disabled ") & " value='1' />")
                Response.Write("&nbsp;</td>")
                'End If
                Response.Write("</tr>")
                ' ---------------------------------------------------------------   
            Next
            Response.Write("<tr><td colspan='4' class='NinePX'>&nbsp;</td>")
            Response.Write("<td colspan='2' align='right'>")
            
            If dtDtl.Rows.Count > 0 AndAlso Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                If dtDtl.Select("GTItemID = 'ZZZZZZ'").Length > 0 Then
                    Response.Write("<input type='button' id='btnSave' name='btnSave' value='Save Items' " & _
                                   " onclick='javascript:RemoveItem(1)' class='InputButtonBorder XXSmall' style='HEIGHT: 20px' />&nbsp;")
                End If
                
                Response.Write("<input type='button' id='btnRem' name='btnRem' value='Remove' " & _
                                   " onclick='javascript:RemoveItem(0)' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")  'PO Item table close
            
            Response.Write("</td></tr>")    ' Container row close
            Response.Write("<tr><td colspan='6' class='NinePX'>&nbsp;</td></tr>")
            'Response.Write("<tr><td colspan='6' class='NinePX'>&nbsp;</td></tr>")
            
        %>
    </table>
    <input type="submit" name="btnRefreshFromChild" id="btnRefreshFromChild" value="Refresh"
        runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px;
        visibility: hidden;" />
    <input type="submit" name="btnUpdate" id="btnUpdate" value="Submit" runat="server"
        class="InputButtonBorder XXSmall" style="width: 0px; height: 0px; visibility: hidden;" />
    <input type="submit" name="btnReGenerate" id="btnReGenerate" value="Re-Generate"
        runat="server" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px;
        visibility: hidden;" />
    <input type="submit" name="btnClose" id="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall"
        style="width: 0px; height: 0px; visibility: hidden;" />
    <input type="submit" name="btnRemove" id="btnRemove" value="Remove" runat="server"
        class="InputButtonBorder XXSmall" style="width: 0px; height: 0px; visibility: hidden;" />
    <input type="submit" name="btnSaveItem" id="btnSaveItem" value="Save Item" runat="server"
        class="InputButtonBorder XXSmall" style="width: 0px; height: 0px; visibility: hidden;" />
    <%If lblErrorMsg.Visible Then%>
    <table>
        <tr>
            <td align="center" nowrap valign="middle" class="BorderLeft" colspan="3">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
            <td align="right" nowrap valign="middle">
            </td>
        </tr>
    </table>
    <%End If%>
    <% DisplayActivityDetails()%>
    <input id="hdItemCount" value="<%=dtDtl.Rows.Count %>" type="hidden" />
    <asp:ScriptManager ID="ScriptManager1" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    </form>
</body>
</html>
