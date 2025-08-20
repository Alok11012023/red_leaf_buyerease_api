Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration
Imports System.Collections.Generic
Imports System.DataType

Public Class VendorQuotation
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strRowDataString, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel, intTopN, intReportType, iDtl_Col, iDtl_ReportShow As Integer
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail, bShowPage, blnShowPrice, blnSummaryFlag As Boolean

    Public Sub New(ByVal objMISRep As MISReports, Optional ByVal ItemPriceShow As Integer = 0)
        MISReportFx = objMISRep
        blnShowPrice = ItemPriceShow > 0
        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")

        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

        ' =================== Load Variables ======================================================================
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        bShowPage = Val(arrParamString(61)) > 0
        ' ------------------------------------------------------------
        intReportType = Val(arrParamString(38))
        iDtl_ReportShow = Val(arrParamString(26))
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        'strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub


    Public Sub GenerateMISReport()
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------

        strQry = GenerateQuotationQuery()

        ' ---------------------------------------------------------------


        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtCol = ds.Tables(1)

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        GenerateEnquiryDetail(MISReportFx.OpenMode)

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Summary "
    Private Sub GenerateEnquiryDetail(ByVal intMode As Integer)
        Dim dr As DataRow()
        Dim strAnchorString, dateValue As String

        Dim dtTemp2 As DataTable
        dtTemp2 = dtCol.DefaultView.ToTable(True, "MainDescr", "VendorOverheadID")

        FormatReportColumn(intMode, dtTemp2)

        For i = 0 To dtTemp.Rows.Count - 1
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            '--- Sr.No -----------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;" & i + 1 & "&nbsp;")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '--- Quotation No ------------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, MISReportFx.FrontObject.removeZeros(Trim(dtTemp.Rows(i).Item("pRowID")), 3) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Enquiry No ------------------------------------------
            strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "EnquiryEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=301037000&pRowID=" & dtTemp.Rows(i).Item("EnqHdrID") & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ");"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtTemp.Rows(i).Item("EnqNo")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")
            strAnchorString = "#"

            '--- Vendor --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "" & dtTemp.Rows(i).Item("Vendor"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Quotation Date --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            If Not IsDBNull(dtTemp.Rows(i).Item("recAddDt")) Then
                MISReportFx.PutValue(MISReportFx.OpenMode, Convert.ToDateTime(dtTemp.Rows(i).Item("recAddDt")).ToString("dd-MMM-yyyy"))
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Item --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Replace(Replace(Trim(dtTemp.Rows(i).Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Size --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Replace(Replace(Trim(dtTemp.Rows(i).Item("Size")), Chr(10), ""), Chr(13), "<br />"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Material --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Replace(Replace(Trim(dtTemp.Rows(i).Item("Material")), Chr(10), ""), Chr(13), "<br />"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Color --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Replace(Replace(Trim(dtTemp.Rows(i).Item("Color")), Chr(10), ""), Chr(13), "<br />"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Price --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Val(dtTemp.Rows(i).Item("Price")))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            For j = 0 To dtTemp2.Rows.Count - 1
                dr = dtCol.Select("VendorOverheadID = '" & dtTemp2.Rows(j)("VendorOverheadID") & "' And QuotationHdrID = '" & Trim(dtTemp.Rows(i).Item("pRowID")) & "'")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
                If dr.Length > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, dr(0)("Value"))
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")
            Next

            '--- Valid Till --------------------------------------
            dateValue = Converts.ToDateTime(dtTemp.Rows(i).Item("ValidTill")).ToString()
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, IIf(dateValue = "Null", "", dateValue))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")

            '--- Remarks --------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questext'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, dtTemp.Rows(i).Item("Remark"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;</td>")
        Next

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (12 + dtTemp2.Rows.Count) & "' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Detail Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Detail = True
            End If
        End If
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
             & Chr(34) & "MIS_ENQ01" & Chr(34) & ", " _
             & Chr(34) & "401026000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Format Report - Header "
    Public Sub FormatReportColumn(ByVal intMode As Integer, ByRef dtTemp2 As DataTable)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='3' width='100%' border='0'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr style='height:30px;'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Sr.No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Quotation No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Enquiry No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Vendor</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Quotation Date</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Item</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Size</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Material</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Color</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Price</td>")
        For j = 0 To dtTemp2.Rows.Count - 1
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>" & Trim(dtTemp2.Rows(j)("MainDescr")) & "</td>")
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Valid Till</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightSilver'>Remarks</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")


    End Sub
#End Region


#Region " Build Query "
    Public Function GenerateQuotationQuery() As String
        Dim strQrys, strValue As String

        ' --- Load User List ----------------------------------------------
        strQrys = " Select Row_Number() Over(Order By q.pRowID desc) As RowNumber, q.pRowID, q.EnqHdrID, e.EnqNo, q.VendorID, ven.Name As Vendor, q.SentDate As QuotationDt, q.ItemID, itm.ItemDescr, " & vbNewLine & _
            " q.Price, q.Remark, q.Size, q.Material, q.Color, q.ValidTill, q.recAddDt " & vbNewLine & _
            " into #tmpVendorQuotation " & vbNewLine & _
            " From VendorQuotation q " & vbNewLine & _
            " Left Join ItemMst itm On itm.pRowID = q.ItemID " & vbNewLine & _
            " Left Join AssoHeader ven On ven.pRowID = q.VendorID " & vbNewLine & _
            " Left Join ReqEnquiryHdr e On e.pRowID = q.EnqHdrID " & vbNewLine & _
            "" & _
            " Where 1=1 " & vbNewLine

        '' --- Status ----------------------------------------------------
        'Select Case Val(arrParamString(26))
        '    Case 99             ' All
        '        ' DO Nothing            
        '    Case Else
        '        If Trim(arrParamString(26)) <> "" Then strQrys &= " And r.Status = " & Val(arrParamString(26)) & " "
        'End Select

        ' --- Search -------------------------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            strQrys &= " And (1=2 "
            If Val(arrParamString(30)) = 11 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or  " & _
                "   dbo.RemoveZero(ISNULL(q.pRowID,''),3) like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            If Val(arrParamString(30)) = 21 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or " & _
                "   ISNULL(e.EnqNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            If Val(arrParamString(30)) = 31 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or " & _
                "   ISNULL(itm.ItemDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            strQrys &= ")"
        End If

        ' --- Period -------------------------------------------------------
        If (Val(arrParamString(24)) = 99) Then
            strQrys &= " And q.recAddDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                " And DateAdd(d, -1, q.recAddDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
        End If

        ' Right Side Selection Criteria
        strQrys &= MISReportFx.FrontObject.GetMultiSelectionHelp("q.VendorID", Trim(arrParamString(81)))


        strQrys &= "        " & Chr(253) & "        "
        strQrys &= "Select * From #tmpVendorQuotation "
        strQrys &= "        " & Chr(253) & "        "
        strQrys &= " Select o.pRowID, o.QuotationHdrID, gdOver.pGenRowID As VendorOverheadID, o.Value, gdOver.MainDescr " & vbNewLine & _
            " From GenMst gdOver " & vbNewLine & _
            " Left Join VendorQuotationOverhead o On o.VendorOverheadID = gdOver.pGenRowID " & vbNewLine & _
            "   And QuotationHdrID in (Select Distinct pRowID From #tmpVendorQuotation) " & vbNewLine & _
            " Where gdOver.GenID = '596' " & vbNewLine & _
            " " & vbNewLine & _
            " Drop Table #tmpVendorQuotation "

        ' -----------------------------------------------------------------
        Return strQrys
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(26)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(26)) = 3, "Promotional", IIf(Val(arrParamString(26)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(27)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(27)) = 3, "Green", IIf(Val(arrParamString(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(28)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Item Repeat Status -------------------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And POItemHdr.ItemRepeat " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "" & IIf(Val(arrParamString(32)) = 1, "New", "Repeat") & " Items"
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- Item ID ------------------------------------------------------
        If Trim(arrParamString(60)) <> "" Then
            strSelQry &= " And POItemHdr.ItemID = '" & Trim(arrParamString(60)) & "' "
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Quick Search --------------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.IIPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(Trim(arrParamString(47))), 3), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.UPCNo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " " & IIf(Trim(strXValue(0)) = "", "", " Or " & Trim(strXValue(0)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", " Or " & Trim(strXValue(1)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", " Or " & Trim(strXValue(2)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            "   ) "
        End If
        ' ------------------------------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84), )
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        '' 111 - Reserved

        ' Team Coordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "

    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""

        '' Column Value = 18 => 39
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamString(35))     ' 14
        strXValueIdx(1) = Val(arrParamString(34))     ' 13
        strXValueIdx(0) = Val(arrParamString(33))     ' 12

        If Val(strXValueIdx(1)) <= 0 Then
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        If Val(strXValueIdx(2)) <= 0 Then
            strXValueIdx(2) = Val(strXValueIdx(1))
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        ' ------------------------------------------------------------------

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return strSRJoinON
    End Function

    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria, strValue As String
        Dim blnHTML As Boolean

        strValue = ""
        blnHTML = InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            ' -- Period Range --------------------------------------------------
            'strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class
